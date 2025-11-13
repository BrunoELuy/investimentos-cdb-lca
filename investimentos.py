import tkinter as tk
from tkinter import ttk, messagebox, font, filedialog, simpledialog
import sqlite3
from datetime import datetime, date, timedelta
from dateutil.relativedelta import relativedelta
import holidays
from decimal import Decimal, getcontext, ROUND_HALF_UP
import openpyxl
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

# Precisão decimal para cálculos financeiros
getcontext().prec = 12
getcontext().rounding = ROUND_HALF_UP

DB_FILE = "investimentos.db"
BR_HOLIDAYS = holidays.Brazil(years=range(2000, 2101))

# Esquema de cores moderno
COLORS = {
    'bg': '#f0f2f5',
    'card': '#ffffff',
    'primary': '#2563eb',
    'primary_hover': '#1e40af',
    'success': '#10b981',
    'danger': '#ef4444',
    'warning': '#f59e0b',
    'text': '#1f2937',
    'text_secondary': '#6b7280',
    'border': '#e5e7eb',
    'input_bg': '#f9fafb',
    'cdb': '#3b82f6',
    'lca': '#10b981'
}

# IR regressivo para pessoas físicas


def ir_rate_for_days(days: int) -> Decimal:
    if days <= 180:
        return Decimal("0.225")
    elif days <= 360:
        return Decimal("0.20")
    elif days <= 720:
        return Decimal("0.175")
    else:
        return Decimal("0.15")

# IOF regressivo de 1-29 dias


def iof_rate_for_days(days: int) -> Decimal:
    """
    Retorna taxa IOF (decimal) aplicada sobre o rendimento.
    Implementação linear aproximada com:
      - 1º dia -> 0.96
      - 30º dia -> 0.0
    Use dias corridos (calendar days) aqui se essa for a regra desejada.
    """
    if days <= 0:
        return Decimal('0')
    if days >= 30:
        return Decimal('0')

    # mapeamento linear correto
    numer = Decimal(30 - days)
    denom = Decimal(29)         # 29 = (30 - 1) para garantir f(1)=0.96
    frac = numer / denom
    rate = (Decimal('0.96') * frac)
    return rate.quantize(Decimal('0.0001'))  # Precisão, pode ser ajustada

# Utilidades de datas e dias úteis


def is_business_day(check_date: date) -> bool:
    return check_date.weekday() < 5 and check_date not in BR_HOLIDAYS


def business_days_between(start: date, end: date) -> int:
    if start > end:
        return 0
    cnt = 0
    cur = start
    while cur <= end:
        if is_business_day(cur):
            cnt += 1
        cur += timedelta(days=1)
    return cnt


def add_months(start: date, months: int) -> date:
    return start + relativedelta(months=months)


def annual_to_daily_rate(annual_decimal: Decimal) -> Decimal:
    # Considera 252 dias úteis para conversão anual -> diário
    return ((Decimal(1) + annual_decimal) ** (Decimal(1) / Decimal(252))) - Decimal(1)

# Banco de dados


class Database:
    def __init__(self, db_file=DB_FILE):
        self.conn = sqlite3.connect(db_file, check_same_thread=False)
        self.conn.row_factory = sqlite3.Row
        self._create_tables()

    def _create_tables(self):
        cur = self.conn.cursor()
        cur.execute("""
        CREATE TABLE IF NOT EXISTS investimentos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            titulo TEXT NOT NULL,
            tipo TEXT NOT NULL,
            perc_cdi REAL NOT NULL,
            valor REAL NOT NULL,
            data_inicio TEXT NOT NULL,
            duracao_mes INTEGER,
            rate_type TEXT DEFAULT 'cdi' -- 'cdi' ou 'aa'
        );
        """)

        cur.execute("""
        CREATE TABLE IF NOT EXISTS meta (
            chave TEXT PRIMARY KEY,
            valor TEXT
        );
        """)

        # Tabela para checkpoints de CDI
        cur.execute("""
        CREATE TABLE IF NOT EXISTS cdi_history (
            since_date TEXT PRIMARY KEY, -- data em que este CDI passa a vigorar (YYYY-MM-DD)
            cdi_annual REAL NOT NULL
        );
        """)

        self.conn.commit()

        # Compatibilidade: adicionar coluna rate_type caso falte (migração simples)
        cur.execute("PRAGMA table_info(investimentos)")
        cols = [r[1] for r in cur.fetchall()]
        if 'rate_type' not in cols:
            try:
                cur.execute(
                    "ALTER TABLE investimentos ADD COLUMN rate_type TEXT DEFAULT 'cdi'")
                self.conn.commit()
            except Exception:
                pass

    def save_investment(self, titulo, tipo, perc_cdi, valor, data_inicio, duracao_mes, rate_type='cdi'):
        cur = self.conn.cursor()
        cur.execute("""
        INSERT INTO investimentos (titulo, tipo, perc_cdi, valor, data_inicio, duracao_mes, rate_type)
        VALUES (?, ?, ?, ?, ?, ?, ?)
        """, (titulo, tipo, perc_cdi, valor, data_inicio, duracao_mes, rate_type))
        self.conn.commit()

    def delete_investment(self, inv_id):
        cur = self.conn.cursor()
        cur.execute("DELETE FROM investimentos WHERE id = ?", (inv_id,))
        self.conn.commit()

    def list_investments(self):
        cur = self.conn.cursor()
        cur.execute("SELECT * FROM investimentos ORDER BY id DESC")
        return cur.fetchall()

    def set_meta(self, chave, valor):
        cur = self.conn.cursor()
        cur.execute(
            "INSERT OR REPLACE INTO meta (chave, valor) VALUES (?, ?)", (chave, str(valor)))
        self.conn.commit()

    def get_meta(self, chave):
        cur = self.conn.cursor()
        cur.execute("SELECT valor FROM meta WHERE chave = ?", (chave,))
        r = cur.fetchone()
        return r["valor"] if r else None

    # CDI history helpers
    def insert_cdi_checkpoint(self, since_date: str, cdi_annual: float):
        cur = self.conn.cursor()
        cur.execute(
            "INSERT OR REPLACE INTO cdi_history (since_date, cdi_annual) VALUES (?, ?)", (since_date, cdi_annual))
        self.conn.commit()

    def get_cdi_for_date(self, query_date: date) -> Decimal:
        """
        Retorna o CDI anual (Decimal) válido para a data informada consultando checkpoints.
        Se não houver checkpoint anterior, tenta usar meta 'manual_cdi_annual'. Se nada, retorna None.
        """
        cur = self.conn.cursor()
        cur.execute(
            "SELECT since_date, cdi_annual FROM cdi_history ORDER BY since_date ASC")
        rows = cur.fetchall()
        chosen = None
        for r in rows:
            sd = datetime.strptime(r['since_date'], "%Y-%m-%d").date()
            if sd <= query_date:
                chosen = Decimal(str(r['cdi_annual']))
            else:
                break

        if chosen is not None:
            return chosen

        # fallback para meta
        saved = self.get_meta('manual_cdi_annual')
        if saved:
            try:
                return Decimal(str(saved))
            except Exception:
                return None
        return None

# Classe Investment


class Investment:
    def __init__(self, row):
        self.id = row["id"]
        self.titulo = row["titulo"]
        self.tipo = row["tipo"]
        # perc_cdi armazenado no DB como número (ex: 91 para 91% ou 8.5 para 8.5% a.a.)
        self.perc_cdi = Decimal(str(row["perc_cdi"])) / Decimal(100)
        self.valor = Decimal(str(row["valor"]))
        self.data_inicio = datetime.strptime(
            row["data_inicio"], "%Y-%m-%d").date()
        self.duracao_mes = row["duracao_mes"] if row["duracao_mes"] is not None else None
        self.rate_type = row["rate_type"] if "rate_type" in row.keys(
        ) else 'cdi'

    def compute_until(self, upto_date: date, cdi_annual_default: Decimal = None, cdi_lookup_callable=None):
        """
        Calcula montante usando:
        - se rate_type == 'aa' : usa self.perc_cdi como taxa anual fixa
        - se rate_type == 'cdi': usa CDI vigente por dia (provido por cdi_lookup_callable) multiplicado por self.perc_cdi
        Se cdi_lookup_callable não for fornecido, usa cdi_annual_default como CDI constante.
        Retorna dicionário com campos (days, montante_bruto, lucro_bruto, montante_liquido, lucro_liquido, ir_rate)
        """
        if upto_date < self.data_inicio:
            upto_date = self.data_inicio

        montante = Decimal(self.valor)
        bd = 0
        cur = self.data_inicio

        # itera por dias corridos, mas só aplica crescimento em dias úteis
        while cur <= upto_date:
            if is_business_day(cur):
                bd += 1
                if self.rate_type == 'aa':
                    # taxa anual fixa definida pelo próprio investimento
                    annual_decimal = self.perc_cdi
                else:
                    # percent do CDI
                    if cdi_lookup_callable:
                        cdi_for_day = cdi_lookup_callable(cur)
                    else:
                        cdi_for_day = cdi_annual_default

                    if cdi_for_day is None:
                        # sem CDI informado, assume 0
                        annual_decimal = Decimal('0')
                    else:
                        # cdi_for_day é decimal anual ex: 0.1490
                        annual_decimal = Decimal(
                            str(cdi_for_day)) * self.perc_cdi

                daily = annual_to_daily_rate(Decimal(annual_decimal))
                montante = (montante * (Decimal(1) + daily)
                            ).quantize(Decimal('0.0000001'))
            cur += timedelta(days=1)

        # Calcula o montante bruto do investimento
        montante = montante.quantize(Decimal('0.01'))
        lucro_bruto = (montante - self.valor).quantize(Decimal('0.01'))

        # IOF usando dias corridos (calendar days)
        calendar_days = (upto_date - self.data_inicio).days + 1

        # taxa IOF (decimal)
        iof_rate = iof_rate_for_days(calendar_days)

        # Se for CDB aplicamos IOF; para LCA/LCI consideramos 0
        if self.tipo.upper() == "CDB":
            iof_amount = (lucro_bruto * iof_rate).quantize(Decimal('0.01'))
        else:
            iof_rate = Decimal('0.0')
            iof_amount = Decimal('0.0')

        # Lucro após IOF
        lucro_apos_iof = (lucro_bruto - iof_amount).quantize(Decimal('0.01'))

        if self.tipo.upper() == "CDB":
            # IR regressivo sobre o lucro já com IOF descontado
            ir_rate = ir_rate_for_days(bd)
            ir_amount = (lucro_apos_iof * ir_rate).quantize(Decimal('0.01'))
            lucro_liquido = (lucro_apos_iof -
                             ir_amount).quantize(Decimal('0.01'))
            montante_liquido = (
                self.valor + lucro_liquido).quantize(Decimal('0.01'))
            return {
                "days": bd,
                "montante_bruto": montante,
                "lucro_bruto": lucro_bruto,
                "iof_rate": iof_rate,
                "iof_amount": iof_amount,
                "ir_rate": ir_rate,
                "ir_amount": ir_amount,
                "montante_liquido": montante_liquido,
                "lucro_liquido": lucro_liquido
            }
        else:
            return {
                "days": bd,
                "montante_bruto": montante,
                "lucro_bruto": lucro_bruto,
                "iof_rate": iof_rate,
                "iof_amount": iof_amount,
                "montante_liquido": montante,
                "lucro_liquido": lucro_bruto,
                "ir_rate": Decimal('0.0'),
                "ir_amount": Decimal('0.0')
            }

    def projection_for_period_months(self, months: int, cdi_annual_default: Decimal = None, cdi_lookup_callable=None):
        target = add_months(self.data_inicio, months)
        return self.compute_until(target, cdi_annual_default, cdi_lookup_callable)

    def estimate_days_from_bank_report(self, bank_profit: Decimal, cdi_annual_default: Decimal = None, cdi_lookup_callable=None, max_business_days=4000, callback=None):
        """
        Tenta estimar quantos dias úteis o banco considerou para chegar ao lucro bruto informado.
        Faz busca incremental de dias úteis até encontrar lucro_bruto aproximadamente igual ao informado.
        Retorna número de dias úteis ou None se não encontrado dentro do limite.
        Observação: busca considera apenas dias úteis e usa a mesma regra de composição do método compute_until.

        Estima quantos dias úteis o banco considerou para chegar ao lucro bruto informado.
        Usa busca binária para eficiência (O(log n)) e callback opcional para atualizar interface.
        """
        left, right = 1, max_business_days
        best_match = None

        while left <= right:
            mid = (left + right) // 2

            # Encontrar data correspondente a mid dias úteis
            end_date = self.data_inicio
            bd_count = 0
            cur = self.data_inicio

            while bd_count < mid:
                if is_business_day(cur):
                    bd_count += 1
                if bd_count < mid:
                    cur += timedelta(days=1)

            # Atualiza progresso visual se houver callback
            if callback and mid % 5 == 0:
                callback(mid)

            calc = self.compute_until(cur, cdi_annual_default, cdi_lookup_callable)
            diff = calc['lucro_bruto'] - bank_profit

            if abs(diff) <= Decimal('0.05'):
                return calc['days']

            if diff < 0:
                left = mid + 1
            else:
                right = mid - 1

            best_match = calc['days']

        return best_match
# Janela de Detalhes do Investimento


class InvestmentDetailsWindow(tk.Toplevel):
    def __init__(self, parent, investment, db: Database):
        super().__init__(parent)
        self.investment = investment
        self.db = db
        self.parent = parent

        self.title(f"Detalhes - {investment.titulo}")
        largura, altura = 1100, 1050
        self.configure(bg=COLORS['bg'])

        # Tornar a janela modal
        self.transient(parent)
        self.grab_set()

        self._build_ui()
        self._load_data()

        # Centralizar a janela
        self.update_idletasks()

        x = (self.winfo_screenwidth() // 2) - (largura // 2)
        y = (self.winfo_screenheight() // 2) - (altura // 2)
        self.geometry(f"{largura}x{altura}+{x}+{y}")

    def _build_ui(self):

        # Container principal
        main_container = tk.Frame(self, bg=COLORS['bg'])
        main_container.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)

        # Header com informações básicas
        header_frame = tk.Frame(
            main_container, bg=COLORS['card'], relief=tk.FLAT, bd=1)
        header_frame.pack(fill=tk.X, pady=(0, 15))
        header_frame.configure(
            highlightbackground=COLORS['border'], highlightthickness=1)

        header_content = tk.Frame(header_frame, bg=COLORS['card'])
        header_content.pack(padx=20, pady=20)

        # Título do investimento
        title_font = font.Font(family="Segoe UI", size=18, weight="bold")
        self.lbl_title = tk.Label(
            header_content, font=title_font, bg=COLORS['card'], fg=COLORS['text'])
        self.lbl_title.pack(anchor='w')

        # Tipo badge
        badge_frame = tk.Frame(header_content, bg=COLORS['card'])
        badge_frame.pack(anchor='w', pady=(10, 0))

        tipo_color = COLORS['cdb'] if self.investment.tipo == 'CDB' else COLORS['lca']
        self.tipo_badge = tk.Label(badge_frame, text=self.investment.tipo,
                                   bg=tipo_color, fg='white', padx=12, pady=4,
                                   font=('Segoe UI', 10, 'bold'))
        self.tipo_badge.pack(side='left')

        # Grid de informações principais
        info_grid = tk.Frame(
            main_container, bg=COLORS['card'], relief=tk.FLAT, bd=1)
        info_grid.pack(fill=tk.X, pady=(0, 15))
        info_grid.configure(
            highlightbackground=COLORS['border'], highlightthickness=1)

        grid_content = tk.Frame(info_grid, bg=COLORS['card'])
        grid_content.pack(padx=20, pady=20)

        # Criar 2x3 grid de informações
        self.info_labels = {}
        info_items = [
            ('Valor Investido', 'valor_investido', 0, 0),
            ('Data de Início', 'data_inicio', 0, 1),
            ('Taxa', 'perc_cdi', 0, 2),
            ('Dias Úteis', 'dias_uteis', 1, 0),
            ('CDI Atual', 'cdi_atual', 1, 1),
            ('Prazo', 'prazo', 1, 2)
        ]

        for label, key, row, col in info_items:
            frame = tk.Frame(grid_content, bg=COLORS['card'])
            frame.grid(row=row, column=col, padx=15, pady=10, sticky='w')

            tk.Label(frame, text=label, font=('Segoe UI', 9),
                     fg=COLORS['text_secondary'], bg=COLORS['card']).pack(anchor='w')

            self.info_labels[key] = tk.Label(frame, font=('Segoe UI', 12, 'bold'),
                                             fg=COLORS['text'], bg=COLORS['card'])
            self.info_labels[key].pack(anchor='w')

        # Frame de rendimentos atuais
        earnings_frame = tk.Frame(
            main_container, bg=COLORS['card'], relief=tk.FLAT, bd=1)
        earnings_frame.pack(fill=tk.X, pady=(0, 15))
        earnings_frame.configure(
            highlightbackground=COLORS['border'], highlightthickness=1)

        earnings_content = tk.Frame(earnings_frame, bg=COLORS['card'])
        earnings_content.pack(padx=20, pady=20)

        tk.Label(earnings_content, text="Rendimentos Atuais",
                 font=('Segoe UI', 14, 'bold'), bg=COLORS['card'],
                 fg=COLORS['text']).pack(anchor='w', pady=(0, 15))

        # Grid de rendimentos
        self.earnings_labels = {}
        earnings_items = [
            ('Montante Bruto', 'montante_bruto', COLORS['text']),
            ('Lucro Bruto', 'lucro_bruto', COLORS['warning']),
            ('IOF', 'iof', COLORS['danger']),
            ('IR', 'ir', COLORS['danger']),
            ('Montante Líquido', 'montante_liquido', COLORS['success']),
            ('Lucro Líquido', 'lucro_liquido', COLORS['success'])
        ]

        for i, (label, key, color) in enumerate(earnings_items):
            frame = tk.Frame(earnings_content, bg=COLORS['card'])
            frame.pack(fill=tk.X, pady=5)

            tk.Label(frame, text=label, font=('Segoe UI', 11),
                     fg=COLORS['text_secondary'], bg=COLORS['card']).pack(side='left')

            self.earnings_labels[key] = tk.Label(frame, font=('Segoe UI', 12, 'bold'),
                                                 fg=color, bg=COLORS['card'])
            self.earnings_labels[key].pack(side='right')

        # Frame de projeções
        projections_frame = tk.Frame(
            main_container, bg=COLORS['card'], relief=tk.FLAT, bd=1)
        projections_frame.pack(fill=tk.BOTH, expand=True)
        projections_frame.configure(
            highlightbackground=COLORS['border'], highlightthickness=1)

        projections_content = tk.Frame(projections_frame, bg=COLORS['card'])
        projections_content.pack(padx=20, pady=20, fill=tk.BOTH, expand=True)

        tk.Label(projections_content, text="Projeções",
                 font=('Segoe UI', 14, 'bold'), bg=COLORS['card'],
                 fg=COLORS['text']).pack(anchor='w', pady=(0, 10))

        # Tabela de projeções
        columns = ('Período', 'Montante Bruto', 'Lucro Bruto',
                   'IR', 'Montante Líquido', 'Lucro Líquido')
        self.proj_tree = ttk.Treeview(
            projections_content, columns=columns, show='headings', height=6)

        for col in columns:
            self.proj_tree.heading(col, text=col)
            self.proj_tree.column(col, width=140, anchor='center')

        self.proj_tree.pack(fill=tk.BOTH, expand=True)

        # Estilo para Treeview
        style = ttk.Style()
        style.theme_use('clam')
        style.configure("Treeview", background=COLORS['input_bg'], fieldbackground=COLORS['input_bg'],
                        font=('Segoe UI', 10))
        style.configure("Treeview.Heading", font=('Segoe UI', 10, 'bold'))

        # Botões de ação
        btn_frame = tk.Frame(self, bg=COLORS['bg'])
        btn_frame.pack(fill=tk.X, pady=(15, 15))

        btn_close = tk.Button(btn_frame, text="Fechar", command=self.destroy,
                              bg=COLORS['primary'], fg='white', font=('Segoe UI', 11, 'bold'),
                              padx=30, pady=8, bd=0, cursor='hand2')
        btn_close.pack(side='right')

        btn_delete = tk.Button(btn_frame, text="Excluir Investimento",
                               command=self._delete_investment,
                               bg=COLORS['danger'], fg='white', font=('Segoe UI', 11, 'bold'),
                               padx=20, pady=8, bd=0, cursor='hand2')
        btn_delete.pack(side='right', padx=(0, 10))

        # Botão para estimar dias considerados pelo banco
        btn_estimate = tk.Button(btn_frame, text="Estimar dias (informe rendimento do banco)",
                                 command=self._ask_and_estimate_days,
                                 bg=COLORS['warning'], fg='white', font=('Segoe UI', 10, 'bold'),
                                 padx=12, pady=6, bd=0, cursor='hand2')
        btn_estimate.pack(side='left')

    def _load_data(self):
        # Carregar informações básicas
        self.lbl_title.config(text=self.investment.titulo)

        self.info_labels['valor_investido'].config(
            text=f"R$ {self.investment.valor:,.2f}")
        self.info_labels['data_inicio'].config(
            text=self.investment.data_inicio.strftime('%d/%m/%Y'))

        if self.investment.rate_type == 'aa':
            self.info_labels['perc_cdi'].config(
                text=f"{self.investment.perc_cdi*100:.2f}% a.a.")
        else:
            self.info_labels['perc_cdi'].config(
                text=f"{self.investment.perc_cdi*100:.1f}% do CDI")

        # mostrar CDI atual (último checkpoint)
        last_cdi = self.db.get_cdi_for_date(date.today())
        self.info_labels['cdi_atual'].config(
            text=f"{(last_cdi*100):.2f}% a.a." if last_cdi is not None else "-")

        if self.investment.duracao_mes:
            self.info_labels['prazo'].config(
                text=f"{self.investment.duracao_mes} meses")
        else:
            self.info_labels['prazo'].config(text="Sem prazo definido")

        # Calcular rendimentos atuais
        today = date.today()
        calc = self.investment.compute_until(
            today, cdi_lookup_callable=self.db.get_cdi_for_date)

        self.info_labels['dias_uteis'].config(text=str(calc['days']))
        self.earnings_labels['montante_bruto'].config(
            text=f"R$ {calc['montante_bruto']:,.2f}")
        self.earnings_labels['lucro_bruto'].config(
            text=f"R$ {calc['lucro_bruto']:,.2f}")

        # IOF (mostra R$ e %)
        if self.investment.tipo == 'CDB':
            iof_valor = calc.get('iof_amount', Decimal('0.00'))
            iof_pct = calc.get('iof_rate', Decimal('0.0')) * 100
            self.earnings_labels['iof'].config(
                text=f"R$ {iof_valor:,.2f} ({iof_pct:.1f}%)")
        else:
            self.earnings_labels['iof'].config(text="Isento")

        # IR (somente o valor do IR, já separado do IOF) -> Corrijido erro do 0 no IR
        if self.investment.tipo == 'CDB':
            ir_valor = calc.get('ir_amount', Decimal('0.00'))
            ir_pct = calc.get('ir_rate', Decimal('0.0')) * 100
            if ir_valor > 0:
                self.earnings_labels['ir'].config(
                    text=f"R$ {ir_valor:,.2f} ({ir_pct:.1f}%)")
            else:
                self.earnings_labels['ir'].config(text="Isento")
        else:
            self.earnings_labels['ir'].config(text="Isento")

        self.earnings_labels['montante_liquido'].config(
            text=f"R$ {calc['montante_liquido']:,.2f}")
        self.earnings_labels['lucro_liquido'].config(
            text=f"R$ {calc['lucro_liquido']:,.2f}")

        # Carregar projeções
        self._load_projections()

    def _load_projections(self):
        # Limpar projeções existentes
        for item in self.proj_tree.get_children():
            self.proj_tree.delete(item)

        # Determinar períodos de projeção
        if self.investment.tipo == 'CDB':
            proj_months = [6, 12, 24, 36]
        else:
            dur = self.investment.duracao_mes or 0
            proj_months = [6]
            if dur >= 12:
                proj_months = [6, 12]
            if dur >= 18:
                proj_months = [6, 12, 18]
            if dur >= 24:
                proj_months = [6, 12, 24]
            if dur > 24 and dur not in proj_months:
                proj_months.append(dur)
            proj_months = sorted(list(set(proj_months)))

        # Adicionar projeções à tabela
        for months in proj_months:
            proj = self.investment.projection_for_period_months(
                months, cdi_lookup_callable=self.db.get_cdi_for_date)

            if self.investment.tipo == 'CDB':
                ir_valor = proj.get(
                    'ir_amount', proj['lucro_bruto'] - proj['lucro_liquido'])
                ir_text = f"R$ {ir_valor:,.2f}"
            else:
                ir_text = "Isento"

            self.proj_tree.insert('', 'end', values=(
                f"{months} meses",
                f"R$ {proj['montante_bruto']:,.2f}",
                f"R$ {proj['lucro_bruto']:,.2f}",
                ir_text,
                f"R$ {proj['montante_liquido']:,.2f}",
                f"R$ {proj['lucro_liquido']:,.2f}"
            ))

    def _delete_investment(self):
        if messagebox.askyesno("Confirmar Exclusão",
                               f"Deseja realmente excluir o investimento '{self.investment.titulo}'?"):
            self.parent.db.delete_investment(self.investment.id)
            self.parent.refresh_table()
            self.destroy()

    def _ask_and_estimate_days(self):
        import threading
        from decimal import Decimal
        import tkinter as tk
        from tkinter import simpledialog, messagebox

        # pedir rendimento informado pelo banco (lucro bruto)
        answer = simpledialog.askstring("Rendimento do Banco",
                                        "Informe o rendimento que o banco mostrou (R$): Ex: 198.56")
        if not answer:
            return

        try:
            val = Decimal(answer.replace(',', '.'))
        except Exception:
            messagebox.showerror("Erro", "Valor inválido")
            return

        # Criar janela de progresso
        progress_window = tk.Toplevel(self)
        progress_window.title("Calculando...")
        progress_label = tk.Label(progress_window, text="Estimando dias...", font=("Verdana", 10, "italic"))
        progress_label.pack(padx=20, pady=20)

        result = {'days': None}

        def calculate():
            result['days'] = self.investment.estimate_days_from_bank_report(
                val,
                cdi_lookup_callable=self.db.get_cdi_for_date,
                callback=lambda d: progress_label.config(text=f"Estimando... Dia {d}")
            )

            # Fecha a janela ao terminar
            progress_window.destroy()

            # Mostra resultado
            if result['days'] is None:
                messagebox.showinfo(
                    "Não encontrado",
                    "Não foi possível estimar os dias usados pelo banco dentro do limite de busca."
                )
                return

            # Mostra estimativa e pergunta se deseja atualizar
            if messagebox.askyesno(
                "Estimativa concluída",
                f"O sistema estimou que o banco considerou {result['days']} dias úteis para chegar ao rendimento informado.\n\n"
                "Deseja atualizar os dados do investimento com base nesse cálculo?"
            ):
                # Recalcula o investimento até o dia correspondente
                bd_count = 0
                cur = self.investment.data_inicio
                while bd_count < result['days']:
                    if is_business_day(cur):
                        bd_count += 1
                    if bd_count < result['days']:
                        cur += timedelta(days=1)

                # Faz o novo cálculo
                new_calc = self.investment.compute_until(
                    cur,
                    cdi_lookup_callable=self.db.get_cdi_for_date
                )

                # Atualiza a interface com os novos valores
                self.info_labels['dias_uteis'].config(text=str(new_calc['days']))
                self.earnings_labels['montante_bruto'].config(
                    text=f"R$ {new_calc['montante_bruto']:,.2f}")
                self.earnings_labels['lucro_bruto'].config(
                    text=f"R$ {new_calc['lucro_bruto']:,.2f}")
                self.earnings_labels['montante_liquido'].config(
                    text=f"R$ {new_calc['montante_liquido']:,.2f}")
                self.earnings_labels['lucro_liquido'].config(
                    text=f"R$ {new_calc['lucro_liquido']:,.2f}")

                if self.investment.tipo == 'CDB':
                    iof_valor = new_calc.get('iof_amount', Decimal('0.00'))
                    iof_pct = new_calc.get('iof_rate', Decimal('0.0')) * 100
                    ir_valor = new_calc.get('ir_amount', Decimal('0.00'))
                    ir_pct = new_calc.get('ir_rate', Decimal('0.0')) * 100
                    self.earnings_labels['iof'].config(
                        text=f"R$ {iof_valor:,.2f} ({iof_pct:.1f}%)")
                    self.earnings_labels['ir'].config(
                        text=f"R$ {ir_valor:,.2f} ({ir_pct:.1f}%)")
                else:
                    self.earnings_labels['iof'].config(text="Isento")
                    self.earnings_labels['ir'].config(text="Isento")

                # Atualiza também as projeções futuras
                self._load_projections()

                messagebox.showinfo(
                    "Atualização concluída",
                    "Os dados do investimento foram atualizados com sucesso!"
                )

        # Inicia o cálculo em thread separada
        thread = threading.Thread(target=calculate, daemon=True)
        thread.start()

        # Espera a thread terminar sem travar a interface
        progress_window.wait_window()

# Janela principal


class InvestApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Gerenciador de Investimentos - CDB & LCA/LCI")
        largura, altura = 1400, 900
        self.configure(bg=COLORS['bg'])

        self.db = Database()

        # CDI padrão (caso não haja checkpoints) - valor inicial razoável
        self.cdi_annual = Decimal("0.1490")

        # Tentar carregar CDI salvo como meta (compatibilidade)
        saved = self.db.get_meta("manual_cdi_annual")
        if saved:
            try:
                self.cdi_annual = Decimal(saved)
            except:
                pass

        self._build_ui()
        self.refresh_table()

        # Centralizar janela
        self.update_idletasks()
        x = (self.winfo_screenwidth() // 2) - (largura // 2)
        y = (self.winfo_screenheight() // 2) - (altura // 2)
        self.geometry(f"{largura}x{altura}+{x}+{y}")

    def _build_ui(self):
        # Container principal
        main_container = tk.Frame(self, bg=COLORS['bg'])
        main_container.pack(fill=tk.BOTH, expand=True)

        # Header
        header_frame = tk.Frame(
            main_container, bg=COLORS['primary'], height=60)
        header_frame.pack(fill=tk.X)
        header_frame.pack_propagate(False)

        header_content = tk.Frame(header_frame, bg=COLORS['primary'])
        header_content.pack(expand=True)

        title_font = font.Font(family="Segoe UI", size=20, weight="bold")
        tk.Label(header_content, text="💰 Gerenciador de Investimentos",
                 font=title_font, bg=COLORS['primary'], fg='white').pack()

        subtitle_font = font.Font(family="Segoe UI", size=10)
        tk.Label(header_content, text="CDB • LCA • LCI",
                 font=subtitle_font, bg=COLORS['primary'], fg='white').pack()

        # Content area
        content_frame = tk.Frame(main_container, bg=COLORS['bg'])
        content_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)

        # Left panel - Formulário
        left_panel = tk.Frame(
            content_frame, bg=COLORS['card'], width=400, relief=tk.FLAT, bd=1)
        left_panel.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 15))
        left_panel.pack_propagate(False)
        left_panel.configure(
            highlightbackground=COLORS['border'], highlightthickness=1)

        form_container = tk.Frame(left_panel, bg=COLORS['card'])
        form_container.pack(padx=20, pady=20)

        # Título do formulário
        form_title = tk.Label(form_container, text="Novo Investimento",
                              font=('Segoe UI', 14, 'bold'), bg=COLORS['card'], fg=COLORS['text'])
        form_title.pack(anchor='w', pady=(0, 20))

        # Campos do formulário
        self._create_form_field(
            form_container, "Título do Investimento:", 'entry_titulo')

        # Tipo
        tk.Label(form_container, text="Tipo:", font=('Segoe UI', 10),
                 bg=COLORS['card'], fg=COLORS['text']).pack(anchor='w', pady=(10, 5))

        self.tipo_var = tk.StringVar(value="CDB")
        tipo_frame = tk.Frame(form_container, bg=COLORS['card'])
        tipo_frame.pack(fill=tk.X, pady=(0, 10))

        for tipo in ["CDB", "LCA_LCI"]:
            rb = tk.Radiobutton(tipo_frame, text=tipo.replace('_', '/'), variable=self.tipo_var,
                                value=tipo, bg=COLORS['card'], font=(
                                    'Segoe UI', 10),
                                activebackground=COLORS['card'], cursor='hand2')
            rb.pack(side=tk.LEFT, padx=(0, 20))

        # Nova opção: escolher se a taxa é % do CDI ou % a.a.
        tk.Label(form_container, text="Tipo de taxa:", font=('Segoe UI', 10),
                 bg=COLORS['card'], fg=COLORS['text']).pack(anchor='w', pady=(10, 5))
        self.rate_type_var = tk.StringVar(value='cdi')
        rate_frame = tk.Frame(form_container, bg=COLORS['card'])
        rate_frame.pack(fill=tk.X, pady=(0, 10))

        tk.Radiobutton(rate_frame, text="% do CDI", variable=self.rate_type_var,
                       value='cdi', bg=COLORS['card'], cursor='hand2').pack(side='left', padx=8)
        tk.Radiobutton(rate_frame, text="% a.a.", variable=self.rate_type_var,
                       value='aa', bg=COLORS['card'], cursor='hand2').pack(side='left', padx=8)

        self._create_form_field(
            form_container, "Taxa (ex: 91 para 91% do CDI ou 8.5 para 8.5% a.a.):", 'entry_perc')
        self._create_form_field(form_container, "Valor (R$):", 'entry_valor')
        self._create_form_field(
            form_container, "Data de Início (DD/MM/AAAA):", 'entry_data')
        self._create_form_field(
            form_container, "Duração em meses (LCA/LCI):", 'entry_dur')

        # Botão salvar
        btn_save = tk.Button(form_container, text="Adicionar Investimento",
                             command=self.on_save, bg=COLORS['success'], fg='white',
                             font=('Segoe UI', 11, 'bold'), padx=20, pady=10,
                             bd=0, cursor='hand2', width=25)
        btn_save.pack(pady=(20, 0))

        # CDI Frame
        cdi_frame = tk.Frame(
            form_container, bg=COLORS['input_bg'], relief=tk.FLAT, bd=1)
        cdi_frame.pack(fill=tk.X, pady=(20, 0))
        cdi_frame.configure(
            highlightbackground=COLORS['border'], highlightthickness=1)

        cdi_content = tk.Frame(cdi_frame, bg=COLORS['input_bg'])
        cdi_content.pack(padx=10, pady=10)

        tk.Label(cdi_content, text="Taxa CDI Anual (%)", font=('Segoe UI', 10, 'bold'),
                 bg=COLORS['input_bg'], fg=COLORS['text']).pack(anchor='w')

        cdi_input_frame = tk.Frame(cdi_content, bg=COLORS['input_bg'])
        cdi_input_frame.pack(fill=tk.X, pady=(5, 0))

        self.entry_cdi = tk.Entry(
            cdi_input_frame, font=('Segoe UI', 10), width=10)
        self.entry_cdi.pack(side=tk.LEFT)
        self.entry_cdi.insert(0, f"{self.cdi_annual * 100:.2f}")

        btn_update_cdi = tk.Button(cdi_input_frame, text="Atualizar (cria checkpoint hoje)",
                                   command=self.on_update_cdi_manual,
                                   bg=COLORS['primary'], fg='white',
                                   font=('Segoe UI', 9, 'bold'), padx=10, pady=3,
                                   bd=0, cursor='hand2')
        btn_update_cdi.pack(side=tk.LEFT, padx=(10, 0))

        self.lbl_cdi_status = tk.Label(cdi_content, text=f"CDI atual: {self.cdi_annual * 100:.2f}% a.a.",
                                       font=('Segoe UI', 9), bg=COLORS['input_bg'],
                                       fg=COLORS['text_secondary'])
        self.lbl_cdi_status.pack(anchor='w', pady=(5, 0))

        # Right panel - Tabela
        right_panel = tk.Frame(
            content_frame, bg=COLORS['card'], relief=tk.FLAT, bd=1)
        right_panel.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        right_panel.configure(
            highlightbackground=COLORS['border'], highlightthickness=1)

        table_container = tk.Frame(right_panel, bg=COLORS['card'])
        table_container.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)

        # Título da tabela com resumo
        table_header = tk.Frame(table_container, bg=COLORS['card'])
        table_header.pack(fill=tk.X, pady=(0, 15))

        tk.Label(table_header, text="Seus Investimentos",
                 font=('Segoe UI', 14, 'bold'), bg=COLORS['card'],
                 fg=COLORS['text']).pack(side=tk.LEFT)

        self.lbl_summary = tk.Label(table_header, font=('Segoe UI', 10),
                                    bg=COLORS['card'], fg=COLORS['text_secondary'])
        self.lbl_summary.pack(side=tk.RIGHT)

        # Tabela
        columns = ('Título', 'Tipo', 'Taxa', 'Valor Investido',
                   'Montante Atual', 'Lucro Líquido', 'Rendimento')
        self.tree = ttk.Treeview(
            table_container, columns=columns, show='headings', height=15)

        # Configurar colunas
        self.tree.heading('Título', text='Título')
        self.tree.heading('Tipo', text='Tipo')
        self.tree.heading('Taxa', text='Taxa')
        self.tree.heading('Valor Investido', text='Valor Investido')
        self.tree.heading('Montante Atual', text='Montante Atual')
        self.tree.heading('Lucro Líquido', text='Lucro Líquido')
        self.tree.heading('Rendimento', text='Rendimento')

        self.tree.column('Título', width=200)
        self.tree.column('Tipo', width=80, anchor='center')
        self.tree.column('Taxa', width=120, anchor='center')
        self.tree.column('Valor Investido', width=120, anchor='e')
        self.tree.column('Montante Atual', width=120, anchor='e')
        self.tree.column('Lucro Líquido', width=120, anchor='e')
        self.tree.column('Rendimento', width=100, anchor='center')

        self.tree.pack(fill=tk.BOTH, expand=True)

        btn_export = tk.Button(right_panel, text="📊 Exportar Excel",
                               command=self.export_to_excel,
                               bg=COLORS['primary'], fg='white',
                               font=('Segoe UI', 11, 'bold'),
                               padx=25, pady=10, bd=0, cursor='hand2')
        btn_export.pack(side=tk.BOTTOM, pady=(10, 15))

        # Evento de duplo clique para abrir detalhes
        self.tree.bind("<Double-1>", self.on_tree_double_click)

        # Estilo
        style = ttk.Style()
        style.theme_use('clam')
        style.configure("Treeview", background=COLORS['input_bg'], fieldbackground=COLORS['input_bg'],
                        font=('Segoe UI', 10), rowheight=28)
        style.configure("Treeview.Heading", font=('Segoe UI', 10, 'bold'))

    def _create_form_field(self, container, label_text, entry_attr):
        tk.Label(container, text=label_text, font=('Segoe UI', 10),
                 bg=COLORS['card'], fg=COLORS['text']).pack(anchor='w', pady=(10, 5))
        entry = tk.Entry(container, font=('Segoe UI', 10), width=30)
        entry.pack(fill=tk.X, pady=(0, 5))
        setattr(self, entry_attr, entry)

    def on_save(self):
        try:
            titulo = self.entry_titulo.get().strip()
            tipo = self.tipo_var.get()
            perc_cdi = Decimal(self.entry_perc.get().replace(',', '.'))
            valor = Decimal(self.entry_valor.get().replace(',', '.'))
            data_inicio = datetime.strptime(
                self.entry_data.get().strip(), "%d/%m/%Y").date()
            duracao_mes = int(self.entry_dur.get()
                              ) if self.entry_dur.get().strip() else None
            rate_type = self.rate_type_var.get()

            if not titulo:
                raise ValueError("Título inválido")

            # salva perc_cdi como número (ex: 91 ou 8.5)
            self.db.save_investment(titulo, tipo, float(perc_cdi), float(
                valor), data_inicio.strftime("%Y-%m-%d"), duracao_mes, rate_type)
            messagebox.showinfo("Sucesso", "Investimento adicionado!")
            self.refresh_table()
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível salvar: {e}")

    def refresh_table(self):
        rows = self.db.list_investments()

        for item in self.tree.get_children():
            self.tree.delete(item)

            rows = self.db.list_investments()
            total_valor = Decimal("0")
            total_montante = Decimal("0")

        total_valor = Decimal("0")
        total_montante = Decimal("0")

        for row in rows:
            inv = Investment(row)
            calc = inv.compute_until(
                date.today(), cdi_lookup_callable=self.db.get_cdi_for_date)

            rendimento_pct = (calc['lucro_liquido'] /
                              inv.valor * 100) if inv.valor > 0 else 0

            # texto da coluna Taxa conforme tipo
            if inv.rate_type == 'aa':
                taxa_text = f"{inv.perc_cdi*100:.2f}% a.a."
            else:
                taxa_text = f"{inv.perc_cdi*100:.1f}% CDI"

            self.tree.insert('', 'end', iid=str(inv.id), values=(
                inv.titulo,
                inv.tipo,
                taxa_text,
                f"R$ {inv.valor:,.2f}",
                f"R$ {calc['montante_liquido']:,.2f}",
                f"R$ {calc['lucro_liquido']:,.2f}",
                f"{rendimento_pct:.2f}%"
            ))

            total_valor += inv.valor
            total_montante += calc['montante_liquido']

        lucro_total = total_montante - total_valor
        perc_val = ((total_montante / total_valor - 1)
                    * 100) if total_valor > 0 else 0

        self.lbl_summary.config(
            text=f"Total Investido: R$ {total_valor:,.2f} | Total Atual: R$ {total_montante:,.2f} | Valorização: {perc_val:.2f}%"
        )

    def on_tree_double_click(self, event):
        item_id = self.tree.selection()
        if item_id:
            inv_id = int(item_id[0])
            row = [r for r in self.db.list_investments() if r["id"]
                   == inv_id][0]
            inv = Investment(row)
            InvestmentDetailsWindow(self, inv, self.db)

    def on_update_cdi_manual(self):
        try:
            valor = Decimal(self.entry_cdi.get().replace(',', '.')) / 100
            # insere checkpoint válido a partir de hoje
            since = date.today().strftime("%Y-%m-%d")
            self.db.insert_cdi_checkpoint(since, float(valor))
            # salvar também em meta para compatibilidade
            self.db.set_meta("manual_cdi_annual", str(valor))
            self.cdi_annual = valor
            self.lbl_cdi_status.config(
                text=f"CDI atual: {valor*100:.2f}% a.a. (válido desde {since})")
            self.refresh_table()
        except Exception as e:
            messagebox.showerror("Erro", f"CDI inválido: {e}")

    def export_to_excel(self):
        try:
            file_path = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                                     filetypes=[
                                                         ("Excel Files", "*.xlsx")],
                                                     title="Salvar Investimentos")
            if not file_path:
                return

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Investimentos"

            headers = ['Título', 'Tipo', 'Taxa', 'Valor Investido',
                       'Montante Atual', 'Lucro Líquido', 'Rendimento']
            ws.append(headers)

            for item_id in self.tree.get_children():
                ws.append(self.tree.item(item_id)['values'])

            wb.save(file_path)
            messagebox.showinfo("Exportação Concluída",
                                f"Arquivo salvo em: {file_path}")
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao exportar: {e}")


if __name__ == "__main__":
    app = InvestApp()
    app.mainloop()
