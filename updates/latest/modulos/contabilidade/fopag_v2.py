"""
Análise de Conta Contábil - Débito x Crédito
----------------------------------------------
Importa uma base exportada (colunas: DEBITO, CREDITO, VALOR EVENTO, DESCRICAO,
DATA, CODCOLIGADA, CNPJ, COD_EVENTO) e calcula:

  1. O saldo (Débito - Crédito) de UMA conta específica informada pelo usuário.
  2. Uma visão consolidada de TODAS as contas presentes na base (débito, crédito
     e saldo por conta), permitindo enxergar o comportamento de cada conta.
  3. Um de-para entre a base (por COD_EVENTO, considerando TODAS as contas) e
     uma Folha Analítica/Sintética em PDF (por Cod), apontando divergências
     de valor e eventos presentes em apenas um dos dois lados.
  4. Uma comparação 3 vias (Base x PDF x Razão) restrita à conta informada:
     casa cada evento (COD_EVENTO/Cod) com o lançamento correspondente no
     Razão (Modelo I, .xlsx ou .ods), casado por valor + lado (débito ou
     crédito), trazendo o histórico e a sequência do razão lado a lado.

Requisitos: pandas, openpyxl, pdfplumber, odfpy
(pip install pandas openpyxl pdfplumber odfpy)
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os


# ----------------------------------------------------------------------------
# Tema (paleta escura "slate", seguindo o padrão já usado nas outras telas)
# ----------------------------------------------------------------------------
from core import theme as _t   # identidade visual do Prisma (core/theme.py)


class Theme:
    BG = _t.BG_APP
    BG_PANEL = _t.CARD_BG
    BG_CARD = _t.SURFACE2
    FG = _t.FG_TEXT
    FG_MUTED = _t.FG_MUTED
    ACCENT = _t.ACCENT_BLUE
    GREEN = _t.ACCENT_GREEN
    RED = _t.ACCENT_RED
    BORDER = _t.GRID_LINE
    SELECT = _t.SEL_BG
    WARN = _t.ACCENT_ORANGE
    CYAN = _t.ACCENT_CYAN
    FONT = ("Segoe UI", 10)
    FONT_BOLD = ("Segoe UI", 10, "bold")
    FONT_TITLE = ("Segoe UI", 14, "bold")
    FONT_BIG = ("Segoe UI", 20, "bold")


# regras (leitura da base/PDF/razão, comparações e exportações): folha_regras.py (as mesmas da tela nova)
from folha_regras import (  # noqa: E402,F401 — nomes reexportados para quem importava daqui
    COL_CODCOLIGADA, COL_CREDITO, COL_DATA, COL_DEBITO, COL_DESC, COL_VALOR, OPCAO_TOTAL, SemCodEvento,
    _clean_pdf_text, _extrair_evento_cod_conta_partida, _normalizar_texto, _parse_valor_br, _seq_para_exibicao,
    carregar_mapeamento_pemazaweb, comparar_pdf, comparar_tres_vias, exportar_excel as _exportar_excel, fmt,
    gerar_linhas_txt_folha, gravar_txt_folha, ler_base, ler_razao, listar_sheets_razao, montar_crosswalk_evento_cod,
    parse_folha_analitica, parse_razao, razao_da_filial, resolver_cod4_por_similaridade, resumo_conta, status_3vias,
    visao_por_conta,
)


class _FopagFrame:
    """
    Constrói a tela de Análise de Conta Contábil x Folha (PDF) dentro de um
    'master' já existente (um tk.Toplevel aberto pelo menu principal, por
    exemplo), em vez de criar sua própria janela raiz (tk.Tk).
    """

    def __init__(self, master):
        self.master = master
        master.title("Análise de Conta Contábil - Débito x Crédito")
        master.geometry("1100x680")
        master.configure(bg=Theme.BG)
        master.minsize(900, 560)

        self.df = None          # base completa importada (xlsx)
        self.file_path = None
        self.pdf_records = None  # lançamentos extraídos do PDF (folha analítica)
        self.pdf_path = None
        self.df_razao = None     # lançamentos extraídos do Razão (xlsx/ods) — filial/total selecionado
        self.razao_path = None
        self.pemazaweb_path = None   # caminho do xlsx com aba PemazaWeb (de-para de rubricas)
        self._df_razao_por_filial = {}  # {nome_da_sheet: DataFrame} — uma entrada por filial
        self._df_divergencias = None
        self._df_tres_vias = None

        self._build_style()
        self._build_layout()

    # ------------------------------------------------------------------
    # Estilo ttk
    # ------------------------------------------------------------------
    def _build_style(self):
        style = ttk.Style(self.master)
        style.theme_use("clam")

        style.configure("TFrame", background=Theme.BG)
        style.configure("Panel.TFrame", background=Theme.BG_PANEL)
        style.configure("Card.TFrame", background=Theme.BG_CARD)

        style.configure("TLabel", background=Theme.BG, foreground=Theme.FG, font=Theme.FONT)
        style.configure("Panel.TLabel", background=Theme.BG_PANEL, foreground=Theme.FG, font=Theme.FONT)
        style.configure("Card.TLabel", background=Theme.BG_CARD, foreground=Theme.FG, font=Theme.FONT)
        style.configure("Muted.TLabel", background=Theme.BG, foreground=Theme.FG_MUTED, font=Theme.FONT)
        style.configure("Title.TLabel", background=Theme.BG, foreground=Theme.FG, font=Theme.FONT_TITLE)
        style.configure("CardTitle.TLabel", background=Theme.BG_CARD, foreground=Theme.FG_MUTED, font=Theme.FONT_BOLD)
        style.configure("CardValue.TLabel", background=Theme.BG_CARD, foreground=Theme.FG, font=Theme.FONT_BIG)

        style.configure("TButton", background=Theme.ACCENT, foreground="white",
                         font=Theme.FONT_BOLD, padding=8, borderwidth=0)
        style.map("TButton", background=[("active", "#3b66d9")])

        style.configure("TEntry", fieldbackground=Theme.BG_CARD, foreground=Theme.FG,
                         insertcolor=Theme.FG, borderwidth=1)

        style.configure("Treeview",
                         background=Theme.BG_CARD, fieldbackground=Theme.BG_CARD,
                         foreground=Theme.FG, rowheight=26, font=Theme.FONT, borderwidth=0)
        style.configure("Treeview.Heading", background=Theme.BG, foreground=Theme.CYAN,
                         font=("Segoe UI", 8, "bold"), relief="flat", padding=(6, 6))
        style.map("Treeview", background=[("selected", Theme.SELECT)],
                  foreground=[("selected", Theme.FG)])

    # ------------------------------------------------------------------
    # Layout
    # ------------------------------------------------------------------
    def _build_layout(self):
        # ---- Topo: importação + conta alvo ----
        top = ttk.Frame(self.master, style="Panel.TFrame", padding=15)
        top.pack(fill="x", padx=0, pady=0)

        ttk.Label(top, text="Análise de Conta Contábil", style="Title.TLabel",
                  background=Theme.BG_PANEL).grid(row=0, column=0, columnspan=5, sticky="w", pady=(0, 10))

        ttk.Button(top, text="📂 Importar Base (.xlsx)", command=self.importar_base).grid(
            row=1, column=0, padx=(0, 10), sticky="w")

        self.lbl_arquivo = ttk.Label(top, text="Nenhum arquivo importado", style="Panel.TLabel",
                                      foreground=Theme.FG_MUTED)
        self.lbl_arquivo.grid(row=1, column=1, columnspan=2, sticky="w")

        ttk.Label(top, text="Conta a analisar:", style="Panel.TLabel").grid(
            row=1, column=3, sticky="e", padx=(20, 6))
        self.entry_conta = ttk.Entry(top, width=16, font=Theme.FONT)
        self.entry_conta.insert(0, "214.04.001")
        self.entry_conta.grid(row=1, column=4, sticky="w")

        ttk.Button(top, text="Calcular", command=self.calcular).grid(row=1, column=5, padx=(10, 0))

        ttk.Separator(top, orient="vertical").grid(row=1, column=6, sticky="ns", padx=15)

        ttk.Button(top, text="📄 Importar Folha (PDF)", command=self.importar_pdf).grid(
            row=1, column=7, padx=(0, 10))
        self.lbl_pdf = ttk.Label(top, text="Nenhum PDF importado", style="Panel.TLabel",
                                  foreground=Theme.FG_MUTED)
        self.lbl_pdf.grid(row=1, column=8, sticky="w")

        ttk.Button(top, text="🔀 Comparar", command=self.comparar_com_pdf).grid(
            row=1, column=9, padx=(10, 0))

        top.columnconfigure(2, weight=1)

        # ---- Segunda linha: Razão + comparação 3 vias ----
        ttk.Button(top, text="📘 Importar Razão (.xlsx/.ods)", command=self.importar_razao).grid(
            row=2, column=0, padx=(0, 10), pady=(8, 0), sticky="w")
        self.lbl_razao = ttk.Label(top, text="Nenhum razão importado", style="Panel.TLabel",
                                    foreground=Theme.FG_MUTED)
        self.lbl_razao.grid(row=2, column=1, columnspan=2, pady=(8, 0), sticky="w")

        # Linha 3: PemazaWeb (de-para de rubricas)
        ttk.Button(top, text="📋 Importar PemazaWeb (.xlsx)", command=self.importar_pemazaweb).grid(
            row=3, column=0, padx=(0, 10), pady=(8, 0), sticky="w")
        self.lbl_pemazaweb = ttk.Label(top, text="PemazaWeb não importado (opcional — enriquece rubricas no Razão)",
                                        style="Panel.TLabel", foreground=Theme.FG_MUTED)
        self.lbl_pemazaweb.grid(row=3, column=1, columnspan=5, pady=(8, 0), sticky="w")

        self.lbl_filial = ttk.Label(top, text="Filial:", style="Panel.TLabel")
        self.lbl_filial.grid(row=2, column=3, sticky="e", padx=(20, 6), pady=(8, 0))
        self.combo_filial = ttk.Combobox(top, width=24, state="disabled", font=Theme.FONT)
        self.combo_filial.grid(row=2, column=4, sticky="w", pady=(8, 0))
        self.combo_filial.bind("<<ComboboxSelected>>", self._aplicar_filial_razao)
        # some até um Razão com mais de uma sheet ser importado
        self.lbl_filial.grid_remove()
        self.combo_filial.grid_remove()

        ttk.Button(top, text="🔗 Comparar 3 Vias (Base × PDF × Razão)",
                   command=self.comparar_tres_vias).grid(
            row=2, column=7, columnspan=3, pady=(8, 0), sticky="w")

        # ---- Cards de resumo da conta selecionada ----
        cards = ttk.Frame(self.master, style="TFrame", padding=(15, 15, 15, 5))
        cards.pack(fill="x")

        self.card_conta = self._make_card(cards, "CONTA", "-")
        self.card_conta.grid(row=0, column=0, padx=(0, 10), sticky="nsew")

        self.card_debito = self._make_card(cards, "TOTAL DÉBITO", "R$ 0,00")
        self.card_debito.grid(row=0, column=1, padx=10, sticky="nsew")

        self.card_credito = self._make_card(cards, "TOTAL CRÉDITO", "R$ 0,00")
        self.card_credito.grid(row=0, column=2, padx=10, sticky="nsew")

        self.card_saldo = self._make_card(cards, "SALDO (DÉBITO - CRÉDITO)", "R$ 0,00")
        self.card_saldo.grid(row=0, column=3, padx=(10, 0), sticky="nsew")

        for i in range(4):
            cards.columnconfigure(i, weight=1)

        # ---- Notebook: Visão por Conta / Lançamentos da conta ----
        notebook_frame = ttk.Frame(self.master, style="TFrame", padding=15)
        notebook_frame.pack(fill="both", expand=True)

        nb_style = ttk.Style(self.master)
        nb_style.configure("TNotebook", background=Theme.BG, borderwidth=0)
        nb_style.configure("TNotebook.Tab", background=Theme.BG_PANEL, foreground=Theme.FG,
                            padding=(14, 8), font=Theme.FONT_BOLD)
        nb_style.map("TNotebook.Tab", background=[("selected", Theme.ACCENT)])

        self.nb = ttk.Notebook(notebook_frame)
        self.nb.pack(fill="both", expand=True)

        # Aba 1: visão por conta
        aba_contas = ttk.Frame(self.nb, style="TFrame")
        self.nb.add(aba_contas, text="Visão por Conta")
        self._build_tree_contas(aba_contas)

        # Aba 2: lançamentos da conta filtrada
        aba_lanc = ttk.Frame(self.nb, style="TFrame")
        self.nb.add(aba_lanc, text="Lançamentos da Conta")
        self._build_tree_lancamentos(aba_lanc)

        # Aba 3: de-para / divergências com o PDF (folha analítica)
        aba_div = ttk.Frame(self.nb, style="TFrame")
        self.nb.add(aba_div, text="Divergências x PDF")
        self._build_tree_divergencias(aba_div)

        # Aba 4: comparação 3 vias (Base x PDF x Razão), restrita à conta alvo
        aba_3vias = ttk.Frame(self.nb, style="TFrame")
        self.nb.add(aba_3vias, text="Comparação 3 Vias")
        self._build_tree_tres_vias(aba_3vias)

        # ---- Rodapé: exportar ----
        footer = ttk.Frame(self.master, style="TFrame", padding=(15, 0, 15, 15))
        footer.pack(fill="x")
        ttk.Button(footer, text="💾 Exportar Visão por Conta (.xlsx)",
                   command=self.exportar_excel).pack(side="right")
        ttk.Button(footer, text="📤 Exportar TXT Folha",
                   command=self.exportar_txt_folha).pack(side="right", padx=(0, 10))

        self.lbl_status = ttk.Label(footer, text="", style="Muted.TLabel")
        self.lbl_status.pack(side="left")

    def _make_card(self, parent, titulo, valor):
        frame = ttk.Frame(parent, style="Card.TFrame", padding=15)
        ttk.Label(frame, text=titulo, style="CardTitle.TLabel").pack(anchor="w")
        lbl_valor = ttk.Label(frame, text=valor, style="CardValue.TLabel")
        lbl_valor.pack(anchor="w", pady=(6, 0))
        frame.lbl_valor = lbl_valor
        return frame

    def _build_tree_contas(self, parent):
        cols = ("conta", "debito", "credito", "saldo", "qtd")
        tree = ttk.Treeview(parent, columns=cols, show="headings", selectmode="browse")
        headers = {
            "conta": ("Conta", 140),
            "debito": ("Total Débito", 150),
            "credito": ("Total Crédito", 150),
            "saldo": ("Saldo (Déb - Créd)", 160),
            "qtd": ("Qtd. Lançamentos", 130),
        }
        for c in cols:
            text, width = headers[c]
            tree.heading(c, text=text, command=lambda cc=c: self._sort_tree(tree, cc, False))
            tree.column(c, width=width, anchor="center" if c != "conta" else "w")

        vsb = ttk.Scrollbar(parent, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        tree.tag_configure("pos", foreground=Theme.GREEN)
        tree.tag_configure("neg", foreground=Theme.RED)
        tree.tag_configure("alvo", background=Theme.SELECT)

        self.tree_contas = tree

    def _build_tree_lancamentos(self, parent):
        cols = ("data", "debito", "credito", "valor", "descricao", "cod_evento")
        tree = ttk.Treeview(parent, columns=cols, show="headings", selectmode="browse")
        headers = {
            "data": ("Data", 100),
            "debito": ("Débito", 110),
            "credito": ("Crédito", 110),
            "valor": ("Valor", 120),
            "descricao": ("Descrição", 320),
            "cod_evento": ("Cód. Evento", 100),
        }
        for c in cols:
            text, width = headers[c]
            tree.heading(c, text=text)
            tree.column(c, width=width, anchor="center" if c != "descricao" else "w")

        vsb = ttk.Scrollbar(parent, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        self.tree_lanc = tree

    def _build_tree_divergencias(self, parent):
        info = ttk.Label(
            parent,
            text="De-Para por Código de Evento — TODAS as contas da base (COD_EVENTO  ↔  Cod da folha em PDF)",
            style="Muted.TLabel", padding=(0, 0, 0, 8)
        )
        info.pack(anchor="w")

        cols = ("cod", "descricao", "debito", "credito", "valor_base", "valor_pdf", "diferenca", "status")
        tree = ttk.Treeview(parent, columns=cols, show="headings", selectmode="browse")
        headers = {
            "cod": ("Cód. Evento", 85),
            "descricao": ("Descrição", 230),
            "debito": ("Conta Débito", 110),
            "credito": ("Conta Crédito", 110),
            "valor_base": ("Valor na Base", 120),
            "valor_pdf": ("Valor no PDF", 120),
            "diferenca": ("Diferença", 120),
            "status": ("Status", 150),
        }
        for c in cols:
            text, width = headers[c]
            tree.heading(c, text=text, command=lambda cc=c: self._sort_tree(tree, cc, False))
            tree.column(c, width=width, anchor="center" if c != "descricao" else "w")

        vsb = ttk.Scrollbar(parent, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        tree.tag_configure("ok", foreground=Theme.GREEN)
        tree.tag_configure("divergente", foreground=Theme.RED)
        tree.tag_configure("so_base", foreground=Theme.WARN)
        tree.tag_configure("so_pdf", foreground=Theme.WARN)

        self.tree_div = tree

    def _build_tree_tres_vias(self, parent):
        info = ttk.Label(
            parent,
            text=("Base (COD_EVENTO) × PDF (Cod) × Razão (casado por valor + lado "
                  "Débito/Crédito) — restrito à conta informada em 'Conta a analisar'"),
            style="Muted.TLabel", padding=(0, 0, 0, 8)
        )
        info.pack(anchor="w")

        cols = ("cod", "descricao", "lado", "valor_base", "valor_pdf", "valor_razao",
                 "historico_razao", "evento_cod_razao", "rubrica_razao", "seq_razao", "status")
        tree = ttk.Treeview(parent, columns=cols, show="headings", selectmode="browse")
        headers = {
            "cod": ("Cód. Evento", 85),
            "descricao": ("Descrição", 200),
            "lado": ("Lado", 70),
            "valor_base": ("Valor Base", 110),
            "valor_pdf": ("Valor PDF", 110),
            "valor_razao": ("Valor Razão", 110),
            "historico_razao": ("Histórico (Razão)", 260),
            "evento_cod_razao": ("Cód. Conta Partida", 130),
            "rubrica_razao": ("Rubrica PemazaWeb", 200),
            "seq_razao": ("Seq. Razão", 90),
            "status": ("Status", 150),
        }
        for c in cols:
            text, width = headers[c]
            tree.heading(c, text=text, command=lambda cc=c: self._sort_tree(tree, cc, False))
            tree.column(c, width=width,
                        anchor="center" if c not in ("descricao", "historico_razao", "rubrica_razao") else "w")

        vsb = ttk.Scrollbar(parent, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        tree.tag_configure("ok", foreground=Theme.GREEN)
        tree.tag_configure("divergente", foreground=Theme.RED)
        tree.tag_configure("parcial", foreground=Theme.WARN)

        self.tree_3vias = tree

    def _sort_tree(self, tree, col, reverse):
        def parse(v):
            try:
                return float(str(v).replace("R$", "").replace(".", "").replace(",", ".").strip())
            except ValueError:
                return v
        data = [(tree.set(k, col), k) for k in tree.get_children("")]
        data.sort(key=lambda t: parse(t[0]), reverse=reverse)
        for i, (_, k) in enumerate(data):
            tree.move(k, "", i)
        tree.heading(col, command=lambda: self._sort_tree(tree, col, not reverse))

    # ------------------------------------------------------------------
    # Ações
    # ------------------------------------------------------------------
    def importar_base(self):
        path = filedialog.askopenfilename(
            title="Selecione a base exportada",
            filetypes=[("Arquivos Excel", "*.xlsx *.xls")]
        )
        if not path:
            return
        try:
            df = ler_base(path)
        except ValueError as e:
            messagebox.showerror("Colunas não encontradas", str(e))
            return
        except Exception as e:
            messagebox.showerror("Erro ao importar", f"Não foi possível ler o arquivo:\n{e}")
            return

        self.df = df
        self.file_path = path
        self.lbl_arquivo.configure(text=f"{os.path.basename(path)}  ({len(df)} lançamentos)")
        self.lbl_status.configure(text="Base importada com sucesso. Informe a conta e clique em Calcular.")

        # calcula automaticamente com a conta default já preenchida
        self.calcular()

    def importar_pemazaweb(self):
        path = filedialog.askopenfilename(
            title="Selecione o arquivo com a aba PemazaWeb",
            filetypes=[("Arquivos Excel", "*.xlsx *.xls")]
        )
        if not path:
            return
        try:
            mapa = carregar_mapeamento_pemazaweb(path)
        except Exception as e:
            messagebox.showerror("Erro ao importar PemazaWeb", f"Não foi possível ler o arquivo:\n{e}")
            return
        if not mapa:
            messagebox.showwarning(
                "Aba não encontrada",
                "Não encontrei a aba 'PemazaWeb' no arquivo selecionado ou ela está vazia.\n"
                "Verifique o nome da aba e as colunas CONTAS, DÉBITO e CRÉDITO."
            )
            return
        self.pemazaweb_path = path
        self.lbl_pemazaweb.configure(
            text=f"{os.path.basename(path)}  ({len(mapa)} código(s) mapeados)",
            foreground=Theme.FG
        )
        self.lbl_status.configure(text="PemazaWeb importado. Re-importe o Razão para aplicar o de-para de rubricas.")

    def calcular(self):
        if self.df is None:
            messagebox.showwarning("Atenção", "Importe uma base antes de calcular.")
            return

        conta = self.entry_conta.get().strip()
        if not conta:
            messagebox.showwarning("Atenção", "Informe a conta que deseja analisar.")
            return

        r = resumo_conta(self.df, conta)
        if not r["encontrada"]:
            self.lbl_status.configure(
                text=f"Atenção: a conta '{conta}' não foi encontrada na base importada.")

        self.card_conta.lbl_valor.configure(text=conta if r["encontrada"] else f"{conta} (não encontrada)")
        self.card_debito.lbl_valor.configure(text=self._fmt(r["debito"]))
        self.card_credito.lbl_valor.configure(text=self._fmt(r["credito"]))
        self.card_saldo.lbl_valor.configure(
            text=self._fmt(r["saldo"]),
            foreground=Theme.GREEN if r["saldo"] >= 0 else Theme.RED
        )

        for row in self.tree_lanc.get_children():
            self.tree_lanc.delete(row)
        for l in r["lancamentos"]:
            self.tree_lanc.insert("", "end", values=(
                l["data"], l["debito"], l["credito"], self._fmt(l["valor"]), l["descricao"], l["cod_evento"],
            ))

        self._calcular_visao_por_conta(conta)

        self.lbl_status.configure(
            text=f"Cálculo realizado para a conta {conta} — {len(r['lancamentos'])} lançamento(s) encontrado(s)."
        )

    def importar_pdf(self):
        path = filedialog.askopenfilename(
            title="Selecione a Folha Analítica (PDF)",
            filetypes=[("Arquivos PDF", "*.pdf")]
        )
        if not path:
            return
        try:
            records = parse_folha_analitica(path)
        except Exception as e:
            messagebox.showerror("Erro ao importar PDF", f"Não foi possível ler o PDF:\n{e}")
            return

        if not records:
            messagebox.showwarning(
                "Nenhum lançamento encontrado",
                "Não consegui reconhecer o layout esperado (Cod/Descrição/N.F./Ref/Valor) "
                "neste PDF. Verifique se é uma Folha Analítica no formato padrão."
            )
            return

        self.pdf_records = records
        self.pdf_path = path
        qtd_base = sum(1 for r in records if not r["is_base"])
        self.lbl_pdf.configure(text=f"{os.path.basename(path)}  ({qtd_base} eventos, {len(records)-qtd_base} bases)")
        self.lbl_status.configure(text="PDF importado. Clique em Comparar para gerar o de-para.")

    def importar_razao(self):
        path = filedialog.askopenfilename(
            title="Selecione o Razão (Modelo I)",
            filetypes=[("Planilhas", "*.xlsx *.xls *.ods")]
        )
        if not path:
            return

        try:
            df_por_filial, erros = ler_razao(path, self.pemazaweb_path)
        except Exception as e:
            messagebox.showerror("Erro ao importar Razão", f"Não foi possível ler o arquivo:\n{e}")
            return

        if not df_por_filial:
            detalhe = "\n".join(erros)
            messagebox.showwarning(
                "Nenhum lançamento encontrado",
                "Não encontrei linhas de lançamento no formato esperado (Razão Modelo I) "
                "em nenhuma planilha do arquivo." + (f"\n\nDetalhes:\n{detalhe}" if detalhe else "")
            )
            return

        self._df_razao_por_filial = df_por_filial
        self.razao_path = path

        filiais = list(df_por_filial.keys())
        if len(filiais) > 1:
            # múltiplas filiais: mostra o seletor, com "TOTAL" como padrão
            self.combo_filial.configure(values=filiais + [OPCAO_TOTAL], state="readonly")
            self.combo_filial.set(OPCAO_TOTAL)
            self.lbl_filial.grid()
            self.combo_filial.grid()
        else:
            self.combo_filial.configure(values=filiais, state="disabled")
            self.combo_filial.set(filiais[0])
            self.lbl_filial.grid_remove()
            self.combo_filial.grid_remove()

        self._aplicar_filial_razao()

    def _aplicar_filial_razao(self, event=None):
        """Aplica a filial (ou o total) escolhida: self.df_razao é o usado na Comparação 3 Vias."""
        if not self._df_razao_por_filial:
            return
        sel = self.combo_filial.get()
        df_r = razao_da_filial(self._df_razao_por_filial, sel)
        if df_r is None:
            return
        self.df_razao = df_r
        desc_filial = (f"TOTAL — {len(self._df_razao_por_filial)} filial(is)" if sel.startswith("TOTAL")
                       else f"Filial: {sel}")
        self.lbl_razao.configure(
            text=f"{os.path.basename(self.razao_path)} — {desc_filial}  "
                 f"({len(self.df_razao)} lançamento(s))"
        )
        self.lbl_status.configure(
            text="Razão importado. Clique em 'Comparar 3 Vias' para gerar o de-para."
        )

    def comparar_com_pdf(self):
        if self.df is None:
            messagebox.showwarning("Atenção", "Importe a base (.xlsx) antes de comparar.")
            return
        if not self.pdf_records:
            messagebox.showwarning("Atenção", "Importe o PDF da Folha Analítica antes de comparar.")
            return
        try:
            self._df_divergencias = comparar_pdf(self.df, self.pdf_records)
        except SemCodEvento as e:
            messagebox.showerror("Coluna não encontrada", str(e))
            return

        for row in self.tree_div.get_children():
            self.tree_div.delete(row)
        tags = {"OK": "ok", "DIVERGENTE": "divergente", "SÓ NA BASE (XLSX)": "so_base", "SÓ NO PDF": "so_pdf"}
        for d in self._df_divergencias:
            self.tree_div.insert("", "end", values=(
                d["Cód. Evento"],
                d["Descrição"],
                d["Conta Débito"] or "—",
                d["Conta Crédito"] or "—",
                self._fmt(d["Valor na Base"]) if d["Valor na Base"] is not None else "—",
                self._fmt(d["Valor no PDF"]) if d["Valor no PDF"] is not None else "—",
                self._fmt(d["Diferença"]),
                d["Status"],
            ), tags=(tags[d["Status"]],))

        n_ok = sum(1 for d in self._df_divergencias if d["Status"] == "OK")
        n_div = sum(1 for d in self._df_divergencias if d["Status"] == "DIVERGENTE")
        n_so_base = sum(1 for d in self._df_divergencias if d["Status"] == "SÓ NA BASE (XLSX)")
        n_so_pdf = sum(1 for d in self._df_divergencias if d["Status"] == "SÓ NO PDF")

        self.nb.select(2)
        self.lbl_status.configure(
            text=(f"Comparação concluída — {n_ok} OK · {n_div} divergente(s) · "
                  f"{n_so_base} só na base · {n_so_pdf} só no PDF.")
        )

    def comparar_tres_vias(self):
        if self.df is None:
            messagebox.showwarning("Atenção", "Importe a base (.xlsx) antes de comparar.")
            return
        if not self.pdf_records:
            messagebox.showwarning("Atenção", "Importe o PDF da Folha antes de comparar.")
            return
        if self.df_razao is None:
            messagebox.showwarning("Atenção", "Importe o Razão (.xlsx/.ods) antes de comparar.")
            return

        conta = self.entry_conta.get().strip()
        if not conta:
            messagebox.showwarning("Atenção", "Informe a conta que deseja analisar.")
            return
        try:
            resultados = comparar_tres_vias(self.df, self.pdf_records, self.df_razao, conta, self.pemazaweb_path)
        except SemCodEvento as e:
            messagebox.showerror("Coluna não encontrada", str(e))
            return
        self._df_tres_vias = resultados

        for row in self.tree_3vias.get_children():
            self.tree_3vias.delete(row)

        for d in resultados:
            tag = {"OK": "ok", "DIVERGENTE": "divergente"}.get(d["Status"], "parcial")
            self.tree_3vias.insert("", "end", values=(
                d["Cód. Evento"],
                d["Descrição"],
                d["Lado"],
                self._fmt(d["Valor Base"]) if d["Valor Base"] is not None else "—",
                self._fmt(d["Valor PDF"]) if d["Valor PDF"] is not None else "—",
                self._fmt(d["Valor Razão"]) if d["Valor Razão"] is not None else "—",
                d["Histórico (Razão)"] or "—",
                d.get("Cód. Conta Partida") or "—",
                d.get("Rubrica PemazaWeb") or "—",
                d.get("Seq. Razão") if d.get("Seq. Razão") is not None else "—",
                d["Status"],
            ), tags=(tag,))

        n_ok = sum(1 for d in resultados if d["Status"] == "OK")
        n_div = sum(1 for d in resultados if d["Status"] == "DIVERGENTE")
        n_parcial = len(resultados) - n_ok - n_div

        self.nb.select(3)
        self.lbl_status.configure(
            text=(f"Comparação 3 vias concluída para a conta {conta} — "
                  f"{n_ok} OK · {n_div} divergente(s) · {n_parcial} parcial(is)/só em uma fonte.")
        )

    _status_3vias = staticmethod(status_3vias)

    def _calcular_visao_por_conta(self, conta_alvo):
        for row in self.tree_contas.get_children():
            self.tree_contas.delete(row)
        self._df_visao_contas = visao_por_conta(self.df)  # para exportação
        for d in self._df_visao_contas:
            saldo = d["Saldo (Débito - Crédito)"]
            tag = "pos" if saldo >= 0 else "neg"
            tags = (tag, "alvo") if d["Conta"] == conta_alvo else (tag,)
            self.tree_contas.insert("", "end", values=(
                d["Conta"],
                self._fmt(d["Total Débito"]),
                self._fmt(d["Total Crédito"]),
                self._fmt(saldo),
                d["Qtd. Lançamentos"],
            ), tags=tags)

    def exportar_txt_folha(self):
        if self.df is None:
            messagebox.showwarning("Atenção", "Importe a base (.xlsx) antes de exportar.")
            return

        colunas_necessarias = [COL_DEBITO, COL_CREDITO, COL_VALOR]
        faltando = [c for c in colunas_necessarias if c not in self.df.columns]
        if faltando:
            messagebox.showerror(
                "Colunas não encontradas",
                f"A base importada não possui as colunas necessárias para exportar o TXT: {faltando}"
            )
            return

        path = filedialog.asksaveasfilename(
            title="Salvar TXT da Folha",
            defaultextension=".txt",
            filetypes=[("Arquivo de texto", "*.txt")],
            initialfile="FOLHA.txt",
        )
        if not path:
            return

        try:
            n = gravar_txt_folha(self.df, path)
            messagebox.showinfo("Exportado", f"Arquivo TXT salvo em:\n{path}\n\n{n} linha(s) gerada(s).")
            self.lbl_status.configure(text=f"TXT exportado com sucesso — {n} linha(s).")
        except Exception as e:
            messagebox.showerror("Erro ao exportar TXT", str(e))

    def exportar_excel(self):
        if not getattr(self, "_df_visao_contas", None):
            messagebox.showwarning("Atenção", "Calcule a análise antes de exportar.")
            return

        path = filedialog.asksaveasfilename(
            title="Salvar visão por conta",
            defaultextension=".xlsx",
            filetypes=[("Arquivo Excel", "*.xlsx")],
            initialfile="visao_por_conta.xlsx",
        )
        if not path:
            return

        try:
            _exportar_excel(path, self._df_visao_contas, self._df_divergencias, self._df_tres_vias)
            messagebox.showinfo("Exportado", f"Arquivo salvo em:\n{path}")
        except Exception as e:
            messagebox.showerror("Erro ao exportar", str(e))

    _fmt = staticmethod(fmt)


def _build_content(win):
    """
    Ponto de entrada usado pelo menu principal:
        import fopag_v2
        fopag_v2._build_content(win)   # win = tk.Toplevel(root)
    """
    return _FopagFrame(win)


if __name__ == "__main__":
    root = tk.Tk()
    _build_content(root)
    root.mainloop()