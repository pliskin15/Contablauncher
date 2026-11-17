"""
lojas.py
Módulo de Lojas — Conciliação Vendas × Contabilidade.

Estrutura:
  • Seleção de loja via Combobox
  • Importação de 2 bases Excel (Vendas e Contabilidade)
  • Tabela de conciliação na tela principal
  • Painel inferior com filtro Mês/Ano e cards-resumo por loja
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import re

from core import theme, versao
# Regras (leitura, conciliação, Excel, ajuste manual): core/goodcard.py — as mesmas da tela nova
from core.goodcard import (  # noqa: F401
    _DATA_FILE, _STATUS_TXT, JANELA_DIAS, TOL_VALOR, _brl, _clean_doc, _find_col, _load_data,
    _ler_razao, _ler_vendas, _norm, _parse_value, _resumo_razao, _resumo_vendas, _save_data,
    aplicar_ajuste, conciliar_bases, exportar_conciliacao_excel, no_periodo, resumo_loja,
)
from core import goodcard as _regras


def _fetch_lojas_supabase() -> list:
    try:
        return _regras._fetch_lojas_supabase()
    except Exception as e:
        messagebox.showerror("Erro Supabase", f"Não foi possível carregar as lojas:\n{e}")
        return []



# ── Diálogo de importação de bases ────────────────────────────────────────── #
class _ImportDialog(tk.Toplevel):
    """
    Janelinha modal para importar as duas bases (Vendas + Contabilidade).
    Retorna os DataFrames via self.df_vendas / self.df_contab após confirmar.
    """

    def __init__(self, parent, loja_nome: str):
        super().__init__(parent)
        self.title(f"Importar Bases — {loja_nome}")
        self.geometry("560x390")
        self.resizable(False, False)
        self.configure(bg=theme.BG_APP)
        theme.apply_theme(self)
        self.grab_set()
        self.transient(parent)

        self.df_vendas  = None
        self.df_contab  = None
        self.meta_contab = {}
        self.df_contab2 = None
        self._path_c2   = tk.StringVar(value="Nenhum arquivo selecionado (opcional)")
        self._path_v    = tk.StringVar(value="Nenhum arquivo selecionado")
        self._path_c    = tk.StringVar(value="Nenhum arquivo selecionado")
        self._confirmed = False

        self._build()
        self._center(parent)

    # ── Layout ── #
    def _build(self):
        # Toolbar interna
        bar = tk.Frame(self, bg=theme.PRIMARY, height=44)
        bar.pack(fill="x")
        bar.pack_propagate(False)
        tk.Label(bar, text="📂  Importar Bases Excel",
                 bg=theme.PRIMARY, fg="white",
                 font=("Segoe UI Semibold", 12)).pack(side="left", padx=16, pady=10)

        body = tk.Frame(self, bg=theme.BG_APP, padx=24, pady=16)
        body.pack(fill="both", expand=True)

        # Vendas
        self._row_import(body, "📈  Base de Vendas", self._path_v,
                         self._browse_vendas, row=0)
        # Contabilidade
        self._row_import(body, "📒  Base de Contabilidade", self._path_c,
                         self._browse_contab, row=1)
        # Razão da conta 2157 (opcional)
        self._row_import(body, "🔎  Razão conta 2157 (opcional — vendas lançadas por engano)",
                         self._path_c2, self._browse_contab2, row=2)

        # Botões
        btn_frame = tk.Frame(self, bg=theme.BG_APP, padx=24)
        btn_frame.pack(fill="x", pady=(0, 16))

        tk.Button(btn_frame, text="✔  Confirmar",
                  bg=theme.PRIMARY, fg="white",
                  activebackground=theme.PRIMARY_HOVER, activeforeground="white",
                  font=("Segoe UI Semibold", 11), relief="flat", bd=0,
                  cursor="hand2", padx=18, pady=7,
                  command=self._confirm).pack(side="right", padx=(8, 0))

        tk.Button(btn_frame, text="Cancelar",
                  bg=theme.SURFACE2, fg=theme.FG_TEXT,
                  activebackground=theme.GRID_LINE, activeforeground="white",
                  font=("Segoe UI", 11), relief="flat", bd=0,
                  cursor="hand2", padx=14, pady=7,
                  command=self.destroy).pack(side="right")

    def _row_import(self, parent, label: str, var: tk.StringVar, cmd, row: int):
        tk.Label(parent, text=label, bg=theme.BG_APP, fg=theme.FG_TEXT,
                 font=("Segoe UI Semibold", 10)).grid(
            row=row*2, column=0, sticky="w", pady=(8, 2))

        frm = tk.Frame(parent, bg=theme.BG_APP)
        frm.grid(row=row*2+1, column=0, sticky="ew", pady=(0, 6))
        parent.columnconfigure(0, weight=1)

        tk.Label(frm, textvariable=var, bg=theme.CARD_BG, fg=theme.FG_MUTED,
                 font=("Segoe UI", 9), anchor="w", padx=8, pady=5,
                 width=48, relief="flat", wraplength=400, justify="left").pack(side="left", fill="x", expand=True)

        tk.Button(frm, text="Procurar",
                  bg=theme.SURFACE2, fg=theme.FG_TEXT,
                  activebackground=theme.GRID_LINE, activeforeground="white",
                  font=("Segoe UI", 10), relief="flat", bd=0,
                  cursor="hand2", padx=10, pady=5,
                  command=cmd).pack(side="left", padx=(6, 0))

    # ── Lógica ── #
    def _browse_vendas(self):
        p = filedialog.askopenfilename(
            title="Selecionar Base de Vendas (Goodcard)",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos", "*.*")])
        if not p:
            return
        try:
            df = _ler_vendas(p)
        except Exception as e:
            messagebox.showerror("Erro ao ler Vendas", str(e), parent=self)
            return
        self.df_vendas = df
        self._path_v.set(f"{os.path.basename(p)}\n{_resumo_vendas(df)}")

    def _browse_contab(self):
        p = filedialog.askopenfilename(
            title="Selecionar Razão (conta Goodcard)",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos", "*.*")])
        if not p:
            return
        try:
            df, meta = _ler_razao(p)
        except Exception as e:
            messagebox.showerror("Erro ao ler Razão", str(e), parent=self)
            return
        self.df_contab, self.meta_contab = df, meta
        self._path_c.set(f"{os.path.basename(p)}\n{_resumo_razao(df, meta)}")

    def _browse_contab2(self):
        p = filedialog.askopenfilename(
            title="Selecionar Razão da conta 2157",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos", "*.*")])
        if not p:
            return
        try:
            df, meta = _ler_razao(p)
        except Exception as e:
            messagebox.showerror("Erro ao ler Razão 2157", str(e), parent=self)
            return
        self.df_contab2 = df
        self._path_c2.set(f"{os.path.basename(p)}\n{_resumo_razao(df, meta)}")

    def _confirm(self):
        if self.df_vendas is None or self.df_contab is None:
            messagebox.showwarning("Atenção",
                "Importe as duas bases antes de confirmar.", parent=self)
            return
        self._confirmed = True
        self.destroy()

    def _center(self, parent):
        self.update_idletasks()
        pw = parent.winfo_rootx() + parent.winfo_width()  // 2
        ph = parent.winfo_rooty() + parent.winfo_height() // 2
        w, h = self.winfo_width(), self.winfo_height()
        self.geometry(f"{w}x{h}+{pw - w//2}+{ph - h//2}")


# ── Frame principal do módulo ──────────────────────────────────────────────── #
class LojasFrame(tk.Frame):
    """
    Frame completo do módulo Lojas.
    Integra-se ao MenuPrincipal exatamente como _CofreFrame.
    """

    def __init__(self, master):
        super().__init__(master, bg=theme.BG_APP)
        self._data        = _load_data()        # {"conciliacoes": {...}}
        self._lojas_db    = []                  # lista de dicts {loja, cnpj, regional}
        self._loja_atual  = None                # nome da loja selecionada
        self._df_vendas   = None
        self._df_contab   = None
        self._concil_rows = []                  # linhas exibidas na tabela

        self._build_ui()
        self._carregar_lojas_db()               # carrega do Supabase após UI pronta

    # ══════════════════════════════════════════════════════════════════════════ #
    #   LAYOUT PRINCIPAL
    # ══════════════════════════════════════════════════════════════════════════ #
    def _build_ui(self):
        # ── Toolbar ── #
        toolbar = tk.Frame(self, bg=theme.PRIMARY, height=52)
        toolbar.pack(fill="x", side="top")
        toolbar.pack_propagate(False)
        tk.Label(toolbar, text="🏪  GOODCARD",
                 bg=theme.PRIMARY, fg="white",
                 font=("Segoe UI Semibold", 14)).pack(side="left", padx=20, pady=10)
        tk.Label(toolbar, text=versao.texto(),
                 bg=theme.PRIMARY, fg="white",
                 font=("Segoe UI", 10)).pack(side="right", padx=20)

        tk.Frame(self, bg=theme.GRID_LINE, height=1).pack(fill="x")

        # ── Área de seleção de loja + importação ── #
        self._build_selector()

        # ── Separador ── #
        tk.Frame(self, bg=theme.GRID_LINE, height=1).pack(fill="x", padx=24)

        # ── Tabela de conciliação ── #
        self._build_concil_table()

        # ── Separador ── #
        tk.Frame(self, bg=theme.GRID_LINE, height=1).pack(fill="x", padx=24, pady=(8, 0))

        # ── Painel de resumo por loja ── #
        self._build_summary_panel()

        # ── Status bar ── #
        status = tk.Frame(self, bg=theme.BG_APP, height=26)
        status.pack(fill="x", side="bottom")
        status.pack_propagate(False)
        self._status_var = tk.StringVar(value="Selecione uma loja para começar.")
        tk.Label(status, textvariable=self._status_var,
                 bg=theme.BG_APP, fg=theme.FG_MUTED,
                 font=("Segoe UI", 9)).pack(side="left", padx=12, pady=4)

    # ── Seletor de loja + botões de ação ── #
    def _build_selector(self):
        bar = tk.Frame(self, bg=theme.BG_APP, padx=24, pady=14)
        bar.pack(fill="x")

        # Filtro: Regional
        tk.Label(bar, text="Regional:",
                 bg=theme.BG_APP, fg=theme.FG_TEXT,
                 font=("Segoe UI Semibold", 11)).pack(side="left")

        self._regional_var = tk.StringVar(value="Todas")
        self._combo_regional = ttk.Combobox(bar, textvariable=self._regional_var,
                                            state="readonly", width=14,
                                            font=("Segoe UI", 11))
        self._combo_regional.pack(side="left", padx=(8, 0))
        self._combo_regional.bind("<<ComboboxSelected>>", self._on_regional_selected)

        # Seletor: Loja
        tk.Label(bar, text="Loja:",
                 bg=theme.BG_APP, fg=theme.FG_TEXT,
                 font=("Segoe UI Semibold", 11)).pack(side="left", padx=(16, 0))

        self._loja_var = tk.StringVar()
        self._combo = ttk.Combobox(bar, textvariable=self._loja_var,
                                   state="readonly", width=30,
                                   font=("Segoe UI", 11))
        self._combo.pack(side="left", padx=(8, 0))
        self._combo.bind("<<ComboboxSelected>>", self._on_loja_selected)

        # Label CNPJ (aparece ao selecionar loja)
        self._cnpj_var = tk.StringVar(value="")
        tk.Label(bar, textvariable=self._cnpj_var,
                 bg=theme.BG_APP, fg=theme.FG_MUTED,
                 font=("Segoe UI", 9)).pack(side="left", padx=(10, 0))

        # Botão recarregar do banco
        tk.Button(bar, text="🔄",
                  bg=theme.SURFACE2, fg=theme.FG_TEXT,
                  activebackground=theme.GRID_LINE, activeforeground="white",
                  font=("Segoe UI", 11), relief="flat", bd=0,
                  cursor="hand2", padx=8, pady=5,
                  command=self._carregar_lojas_db).pack(side="left", padx=(10, 0))

        # Botão: importar bases
        self._btn_import = tk.Button(bar, text="📂  Importar Bases",
                  bg=theme.PRIMARY, fg="white",
                  activebackground=theme.PRIMARY_HOVER, activeforeground="white",
                  font=("Segoe UI Semibold", 10), relief="flat", bd=0,
                  cursor="hand2", padx=12, pady=5,
                  state="disabled",
                  command=self._importar_bases)
        self._btn_import.pack(side="left", padx=(8, 0))

        # Botão: exportar conciliação para Excel
        self._btn_export = tk.Button(bar, text="📤  Exportar Excel",
                  bg=theme.SURFACE2, fg=theme.FG_TEXT,
                  activebackground=theme.GRID_LINE, activeforeground="white",
                  font=("Segoe UI Semibold", 10), relief="flat", bd=0,
                  cursor="hand2", padx=12, pady=5,
                  state="disabled",
                  command=self._exportar_excel)
        self._btn_export.pack(side="left", padx=(8, 0))

    # ── Tabela de conciliação ── #
    def _build_concil_table(self):
        hdr = tk.Frame(self, bg=theme.BG_APP, padx=24)
        hdr.pack(fill="x", pady=(10, 4))
        tk.Label(hdr, text="📊  Conciliação — Vendas × Contabilidade",
                 bg=theme.BG_APP, fg=theme.FG_TEXT,
                 font=("Segoe UI Semibold", 12)).pack(side="left")

        self._loja_label = tk.Label(hdr, text="",
                 bg=theme.BG_APP, fg=theme.PRIMARY,
                 font=("Segoe UI Semibold", 12))
        self._loja_label.pack(side="left", padx=(8, 0))

        # Frame da tabela com scroll
        tbl_wrap = tk.Frame(self, bg=theme.CARD_BG, padx=2, pady=2)
        tbl_wrap.pack(fill="both", expand=True, padx=24, pady=(0, 8))

        cols = ("data", "doc", "valor_venda", "conta_contab", "status", "obs")
        headers = ("Data", "NF / Doc", "Valor Venda (R$)", "Conta Partida", "Status", "Observação")
        col_w   = (90, 100, 120, 100, 130, 420)

        self._tree = ttk.Treeview(tbl_wrap, columns=cols, show="headings",
                                  style="Treeview", selectmode="browse")
        for col, hdr_txt, w in zip(cols, headers, col_w):
            self._tree.heading(col, text=hdr_txt)
            self._tree.column(col, width=w, minwidth=80, anchor="center")

        vsb = ttk.Scrollbar(tbl_wrap, orient="vertical", command=self._tree.yview)
        self._tree.configure(yscrollcommand=vsb.set)
        self._tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        self._tree.bind("<Double-1>", self._on_row_double_click)
        self._tree_placeholder()

    def _tree_placeholder(self):
        self._tree.delete(*self._tree.get_children())
        self._tree.insert("", "end", values=(
            "—", "—", "—", "—", "Selecione uma loja e importe as bases", ""))

    # ── Painel de resumo ── #
    def _build_summary_panel(self):
        # Cabeçalho + filtro
        hdr = tk.Frame(self, bg=theme.BG_APP, padx=24)
        hdr.pack(fill="x", pady=(10, 6))

        tk.Label(hdr, text="📋  Resumo das Lojas",
                 bg=theme.BG_APP, fg=theme.FG_TEXT,
                 font=("Segoe UI Semibold", 12)).pack(side="left")

        # Filtro Mês
        tk.Label(hdr, text="Mês:",
                 bg=theme.BG_APP, fg=theme.FG_MUTED,
                 font=("Segoe UI", 10)).pack(side="left", padx=(24, 4))
        meses = ["Todos", "01 - Jan", "02 - Fev", "03 - Mar", "04 - Abr",
                 "05 - Mai", "06 - Jun", "07 - Jul", "08 - Ago",
                 "09 - Set", "10 - Out", "11 - Nov", "12 - Dez"]
        self._filter_mes = tk.StringVar(value="Todos")
        ttk.Combobox(hdr, textvariable=self._filter_mes, values=meses,
                     state="readonly", width=10,
                     font=("Segoe UI", 10)).pack(side="left")

        # Filtro Ano
        tk.Label(hdr, text="Ano:",
                 bg=theme.BG_APP, fg=theme.FG_MUTED,
                 font=("Segoe UI", 10)).pack(side="left", padx=(12, 4))
        anos = ["Todos"] + [str(a) for a in range(2020, 2031)]
        self._filter_ano = tk.StringVar(value="Todos")
        ttk.Combobox(hdr, textvariable=self._filter_ano, values=anos,
                     state="readonly", width=8,
                     font=("Segoe UI", 10)).pack(side="left")

        tk.Button(hdr, text="🔍  Filtrar",
                  bg=theme.SURFACE2, fg=theme.FG_TEXT,
                  activebackground=theme.GRID_LINE, activeforeground="white",
                  font=("Segoe UI", 10), relief="flat", bd=0,
                  cursor="hand2", padx=10, pady=4,
                  command=self._refresh_cards).pack(side="left", padx=(10, 0))

        # Área de cards (com scroll horizontal via Canvas)
        canvas_wrap = tk.Frame(self, bg=theme.BG_APP)
        canvas_wrap.pack(fill="x", padx=24, pady=(0, 12))

        self._cards_canvas = tk.Canvas(canvas_wrap, bg=theme.BG_APP,
                                       highlightthickness=0, height=148)
        hsb = ttk.Scrollbar(canvas_wrap, orient="horizontal",
                             command=self._cards_canvas.xview)
        self._cards_canvas.configure(xscrollcommand=hsb.set)
        self._cards_canvas.pack(fill="x", expand=True)
        hsb.pack(fill="x")

        self._cards_inner = tk.Frame(self._cards_canvas, bg=theme.BG_APP)
        self._cards_win = self._cards_canvas.create_window(
            (0, 0), window=self._cards_inner, anchor="nw")
        self._cards_inner.bind("<Configure>", self._on_cards_resize)

        self._refresh_cards()

    def _on_cards_resize(self, _event=None):
        self._cards_canvas.configure(
            scrollregion=self._cards_canvas.bbox("all"))

    # ══════════════════════════════════════════════════════════════════════════ #
    #   LÓGICA
    # ══════════════════════════════════════════════════════════════════════════ #

    # ── Carregamento do Supabase ── #
    def _carregar_lojas_db(self):
        """Busca lojas no Supabase e atualiza combos."""
        self._status_var.set("Carregando lojas do banco de dados...")
        self.update_idletasks()
        self._lojas_db = _fetch_lojas_supabase()

        # Monta lista de regionais únicas (ordenadas)
        regionais = sorted({r["regional"] for r in self._lojas_db if r.get("regional")})
        self._combo_regional["values"] = ["Todas"] + regionais
        self._regional_var.set("Todas")

        self._refresh_combo()
        n = len(self._lojas_db)
        self._status_var.set(f"{n} loja(s) carregada(s) do banco. Selecione uma loja para começar.")
        self._refresh_cards()

    # ── Combo de lojas ── #
    def _refresh_combo(self):
        """Filtra lojas pela regional selecionada e atualiza o combobox de lojas."""
        regional = self._regional_var.get() if hasattr(self, "_regional_var") else "Todas"
        if regional == "Todas":
            lojas_filtradas = self._lojas_db
        else:
            lojas_filtradas = [l for l in self._lojas_db if l.get("regional") == regional]

        nomes = [l["loja"] for l in lojas_filtradas]
        self._combo["values"] = nomes if nomes else [""]
        # Limpa seleção se a loja atual sumiu do filtro
        if self._loja_var.get() not in nomes:
            self._loja_var.set("")
            self._cnpj_var.set("")

    def _on_regional_selected(self, _event=None):
        """Ao trocar regional, refiltra o combo de lojas."""
        self._loja_var.set("")
        self._cnpj_var.set("")
        self._loja_atual = None
        self._loja_label.config(text="")
        self._btn_import.config(state="disabled")
        self._concil_rows = []
        self._atualizar_btn_export()
        self._tree_placeholder()
        self._refresh_combo()

    def _on_loja_selected(self, _event=None):
        nome = self._loja_var.get()
        if not nome:
            return
        self._loja_atual = nome
        self._loja_label.config(text=f"›  {nome}")
        self._btn_import.config(state="normal")

        # Exibe CNPJ da loja selecionada
        loja_info = next((l for l in self._lojas_db if l["loja"] == nome), {})
        cnpj = loja_info.get("cnpj", "")
        self._cnpj_var.set(f"CNPJ: {cnpj}" if cnpj else "")

        # Carrega conciliação existente se houver
        rows = self._data.get("conciliacoes", {}).get(nome, [])
        self._concil_rows = rows
        self._refresh_table(rows)
        self._status_var.set(
            f"Loja: {nome}  |  "
            f"{len(rows)} registro(s) de conciliação carregado(s).")
        self._atualizar_btn_export()

    # ── Exportação ── #
    def _atualizar_btn_export(self):
        ok = bool(self._loja_atual and self._concil_rows)
        self._btn_export.config(state="normal" if ok else "disabled")

    def _exportar_excel(self):
        if not self._loja_atual or not self._concil_rows:
            return
        from datetime import datetime
        nome_seguro = re.sub(r'[\\/:*?"<>|]+', "_", self._loja_atual).strip()
        path = filedialog.asksaveasfilename(
            parent=self,
            title="Exportar conciliação para Excel",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=f"Conciliacao_Goodcard_{nome_seguro}_{datetime.now():%Y%m%d}.xlsx")
        if not path:
            return
        try:
            exportar_conciliacao_excel(path, self._loja_atual, self._concil_rows)
        except PermissionError:
            messagebox.showerror(
                "Exportar Excel",
                "Não foi possível gravar o arquivo.\nSe ele estiver aberto no Excel, feche-o e tente novamente.",
                parent=self)
            return
        except Exception as e:
            messagebox.showerror("Exportar Excel", f"Erro ao exportar:\n{e}", parent=self)
            return
        self._status_var.set(f"Exportado: {path}")
        if messagebox.askyesno("Exportar Excel", "Exportação concluída.\nDeseja abrir o arquivo?",
                               parent=self):
            try:
                os.startfile(path)                    # Windows
            except AttributeError:
                pass
            except Exception as e:
                messagebox.showwarning("Exportar Excel", f"Não foi possível abrir:\n{e}", parent=self)

    # ── Importação ── #
    def _importar_bases(self):
        if not self._loja_atual:
            return
        dlg = _ImportDialog(self, self._loja_atual)
        self.wait_window(dlg)
        if not dlg._confirmed:
            return

        self._df_vendas = dlg.df_vendas
        self._df_contab = dlg.df_contab
        rows = self._conciliar(self._df_vendas, self._df_contab, dlg.meta_contab,
                               dlg.df_contab2)
        if not rows:
            self._status_var.set("Conciliação não gerada — verifique as bases importadas.")
            return
        self._concil_rows = rows

        # Persiste
        if "conciliacoes" not in self._data:
            self._data["conciliacoes"] = {}
        self._data["conciliacoes"][self._loja_atual] = rows
        _save_data(self._data)

        self._refresh_table(rows)
        self._refresh_cards()
        self._atualizar_btn_export()
        n = lambda tag: sum(1 for r in rows if r.get("status_tag") == tag)
        self._status_var.set(
            f"Loja: {self._loja_atual}  |  "
            f"{len(rows)} venda(s)  —  "
            f"✔ {n('verde')} OK  |  "
            f"⚠ {n('amarelo')} Atenção  |  "
            f"✖ {n('vermelho')} Não encontrado  |  "
            f"— {n('cinza')} Fora do período"
            + (f"  |  ↪ {n('roxo')} na 2157" if n('roxo') else "")
            + (f"  |  {self._aviso}" if getattr(self, "_aviso", "") else ""))

    # ── Conciliação ── #
    def _conciliar(self, df_v, df_c, meta_c=None, df_c2=None) -> list:
        """Chama a conciliação (módulo-level `conciliar_bases`) e trata erros na UI."""
        self._aviso = ""
        try:
            rows, aviso = conciliar_bases(df_v, df_c, meta_c or {}, df_c2)
        except ValueError as e:
            messagebox.showerror("Erro na conciliação", str(e), parent=self)
            return []
        self._aviso = aviso
        return rows

    # ── Tabela ── #
    def _refresh_table(self, rows: list):
        self._tree.delete(*self._tree.get_children())
        if not rows:
            self._tree_placeholder()
            return
        for r in rows:
            tag = r.get("status_tag", "vermelho")
            self._tree.insert("", "end", values=(
                r.get("data", "—"),
                r.get("doc",  "—"),
                f"R$ {_brl(r['valor_venda'])}",
                r.get("conta_contab", "—"),
                r.get("status", "—"),
                r.get("obs", ""),
            ), tags=(tag,))

        self._tree.tag_configure("verde",    foreground=theme.ACCENT_GREEN)
        self._tree.tag_configure("amarelo",  foreground=theme.ACCENT_ORANGE)
        self._tree.tag_configure("vermelho", foreground=theme.ACCENT_RED)
        self._tree.tag_configure("cinza",    foreground=theme.FG_MUTED)
        self._tree.tag_configure("roxo",     foreground="#b58cf0")

    # ── Duplo clique → detalhes ── #
    # ── Duplo clique → detalhes ou ajuste manual ── #
    def _on_row_double_click(self, event):
        item = self._tree.focus()
        if not item:
            return
        idx = self._tree.index(item)
        if idx >= len(self._concil_rows):
            return
        r = self._concil_rows[idx]
        if r.get("status_tag") == "vermelho":
            self._abrir_ajuste_manual(idx, r)
        else:
            self._abrir_detalhes(r)

    def _abrir_detalhes(self, r):
        linhas = r.get("linhas_contab") or ([r["linha_contab"]] if r.get("linha_contab") else [])

        win = tk.Toplevel(self)
        win.title("Detalhes da Linha")
        win.geometry("600x640")
        win.resizable(True, True)
        win.configure(bg=theme.BG_APP)
        theme.apply_theme(win)
        win.grab_set()
        win.transient(self)

        bar = tk.Frame(win, bg=theme.PRIMARY, height=40)
        bar.pack(fill="x")
        bar.pack_propagate(False)
        tk.Label(bar, text="🔍  Detalhes da Conciliação",
                 bg=theme.PRIMARY, fg="white",
                 font=("Segoe UI Semibold", 12)).pack(side="left", padx=16, pady=8)

        tk.Button(win, text="Fechar",
                  bg=theme.PRIMARY, fg="white",
                  activebackground=theme.PRIMARY_HOVER,
                  font=("Segoe UI Semibold", 10), relief="flat", bd=0,
                  cursor="hand2", padx=16, pady=6,
                  command=win.destroy).pack(side="bottom", pady=12)

        canvas = tk.Canvas(win, bg=theme.BG_APP, highlightthickness=0)
        vsb = ttk.Scrollbar(win, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        canvas.pack(fill="both", expand=True)
        body = tk.Frame(canvas, bg=theme.BG_APP, padx=24, pady=12)
        canvas.create_window((0, 0), window=body, anchor="nw")
        body.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))

        def _linha(row, lbl, val, wrap=380):
            tk.Label(body, text=lbl, bg=theme.BG_APP, fg=theme.FG_MUTED,
                     font=("Segoe UI", 10), width=16, anchor="nw").grid(
                row=row, column=0, sticky="nw", pady=2)
            tk.Label(body, text=str(val), bg=theme.BG_APP, fg=theme.FG_TEXT,
                     font=("Segoe UI Semibold", 10), anchor="w", justify="left",
                     wraplength=wrap).grid(row=row, column=1, sticky="w", pady=2)

        tk.Label(body, text="📈  Venda", bg=theme.BG_APP, fg=theme.PRIMARY,
                 font=("Segoe UI Semibold", 11)).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 6))

        venda_info = [
            ("Data:",         f"{r.get('data', '—')} {r.get('hora', '')}".strip()),
            ("NF / Doc:",     r.get("doc", "—")),
            ("Cliente:",      r.get("cliente") or "—"),
            ("Placa / OS:",   f"{r.get('placa') or '—'}  /  {r.get('ordem') or '—'}"),
            ("Cód. de Venda:", r.get("cod_venda") or "—"),
            ("Valor Venda:",  f"R$ {_brl(r['valor_venda'])}"),
            ("Status:",       r.get("status", "—")),
            ("Observação:",   r.get("obs") or "—"),
        ]
        row = 1
        for lbl, val in venda_info:
            _linha(row, lbl, val)
            row += 1

        tk.Frame(body, bg=theme.GRID_LINE, height=1).grid(
            row=row, column=0, columnspan=2, sticky="ew", pady=10)
        row += 1
        tk.Label(body, text="📒  Contabilidade", bg=theme.BG_APP, fg=theme.PRIMARY,
                 font=("Segoe UI Semibold", 11)).grid(
            row=row, column=0, columnspan=2, sticky="w", pady=(0, 6))
        row += 1

        if linhas:
            for k, lc in enumerate(linhas, start=1):
                if len(linhas) > 1:
                    tk.Label(body, text=f"Lançamento {k}", bg=theme.BG_APP, fg=theme.ACCENT_ORANGE,
                             font=("Segoe UI Semibold", 10)).grid(
                        row=row, column=0, columnspan=2, sticky="w", pady=(6, 2))
                    row += 1
                for col, val in lc.items():
                    if str(val).strip() == "":
                        continue
                    _linha(row, f"{col}:", val)
                    row += 1
        else:
            tk.Label(body, text="Nenhum lançamento contábil encontrado.",
                     bg=theme.BG_APP, fg=theme.ACCENT_RED,
                     font=("Segoe UI", 10)).grid(
                row=row, column=0, columnspan=2, sticky="w")

    def _abrir_ajuste_manual(self, idx: int, r: dict):
        win = tk.Toplevel(self)
        win.title("Ajuste Manual")
        win.geometry("480x320")
        win.resizable(False, False)
        win.configure(bg=theme.BG_APP)
        theme.apply_theme(win)
        win.grab_set()
        win.transient(self)

        bar = tk.Frame(win, bg="#7a2020", height=40)
        bar.pack(fill="x")
        bar.pack_propagate(False)
        tk.Label(bar, text="✏️  Ajuste Manual — Lançamento Não Encontrado",
                 bg="#7a2020", fg="white",
                 font=("Segoe UI Semibold", 11)).pack(side="left", padx=16, pady=8)

        body = tk.Frame(win, bg=theme.BG_APP, padx=24, pady=16)
        body.pack(fill="both", expand=True)

        # Info da venda (somente leitura)
        tk.Label(body, text="Venda:", bg=theme.BG_APP, fg=theme.FG_MUTED,
                 font=("Segoe UI", 10), width=16, anchor="w").grid(
            row=0, column=0, sticky="w", pady=2)
        tk.Label(body, text=f"{r.get('data','—')}  |  R$ {_brl(r['valor_venda'])}",
                 bg=theme.BG_APP, fg=theme.FG_TEXT,
                 font=("Segoe UI Semibold", 10)).grid(row=0, column=1, sticky="w", pady=2)

        tk.Frame(body, bg=theme.GRID_LINE, height=1).grid(
            row=1, column=0, columnspan=2, sticky="ew", pady=10)

        # Campos editáveis
        campos = [
            ("Data Contábil:",  r.get("ajuste_data",  "")),
            ("Conta Partida:",  r.get("ajuste_conta", "")),
            ("Valor:",          r.get("ajuste_valor", "")),
        ]
        entries = {}
        for i, (lbl, val) in enumerate(campos, start=2):
            tk.Label(body, text=lbl, bg=theme.BG_APP, fg=theme.FG_MUTED,
                     font=("Segoe UI", 10), width=16, anchor="w").grid(
                row=i, column=0, sticky="w", pady=4)
            var = tk.StringVar(value=val)
            e = tk.Entry(body, textvariable=var,
                         bg=theme.CARD_BG, fg=theme.FG_TEXT,
                         insertbackground=theme.FG_TEXT,
                         font=("Segoe UI", 10), relief="flat", bd=6, width=26)
            e.grid(row=i, column=1, sticky="w", pady=4)
            entries[lbl] = var

        def _salvar():
            data_aj  = entries["Data Contábil:"].get().strip()
            conta_aj = entries["Conta Partida:"].get().strip()
            valor_aj = entries["Valor:"].get().strip()

            if not conta_aj:
                messagebox.showwarning("Atenção", "Informe a Conta Partida.", parent=win)
                return

            # Lançamento informado manualmente → considerado conciliado
            novo_status     = "✔ OK (Manual)"
            novo_status_tag = "verde"

            valor_num = _parse_value(valor_aj) if valor_aj else r["valor_venda"]

            # Atualiza o row
            self._concil_rows[idx]["ajuste_data"]  = data_aj
            self._concil_rows[idx]["ajuste_conta"] = conta_aj
            self._concil_rows[idx]["ajuste_valor"] = valor_aj
            self._concil_rows[idx]["status"]       = novo_status
            self._concil_rows[idx]["status_tag"]   = novo_status_tag
            self._concil_rows[idx]["conta_contab"] = conta_aj
            self._concil_rows[idx]["obs"]          = "Ajuste manual"
            if data_aj:
                self._concil_rows[idx]["data"] = data_aj
            self._concil_rows[idx]["valor_venda"]  = valor_num

            # Persiste
            self._data["conciliacoes"][self._loja_atual] = self._concil_rows
            _save_data(self._data)

            self._refresh_table(self._concil_rows)
            self._refresh_cards()
            win.destroy()

        btn_f = tk.Frame(win, bg=theme.BG_APP, padx=24)
        btn_f.pack(fill="x", pady=(0, 16))
        tk.Button(btn_f, text="💾  Salvar Ajuste",
                  bg=theme.PRIMARY, fg="white",
                  activebackground=theme.PRIMARY_HOVER, activeforeground="white",
                  font=("Segoe UI Semibold", 10), relief="flat", bd=0,
                  cursor="hand2", padx=16, pady=7,
                  command=_salvar).pack(side="right", padx=(8, 0))
        tk.Button(btn_f, text="Cancelar",
                  bg=theme.SURFACE2, fg=theme.FG_TEXT,
                  activebackground=theme.GRID_LINE, activeforeground="white",
                  font=("Segoe UI", 10), relief="flat", bd=0,
                  cursor="hand2", padx=12, pady=7,
                  command=win.destroy).pack(side="right")



    # ── Cards de resumo ── #
    def _refresh_cards(self):
        for w in self._cards_inner.winfo_children():
            w.destroy()

        mes_filtro = self._filter_mes.get()
        ano_filtro = self._filter_ano.get()
        concils    = self._data.get("conciliacoes", {})
        lojas      = [l["loja"] for l in self._lojas_db]

        if not lojas:
            tk.Label(self._cards_inner, text="Nenhuma loja cadastrada.",
                     bg=theme.BG_APP, fg=theme.FG_MUTED,
                     font=("Segoe UI", 10)).pack(padx=16, pady=20)
            self._on_cards_resize()
            return

        for i, loja in enumerate(lojas):
            rows = concils.get(loja, [])

            # Aplica filtro
            def _match(r):
                data = r.get("data", "")
                try:
                    import pandas as pd
                    dt = pd.to_datetime(data, dayfirst=True, errors="coerce")
                    if pd.isna(dt):
                        return True
                    if mes_filtro != "Todos":
                        m_num = mes_filtro.split(" - ")[0]
                        if str(dt.month).zfill(2) != m_num:
                            return False
                    if ano_filtro != "Todos":
                        if str(dt.year) != ano_filtro:
                            return False
                except Exception:
                    pass
                return True

            filtered = [r for r in rows if _match(r)]

            conc      = [r for r in filtered if r.get("status_tag") != "cinza"]
            n_fora    = len(filtered) - len(conc)
            total_v   = sum(r.get("valor_venda", 0)  for r in conc)
            n_div     = sum(1 for r in conc if r.get("status_tag") != "verde")
            status_cor = theme.ACCENT_GREEN if n_div == 0 and conc else \
                         (theme.ACCENT_ORANGE if conc else theme.FG_MUTED)

            card = tk.Frame(self._cards_inner, bg=theme.CARD_BG,
                            relief="flat", bd=0, cursor="hand2")
            card.pack(side="left", padx=8, pady=6, ipadx=0, ipady=0)

            # Borda superior colorida
            tk.Frame(card, bg=status_cor, height=3).pack(fill="x")

            body = tk.Frame(card, bg=theme.CARD_BG, padx=14, pady=10)
            body.pack()

            tk.Label(body, text=f"🏪  {loja}",
                     bg=theme.CARD_BG, fg=theme.FG_TEXT,
                     font=("Segoe UI Semibold", 11),
                     wraplength=160, justify="left").pack(anchor="w")

            tk.Frame(body, bg=theme.GRID_LINE, height=1).pack(
                fill="x", pady=(6, 6))

            def _info_row(parent, label, value, color=theme.FG_TEXT):
                f = tk.Frame(parent, bg=theme.CARD_BG)
                f.pack(fill="x", pady=1)
                tk.Label(f, text=label, bg=theme.CARD_BG, fg=theme.FG_MUTED,
                         font=("Segoe UI", 9), width=13, anchor="w").pack(side="left")
                tk.Label(f, text=value, bg=theme.CARD_BG, fg=color,
                         font=("Segoe UI Semibold", 9), anchor="e").pack(side="right")

            if conc:
                _info_row(body, "Vendas:", f"R$ {_brl(total_v)}", theme.FG_TEXT)
                st_txt  = "✔  OK" if n_div == 0 else f"⚠  {n_div} diverg."
                _info_row(body, "Status:", st_txt, status_cor)
                if n_fora:
                    _info_row(body, "Fora período:", str(n_fora), theme.FG_MUTED)
            else:
                tk.Label(body,
                         text=(f"{n_fora} venda(s) fora do período" if n_fora
                               else "Sem dados no período"),
                         bg=theme.CARD_BG, fg=theme.FG_MUTED,
                         font=("Segoe UI", 9)).pack(anchor="w", pady=4)

        self._on_cards_resize()


# ── Diálogo de texto simples ────────────────────────────────────────────────── #
class _InputDialog(tk.Toplevel):
    """Mini-diálogo para capturar um texto simples."""

    def __init__(self, parent, title: str, prompt: str):
        super().__init__(parent)
        self.title(title)
        self.geometry("340x140")
        self.resizable(False, False)
        self.configure(bg=theme.BG_APP)
        theme.apply_theme(self)
        self.grab_set()
        self.transient(parent)
        self.result = ""

        tk.Label(self, text=prompt,
                 bg=theme.BG_APP, fg=theme.FG_TEXT,
                 font=("Segoe UI", 11)).pack(padx=24, pady=(18, 6), anchor="w")

        self._var = tk.StringVar()
        entry = tk.Entry(self, textvariable=self._var,
                         bg=theme.CARD_BG, fg=theme.FG_TEXT,
                         insertbackground=theme.FG_TEXT,
                         font=("Segoe UI", 11), relief="flat", bd=6)
        entry.pack(fill="x", padx=24)
        entry.focus_set()
        entry.bind("<Return>", lambda _: self._ok())

        bf = tk.Frame(self, bg=theme.BG_APP)
        bf.pack(fill="x", padx=24, pady=12)
        tk.Button(bf, text="OK",
                  bg=theme.PRIMARY, fg="white",
                  activebackground=theme.PRIMARY_HOVER, activeforeground="white",
                  font=("Segoe UI Semibold", 10), relief="flat", bd=0,
                  cursor="hand2", padx=16, pady=5,
                  command=self._ok).pack(side="right")
        tk.Button(bf, text="Cancelar",
                  bg=theme.SURFACE2, fg=theme.FG_TEXT,
                  activebackground=theme.GRID_LINE, activeforeground="white",
                  font=("Segoe UI", 10), relief="flat", bd=0,
                  cursor="hand2", padx=10, pady=5,
                  command=self.destroy).pack(side="right", padx=(0, 6))

    def _ok(self):
        self.result = self._var.get()
        self.destroy()


# ── Factory para o MenuPrincipal ──────────────────────────────────────────── #
def _open_lojas(root: tk.Tk, on_close):
    """
    Factory compatível com o padrão do MenuPrincipal.
    Cria a Toplevel, injeta o LojasFrame e retorna a janela.
    """
    win = tk.Toplevel(root)
    win.title("")
    win.geometry("1100x680")
    win.minsize(900, 560)
    win.resizable(True, True)
    win.configure(bg=theme.BG_APP)
    theme.apply_theme(win)

    frame = LojasFrame(win)
    frame.pack(fill="both", expand=True)

    win.update_idletasks()
    w, h = win.winfo_width(), win.winfo_height()
    x = (win.winfo_screenwidth()  - w) // 2
    y = (win.winfo_screenheight() - h) // 2
    win.geometry(f"{w}x{h}+{x}+{y}")

    win.protocol("WM_DELETE_WINDOW", lambda: on_close(win))
    return win


# ── Entrada no registro de módulos (cole em MODULES do menu_principal.py) ─── #
LOJAS_MODULE = {
    "emoji":    "🏪",
    "title":    "Módulo de Lojas",
    "subtitle": "Conciliação Vendas × Contabilidade por loja",
    "factory":  _open_lojas,
}


# ── Execução standalone (teste direto) ── #
if __name__ == "__main__":
    root = tk.Tk()
    root.title("Lojas — Standalone")
    root.geometry("1100x680")
    root.minsize(900, 560)
    theme.apply_theme(root)

    LojasFrame(root).pack(fill="both", expand=True)
    root.mainloop()