import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
import os

from core import theme as _t   # identidade visual do Prisma (core/theme.py)
# regras (CST → modelo, tabela de CNPJ, Excel): transmit_regras.py — as mesmas da tela nova
import transmit_regras as _regras
from transmit_regras import (  # noqa: F401
    CNPJ_PADRAO, CST_GROUPS, MODELO_COLS, _achar_tabela_cnpj, get_val, pd, processar, salvar_xlsx,
)


# ── interface ─────────────────────────────────────────────────────────────────
# ── interface ─────────────────────────────────────────────────────────────────
class TransmitFrame(tk.Frame):
    """Frame embutível — usado dentro de um Toplevel do menu principal.
    Mantém sua própria paleta fixa de cores (mesmo padrão dos módulos
    Cofre/Brinks/Prossegur), sem depender do tema dinâmico T()."""

    def __init__(self, master):
        super().__init__(master, bg=_t.BG_APP)
        self._df_out = None
        self._build()

    def _secao(self, titulo: str) -> tk.LabelFrame:
        """Quadro de seção no estilo do Prisma: borda fina e título ciano."""
        return tk.LabelFrame(self, text=f" {titulo} ", font=("Segoe UI", 9, "bold"),
                             bg=_t.BG_APP, fg=_t.ACCENT_CYAN, bd=0, relief="flat",
                             highlightthickness=1, highlightbackground=_t.GRID_LINE,
                             highlightcolor=_t.GRID_LINE)

    def _botao(self, parent, texto: str, comando, bg: str, fg: str = "white", **kw) -> tk.Button:
        return tk.Button(parent, text=texto, font=("Segoe UI", 9, "bold"), bg=bg, fg=fg,
                         activebackground=_t.PRIMARY_HOVER, activeforeground="white",
                         relief="flat", bd=0, cursor="hand2", padx=14, pady=5,
                         command=comando, **kw)

    def _build(self):
        PAD = {"padx": 20, "pady": 10}

        # ── título ──
        frm_title = tk.Frame(self, bg=_t.CARD_BG)
        frm_title.pack(fill="x")
        tk.Label(frm_title, text="Conversor NF-e", font=("Segoe UI", 14, "bold"),
                 bg=_t.CARD_BG, fg=_t.FG_TEXT).pack(side="left", padx=20, pady=14)
        tk.Label(frm_title, text="Banco Geral → Modelo ICMS Unificado",
                 font=("Segoe UI", 9), bg=_t.CARD_BG, fg=_t.FG_MUTED).pack(side="left", pady=14)
        tk.Frame(self, bg=_t.GRID_LINE, height=1).pack(fill="x")

        # ── entrada ──
        frm_in = self._secao("1. Arquivo de entrada")
        frm_in.pack(fill="x", **PAD)

        self.var_entrada = tk.StringVar(value="Nenhum arquivo selecionado")
        tk.Label(frm_in, textvariable=self.var_entrada, font=("Segoe UI", 9),
                 bg=_t.BG_APP, fg=_t.FG_TEXT, anchor="w").pack(side="left", fill="x", expand=True, padx=10, pady=8)
        self._botao(frm_in, "Selecionar .xlsx", self._selecionar_entrada,
                    _t.PRIMARY).pack(side="right", padx=10, pady=8)

        # ── tabela cnpj ──
        frm_cnpj = self._secao("2. Tabela de CNPJ (opcional)")
        frm_cnpj.pack(fill="x", **PAD)

        self.var_cnpj = tk.StringVar(value="Nenhum arquivo selecionado  —  UF Destinatário ficará vazio")
        tk.Label(frm_cnpj, textvariable=self.var_cnpj, font=("Segoe UI", 9),
                 bg=_t.BG_APP, fg=_t.FG_TEXT, anchor="w").pack(side="left", fill="x", expand=True, padx=10, pady=8)
        self._botao(frm_cnpj, "Selecionar .xlsx", self._selecionar_cnpj,
                    _t.SURFACE2, fg=_t.FG_TEXT).pack(side="right", padx=10, pady=8)

        # ── saída ──
        frm_out = self._secao("3. Arquivo de saída")
        frm_out.pack(fill="x", **PAD)

        self.var_saida = tk.StringVar(value="Nenhum arquivo selecionado")
        tk.Label(frm_out, textvariable=self.var_saida, font=("Segoe UI", 9),
                 bg=_t.BG_APP, fg=_t.FG_TEXT, anchor="w").pack(side="left", fill="x", expand=True, padx=10, pady=8)
        self._botao(frm_out, "Escolher destino", self._selecionar_saida,
                    _t.SURFACE2, fg=_t.FG_TEXT).pack(side="right", padx=10, pady=8)

        # ── stats ──
        frm_stats = tk.Frame(self, bg=_t.BG_APP)
        frm_stats.pack(fill="x", padx=20, pady=(0, 8))
        self._stat_boxes = {}
        for label, key in [("Linhas", "linhas"), ("Colunas originais", "colunas"), ("CSTs detectados", "csts")]:
            f = tk.Frame(frm_stats, bg=_t.CARD_BG, bd=0, highlightthickness=1,
                         highlightbackground=_t.GRID_LINE)
            f.pack(side="left", expand=True, fill="x", padx=(0, 8))
            tk.Label(f, text=label, font=("Segoe UI", 8), bg=_t.CARD_BG, fg=_t.FG_MUTED).pack(pady=(8, 0))
            lbl = tk.Label(f, text="—", font=("Segoe UI", 16, "bold"), bg=_t.CARD_BG, fg=_t.ACCENT_CYAN)
            lbl.pack(pady=(0, 8))
            self._stat_boxes[key] = lbl

        # ── log ──
        frm_log = self._secao("Log")
        frm_log.pack(fill="both", expand=True, **PAD)

        self.txt_log = tk.Text(frm_log, height=8, font=("Consolas", 8),
                               bg=_t.CARD_BG, fg=_t.FG_TEXT, relief="flat", bd=0,
                               insertbackground=_t.FG_TEXT, state="disabled", wrap="word")
        sb = ttk.Scrollbar(frm_log, command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.txt_log.pack(fill="both", expand=True, padx=4, pady=4)

        # ── barra de progresso ──
        self.progress = ttk.Progressbar(self, mode="indeterminate", length=400)
        self.progress.pack(padx=20, pady=(0, 6), fill="x")

        # ── botão converter ──
        self.btn_converter = tk.Button(
            self, text="▶  Converter", font=("Segoe UI", 11, "bold"),
            bg=_t.PRIMARY, fg="white", activebackground=_t.PRIMARY_HOVER,
            activeforeground="white", relief="flat", bd=0, cursor="hand2",
            padx=24, pady=10, command=self._iniciar_conversao,
            state="disabled"
        )
        self.btn_converter.pack(pady=(0, 16))

        self._path_entrada = None
        self._path_saida = None
        self._path_cnpj = _achar_tabela_cnpj()
        if self._path_cnpj:
            self.var_cnpj.set(f"{os.path.basename(self._path_cnpj)}  (padrão do sistema)")

    def _log(self, msg):
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", f"  {msg}\n")
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")

    def _set_stat(self, key, val):
        self._stat_boxes[key].config(text=str(val))

    def _selecionar_entrada(self):
        p = filedialog.askopenfilename(
            title="Selecionar banco geral",
            filetypes=[("Excel", "*.xlsx *.xlsm"), ("Todos", "*.*")]
        )
        if not p:
            return
        self._path_entrada = p
        self.var_entrada.set(os.path.basename(p))
        # sugerir saída automática
        base = os.path.splitext(p)[0]
        self._path_saida = base + "_modelo.xlsx"
        self.var_saida.set(os.path.basename(self._path_saida))
        self._verificar_pronto()

    def _selecionar_cnpj(self):
        p = filedialog.askopenfilename(
            title="Selecionar tabela de CNPJ",
            filetypes=[("Excel", "*.xlsx *.xlsm"), ("Todos", "*.*")]
        )
        if not p:
            return
        self._path_cnpj = p
        self.var_cnpj.set(os.path.basename(p))
        self._verificar_pronto()

    def _selecionar_saida(self):
        p = filedialog.asksaveasfilename(
            title="Salvar modelo",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")]
        )
        if not p:
            return
        self._path_saida = p
        self.var_saida.set(os.path.basename(p))
        self._verificar_pronto()

    def _verificar_pronto(self):
        if self._path_entrada and self._path_saida:
            self.btn_converter.configure(state="normal")

    def _iniciar_conversao(self):
        self.btn_converter.configure(state="disabled")
        self.txt_log.configure(state="normal")
        self.txt_log.delete("1.0", "end")
        self.txt_log.configure(state="disabled")
        self.progress.start(10)
        t = threading.Thread(target=self._converter, daemon=True)
        t.start()

    def _converter(self):
        try:
            r = _regras.converter(self._path_entrada, self._path_saida, self._path_cnpj, self._log)
            self.after(0, self._set_stat, "linhas", f"{r['linhas']:,}")
            self.after(0, self._set_stat, "colunas", str(r["colunas"]))
            self.after(0, self._set_stat, "csts", str(len(r["csts"])))
            self.after(0, self._concluido)
        except Exception as e:
            msg = str(e)
            self.after(0, self._erro, msg)

    def _concluido(self):
        self.progress.stop()
        self.progress["value"] = 100
        self._log("✓ Conversão concluída com sucesso!")
        self.btn_converter.configure(state="normal")
        messagebox.showinfo("Concluído",
                            f"Arquivo salvo em:\n{self._path_saida}")

    def _erro(self, msg):
        self.progress.stop()
        self.btn_converter.configure(state="normal")
        self._log(f"ERRO: {msg}")
        messagebox.showerror("Erro", msg)


# --------------------------------------------------------------------------- #
# INTEGRAÇÃO COM O MENU PRINCIPAL
# --------------------------------------------------------------------------- #

def _build_content(win):
    """Monta a tela dentro de uma janela (Toplevel) já criada pelo
    menu_principal.py, seguindo o padrão dos outros módulos do app."""
    win.title("Conversor NF-e — ICMS Unificado")
    win.resizable(False, False)
    win.configure(bg=_t.BG_APP)
    _t.apply_theme(win)

    frame = TransmitFrame(win)
    frame.pack(fill="both", expand=True)

    win.update_idletasks()
    return frame


if __name__ == "__main__":
    # Execução independente (fora do app principal), útil para testes.
    root = tk.Tk()
    root.title("Conversor NF-e — ICMS Unificado")
    root.resizable(False, False)
    root.configure(bg=_t.BG_APP)
    _t.apply_theme(root)
    TransmitFrame(root).pack(fill="both", expand=True)

    root.update_idletasks()
    w, h = root.winfo_width(), root.winfo_height()
    sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
    root.geometry(f"+{(sw-w)//2}+{(sh-h)//2}")

    root.mainloop()