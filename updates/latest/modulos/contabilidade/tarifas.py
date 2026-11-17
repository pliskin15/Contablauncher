# -*- coding: utf-8 -*-
"""
Módulo "Robô de Busca" para o app Contabilidade/Prisma.

Padrão do app: expõe  _build_content(win)  e  MODULE_INFO.
Percorre uma pasta (com subpastas), lê os Excel, localiza Data/Histórico/Valor pelo nome do
cabeçalho e exporta para CSV as linhas cujo Histórico atende ao PARÂMETRO DE BUSCA escolhido
na tela (lista editável de termos + modo: começa com / contém / igual).
Os termos ficam salvos entre execuções.
"""
import os, threading, datetime as dt
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

MODULE_INFO = {"id": "tarifas", "titulo": "Robô de Busca", "icone": "🤖"}

# cores: tema do Cofre; se o módulo rodar fora do app, usa o tema escuro (slate) original
try:
    from core import theme as _theme
    BG, PANEL, FG, MUTED = _theme.BG_APP, _theme.CARD_BG, _theme.FG_TEXT, _theme.FG_MUTED
    ACCENT, ACCENT_H, BORDER = _theme.ACCENT_CYAN, _theme.PRIMARY_HOVER, _theme.GRID_LINE
    ON_ACCENT = BG
except ImportError:
    _theme = None
    BG, PANEL, FG, MUTED = "#0f172a", "#1e293b", "#e2e8f0", "#94a3b8"
    ACCENT, ACCENT_H, BORDER = "#38bdf8", "#7dd3fc", "#334155"
    ON_ACCENT = "#0f172a"


# regras (configuração, leitura dos Excel, filtro e CSV): tarifas_regras.py
from tarifas_regras import (  # noqa: F401
    CFG_PATH, EXTENSOES, LINHAS_CAB, MODOS, NOMES_DATA, NOMES_HIST, NOMES_VALOR, PREFIXOS_PADRAO, achar_cabecalho,
    carregar_cfg, extrair, ler_abas, montar_filtro, norm, para_data, para_numero, salvar_cfg,
)


# ---------------- tela ----------------
def _estilo(win):
    st = ttk.Style(win)
    try:
        st.theme_use("clam")
    except tk.TclError:
        pass
    st.configure("T.TFrame", background=BG)
    st.configure("P.TFrame", background=PANEL)
    st.configure("T.TLabel", background=BG, foreground=FG, font=("Segoe UI", 10))
    st.configure("P.TLabel", background=PANEL, foreground=FG, font=("Segoe UI", 10))
    st.configure("H.TLabel", background=BG, foreground=ACCENT, font=("Segoe UI", 15, "bold"))
    st.configure("M.TLabel", background=PANEL, foreground=MUTED, font=("Segoe UI", 9))
    st.configure("T.TButton", background=PANEL, foreground=FG, bordercolor=BORDER, padding=6)
    st.map("T.TButton", background=[("active", BORDER)])
    st.configure("A.TButton", background=ACCENT, foreground=ON_ACCENT, font=("Segoe UI", 10, "bold"), padding=8)
    st.map("A.TButton", background=[("active", ACCENT_H), ("disabled", BORDER)])
    st.configure("T.TEntry", fieldbackground=BG, foreground=FG, bordercolor=BORDER, insertcolor=FG)
    st.configure("T.TCombobox", fieldbackground=BG, foreground=FG, background=PANEL, arrowcolor=FG)
    st.configure("T.Horizontal.TProgressbar", background=ACCENT, troughcolor=PANEL, bordercolor=BORDER)


def _build_content(win):
    """Monta a tela dentro de `win` (Frame/Toplevel do app)."""
    if _theme is not None:
        _theme.apply_theme(win)
    _estilo(win)
    cfg = carregar_cfg()
    estado = {"parar": False, "rodando": False}

    raiz = ttk.Frame(win, style="T.TFrame", padding=16)
    raiz.pack(fill="both", expand=True)
    ttk.Label(raiz, text="Robô de Busca", style="H.TLabel").pack(anchor="w")
    ttk.Label(raiz, text="Varre a pasta, lê os Excel e exporta Data, Histórico e Valor "
                         "das linhas que atendem ao parâmetro de busca.",
              style="T.TLabel", foreground=MUTED).pack(anchor="w", pady=(0, 12))

    # --- parâmetro de busca
    box = ttk.Frame(raiz, style="P.TFrame", padding=12)
    box.pack(fill="x")
    ttk.Label(box, text="Parâmetro de busca (Histórico)", style="P.TLabel",
              font=("Segoe UI", 10, "bold")).grid(row=0, column=0, columnspan=3, sticky="w")
    ttk.Label(box, text="Modo:", style="P.TLabel").grid(row=1, column=0, sticky="w", pady=(8, 0))
    var_modo = tk.StringVar(value=cfg.get("modo", "Começa com"))
    cb = ttk.Combobox(box, textvariable=var_modo, values=list(MODOS), state="readonly",
                      width=14, style="T.TCombobox")
    cb.grid(row=1, column=1, sticky="w", padx=8, pady=(8, 0))

    lst = tk.Listbox(box, height=6, bg=BG, fg=FG, selectbackground=ACCENT, selectforeground=ON_ACCENT,
                     highlightthickness=1, highlightbackground=BORDER, relief="flat",
                     font=("Segoe UI", 10), activestyle="none")
    lst.grid(row=2, column=0, columnspan=2, sticky="nsew", pady=8)
    for t in cfg["termos"]:
        lst.insert("end", t)
    var_novo = tk.StringVar()
    ent = ttk.Entry(box, textvariable=var_novo, style="T.TEntry")
    ent.grid(row=3, column=0, columnspan=2, sticky="ew")

    def add(_e=None):
        t = var_novo.get().strip()
        if t and t.upper() not in [x.upper() for x in lst.get(0, "end")]:
            lst.insert("end", t.upper())
        var_novo.set("")

    def rem():
        for i in reversed(lst.curselection()):
            lst.delete(i)

    def padrao():
        lst.delete(0, "end")
        for t in PREFIXOS_PADRAO:
            lst.insert("end", t)
        var_modo.set("Começa com")

    ent.bind("<Return>", add)
    bt = ttk.Frame(box, style="P.TFrame")
    bt.grid(row=2, column=2, rowspan=2, sticky="n", padx=(10, 0), pady=8)
    ttk.Button(bt, text="Adicionar", style="T.TButton", command=add).pack(fill="x")
    ttk.Button(bt, text="Remover", style="T.TButton", command=rem).pack(fill="x", pady=4)
    ttk.Button(bt, text="Restaurar padrão", style="T.TButton", command=padrao).pack(fill="x")
    box.columnconfigure(1, weight=1)

    # --- pastas
    pf = ttk.Frame(raiz, style="P.TFrame", padding=12)
    pf.pack(fill="x", pady=10)
    var_pasta, var_saida = tk.StringVar(value=cfg.get("pasta", "")), tk.StringVar(value=cfg.get("saida", ""))

    def esc_pasta():
        p = filedialog.askdirectory(title="Pasta com os arquivos Excel")
        if p:
            var_pasta.set(p)

    def esc_saida():
        p = filedialog.asksaveasfilename(title="Salvar CSV como", defaultextension=".csv",
                                         filetypes=[("CSV", "*.csv")],
                                         initialfile=f"tarifas_{dt.datetime.now():%Y%m%d_%H%M%S}.csv")
        if p:
            var_saida.set(p)

    ttk.Label(pf, text="Pasta de origem:", style="P.TLabel").grid(row=0, column=0, sticky="w")
    ttk.Entry(pf, textvariable=var_pasta, style="T.TEntry").grid(row=0, column=1, sticky="ew", padx=8)
    ttk.Button(pf, text="Escolher…", style="T.TButton", command=esc_pasta).grid(row=0, column=2)
    ttk.Label(pf, text="Salvar CSV em:", style="P.TLabel").grid(row=1, column=0, sticky="w", pady=(8, 0))
    ttk.Entry(pf, textvariable=var_saida, style="T.TEntry").grid(row=1, column=1, sticky="ew", padx=8, pady=(8, 0))
    ttk.Button(pf, text="Escolher…", style="T.TButton", command=esc_saida).grid(row=1, column=2, pady=(8, 0))
    pf.columnconfigure(1, weight=1)

    # --- ações / log
    ac = ttk.Frame(raiz, style="T.TFrame")
    ac.pack(fill="x")
    btn_run = ttk.Button(ac, text="▶  Extrair", style="A.TButton")
    btn_run.pack(side="left")
    btn_stop = ttk.Button(ac, text="Parar", style="T.TButton", state="disabled")
    btn_stop.pack(side="left", padx=8)
    pb = ttk.Progressbar(ac, style="T.Horizontal.TProgressbar", mode="determinate")
    pb.pack(side="left", fill="x", expand=True, padx=(8, 0))

    logbox = tk.Text(raiz, height=10, bg=PANEL, fg=FG, insertbackground=FG, relief="flat",
                     font=("Consolas", 9), state="disabled", highlightthickness=1,
                     highlightbackground=BORDER)
    logbox.pack(fill="both", expand=True, pady=(10, 0))

    def log(msg):
        def _w():
            logbox.configure(state="normal")
            logbox.insert("end", msg + "\n")
            logbox.see("end")
            logbox.configure(state="disabled")
        win.after(0, _w)

    def prog(a, b):
        win.after(0, lambda: pb.configure(maximum=max(b, 1), value=a))

    def fim(total, sem, err, saida):
        estado["rodando"] = False
        btn_run.configure(state="normal")
        btn_stop.configure(state="disabled")
        log(f"\nConcluído: {total} linha(s) em {saida}")
        if sem or err:
            log(f"Atenção: {len(sem)} arquivo(s) sem cabeçalho reconhecido e {len(err)} com erro "
                f"(veja *_pendencias.txt).")
        messagebox.showinfo("Robô de Busca", f"{total} linha(s) exportada(s).\n\n{saida}")

    def rodar():
        termos = list(lst.get(0, "end"))
        if not termos:
            return messagebox.showwarning("Robô de Busca", "Adicione ao menos um termo de busca.")
        pasta = var_pasta.get().strip()
        if not os.path.isdir(pasta):
            return messagebox.showwarning("Robô de Busca", "Escolha uma pasta de origem válida.")
        saida = var_saida.get().strip() or os.path.join(
            pasta, f"tarifas_{dt.datetime.now():%Y%m%d_%H%M%S}.csv")
        var_saida.set(saida)
        salvar_cfg({"termos": termos, "modo": var_modo.get(), "pasta": pasta, "saida": var_saida.get()})
        estado.update(parar=False, rodando=True)
        btn_run.configure(state="disabled")
        btn_stop.configure(state="normal")
        log(f"Busca: {var_modo.get()} {termos}")

        def trabalho():
            try:
                t, s, e = extrair(pasta, saida, termos, MODOS[var_modo.get()], log,
                                  lambda: estado["parar"], prog)
                win.after(0, lambda: fim(t, s, e, saida))
            except Exception as ex:
                msg = str(ex)            # 'ex' deixa de existir ao sair do except

                def _err():
                    estado["rodando"] = False
                    btn_run.configure(state="normal")
                    btn_stop.configure(state="disabled")
                    messagebox.showerror("Robô de Busca", msg)
                win.after(0, _err)
        threading.Thread(target=trabalho, daemon=True).start()

    btn_run.configure(command=rodar)
    btn_stop.configure(command=lambda: estado.update(parar=True))


if __name__ == "__main__":  # teste isolado
    root = tk.Tk()
    root.title("Robô de Busca")
    root.geometry("780x640")
    root.configure(bg=BG)
    _build_content(root)
    root.mainloop()
