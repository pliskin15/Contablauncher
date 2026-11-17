"""
livro_fiscal.py
Módulo autônomo com as duas atividades do Livro Fiscal:
  - Livro Fiscal × Relatórios  (iniciar_conciliacao)
  - Livro Fiscal × Contabilidade (iniciar_comparador_diario)

Pode ser usado standalone (if __name__ == "__main__") ou
integrado ao menu_principal.py via _build_content(root).
"""

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

import core.theme

# regras (leitura dos PDFs, conciliações): livro_fiscal_regras.py — as mesmas da tela nova
from livro_fiscal_regras import *  # noqa: F401,F403,E402
from livro_fiscal_regras import (  # noqa: E402
    CFOPS_VALIDOS, CFOPS_EXCLUIDOS, _fmt, analisar_contabilidade, analisar_relatorios,
)

# Fontes
FONTE = ("Segoe UI", 10)
MONO  = ("Consolas", 10)

# ── Atalhos de cor (lidos do theme para evitar repetição) ──────────────────
def _C(key):
    """Atalho: retorna cor fixa do theme (constantes)."""
    return {
        "BG":      core.theme.BG_APP,
        "BG2":     core.theme.CARD_BG,
        "FG":      core.theme.FG_TEXT,
        "MUTED":   core.theme.FG_MUTED,
        "PRIMARY": core.theme.PRIMARY,
        "PRIMARY_H": core.theme.PRIMARY_HOVER,
        "GREEN":   core.theme.ACCENT_GREEN,
        "RED":     core.theme.ACCENT_RED,
        "ORANGE":  core.theme.ACCENT_ORANGE,
        "GRID":    core.theme.GRID_LINE,
    }[key]


# ══════════════════════════════════════════════════════════════════════════════
#  WIDGETS AUXILIARES  (modernizados com theme.py)
# ══════════════════════════════════════════════════════════════════════════════

def _btn(parent, text, cmd, danger=False, secondary=False):
    """Botão moderno usando as cores do theme."""
    if danger:
        bg   = _C("RED")
        abg  = "#c0392b"
    elif secondary:
        bg   = _C("BG2")
        abg  = _C("GRID")
    else:
        bg   = _C("PRIMARY")
        abg  = _C("PRIMARY_H")

    b = tk.Button(
        parent, text=text, command=cmd,
        font=("Segoe UI Semibold", 10),
        bg=bg, fg=_C("FG"),
        activebackground=abg, activeforeground=_C("FG"),
        relief="flat", bd=0,
        padx=14, pady=7,
        cursor="hand2",
    )
    # Efeito hover
    b.bind("<Enter>", lambda e: b.config(bg=abg))
    b.bind("<Leave>", lambda e: b.config(bg=bg))
    return b


def _entry(parent, width=55):
    """Entry estilizado no tema escuro."""
    e = tk.Entry(
        parent, width=width,
        font=FONTE,
        bg=_C("BG2"), fg=_C("FG"),
        insertbackground=_C("FG"),
        relief="flat",
        bd=0,
        highlightthickness=1,
        highlightbackground=_C("GRID"),
        highlightcolor=_C("PRIMARY"),
    )
    return e


def _label(parent, text, muted=False, title=False):
    """Label estilizado no tema."""
    font = ("Segoe UI", 14, "bold") if title else FONTE
    fg   = _C("MUTED") if muted else _C("FG")
    return tk.Label(parent, text=text, font=font, bg=_C("BG"), fg=fg)


def _section_header(parent, text):
    """Cabeçalho de seção com linha decorativa."""
    f = tk.Frame(parent, bg=_C("BG"))
    tk.Label(f, text=text, font=("Segoe UI Semibold", 11),
             bg=_C("BG"), fg=_C("PRIMARY")).pack(side="left")
    tk.Frame(f, bg=_C("GRID"), height=1).pack(side="left", fill="x", expand=True, padx=(8, 0))
    return f


def _file_row(parent, label_text, row, picker_fn):
    """
    Linha de seleção de arquivo: Label | Entry | Botão.
    Retorna o widget Entry.
    """
    pad_lbl = tk.Label(
        parent, text=label_text, font=("Segoe UI", 10),
        bg=_C("BG"), fg=_C("MUTED"), anchor="w", width=16,
    )
    pad_lbl.grid(row=row, column=0, sticky="w", pady=4, padx=(0, 6))

    e = _entry(parent, width=52)
    e.grid(row=row, column=1, padx=(0, 6), sticky="ew")

    btn = _btn(parent, "📂 Selecionar", lambda ent=e: picker_fn(ent), secondary=True)
    btn.grid(row=row, column=2)
    return e


def _selecionar_pdf(entry):
    p = filedialog.askopenfilename(filetypes=[("PDF files", "*.pdf")])
    if p:
        entry.delete(0, tk.END)
        entry.insert(0, p)

def _selecionar_excel(entry):
    p = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
    if p:
        entry.delete(0, tk.END)
        entry.insert(0, p)


def _saida_text(parent, height=28):
    """Área de texto de saída estilizada."""
    frame = tk.Frame(parent, bg=_C("GRID"), bd=0)
    frame.pack(padx=12, pady=(0, 8), fill="both", expand=True)

    inner = tk.Frame(frame, bg=_C("BG2"), bd=0)
    inner.pack(fill="both", expand=True, padx=1, pady=1)

    txt = scrolledtext.ScrolledText(
        inner, height=height,
        bg=_C("BG2"), fg=_C("FG"),
        font=MONO,
        insertbackground=_C("FG"),
        relief="flat", bd=0,
        padx=10, pady=10,
        selectbackground=_C("PRIMARY"),
        selectforeground=_C("FG"),
    )
    txt.pack(fill="both", expand=True)

    # Tags de cor para o texto de saída
    txt.tag_configure("header",    foreground=_C("PRIMARY"),  font=("Segoe UI Semibold", 11))
    txt.tag_configure("ok",        foreground=_C("GREEN"))
    txt.tag_configure("warn",      foreground=_C("ORANGE"))
    txt.tag_configure("err",       foreground=_C("RED"))
    txt.tag_configure("muted",     foreground=_C("MUTED"))
    txt.tag_configure("separator", foreground=_C("GRID"))

    return txt


# ══════════════════════════════════════════════════════════════════════════════
#  TELA 1 — Livro Fiscal × Relatórios
# ══════════════════════════════════════════════════════════════════════════════

def _build_relatorios(parent, on_voltar=None):
    """Monta a UI de Livro Fiscal × Relatórios dentro de `parent`."""

    for w in parent.winfo_children():
        w.destroy()

    parent.configure(bg=_C("BG"))

    # ── Cabeçalho ────────────────────────────────────────────────────────────
    header = tk.Frame(parent, bg=_C("PRIMARY"), pady=10)
    header.pack(fill="x")
    tk.Label(header, text="📄  Livro Fiscal × Relatórios",
             font=("Segoe UI Semibold", 13), bg=_C("PRIMARY"), fg="white").pack(padx=16)

    # ── Card de entradas ─────────────────────────────────────────────────────
    card = tk.Frame(parent, bg=_C("BG2"), bd=0,
                    highlightthickness=1, highlightbackground=_C("GRID"))
    card.pack(padx=12, pady=10, fill="x")

    inner = tk.Frame(card, bg=_C("BG2"))
    inner.pack(padx=14, pady=12, fill="x")
    inner.columnconfigure(1, weight=1)

    _section_header(inner, "Arquivos de Entrada").grid(
        row=0, column=0, columnspan=3, sticky="ew", pady=(0, 8))

    labels_fns = [
        ("Livro Fiscal",    _selecionar_pdf),
        ("Cupons",          _selecionar_pdf),
        ("Notas à Vista",   _selecionar_pdf),
        ("Notas a Prazo",   _selecionar_pdf),
    ]
    entries = []
    for i, (lbl, fn) in enumerate(labels_fns, start=1):
        e = _file_row(inner, lbl, i, fn)
        entries.append(e)

    entry_livro, entry_cupons, entry_notas, entry_prazo = entries

    # ── Área de saída ────────────────────────────────────────────────────────
    saida = _saida_text(parent, height=26)

    # ── Lógica de execução ──
    def executar():
        try:
            livro  = entry_livro.get().strip()
            cupons = entry_cupons.get().strip()
            notas  = entry_notas.get().strip()
            prazo  = entry_prazo.get().strip()
            if not all([livro, cupons, notas, prazo]):
                messagebox.showwarning("Aviso", "Selecione todos os arquivos antes de executar.")
                return
            r = analisar_relatorios(livro, cupons, notas, prazo)
            saida.delete("1.0", tk.END)
            saida.insert(tk.END, "RESUMO DA CONCILIAÇÃO\n", "header")
            saida.insert(tk.END, "─" * 44 + "\n", "separator")
            saida.insert(tk.END, f"  Somente no Livro : {len(r['so_no_livro'])}\n")
            saida.insert(tk.END, f"  Em ambos         : {r['em_ambos']}\n\n")
            saida.insert(tk.END, "DIVERGÊNCIAS (apenas no Livro)\n", "header")
            saida.insert(tk.END, "─" * 44 + "\n", "separator")
            for x in r["so_no_livro"][:50]:
                saida.insert(tk.END, f"  Série {x['serie']}  Nº {x['numero']}\n", "warn")
                saida.insert(tk.END, f"  Valor: {_fmt(x['valor'])}\n\n", "muted")
            saida.insert(tk.END, "DIFERENÇAS DE VALOR\n", "header")
            saida.insert(tk.END, "─" * 44 + "\n", "separator")
            for x in r["diferencas"]:
                saida.insert(tk.END, f"  Série {x['serie']}  Nº {x['numero']}\n", "warn")
                saida.insert(tk.END, f"  Livro     : {_fmt(x['livro'])}\n")
                saida.insert(tk.END, f"  Relatório : {_fmt(x['relatorio'])}\n")
                saida.insert(tk.END, f"  Diferença : {_fmt(x['dif'])}\n\n", "err")
            saida.insert(tk.END, f"  Total das diferenças: {_fmt(r['total_difs'])}\n\n",
                         "err" if r["total_difs"] > 0 else "ok")
            saida.insert(tk.END, "COMPARATIVO POR TIPO\n", "header")
            saida.insert(tk.END, "─" * 44 + "\n", "separator")
            for tipo in ("NFCE", "NFS"):
                t = r["por_tipo"][tipo]
                saida.insert(tk.END, f"  {tipo}\n", "muted")
                saida.insert(tk.END, f"  Livro     : {_fmt(t['livro'])}\n")
                saida.insert(tk.END, f"  Relatório : {_fmt(t['relatorio'])}\n")
                saida.insert(tk.END, f"  Diferença : {_fmt(t['dif'])}\n\n", "ok" if abs(t["dif"]) < 0.01 else "err")
            g = r["geral"]
            saida.insert(tk.END, "COMPARATIVO GERAL\n", "header")
            saida.insert(tk.END, "─" * 44 + "\n", "separator")
            saida.insert(tk.END, f"  Total Livro      : {_fmt(g['livro'])}\n")
            saida.insert(tk.END, f"  Total Relatórios : {_fmt(g['relatorio'])}\n")
            saida.insert(tk.END, f"  Diferença        : {_fmt(g['dif'])}\n\n", "ok" if abs(g["dif"]) < 0.01 else "err")
            saida.insert(tk.END, "NOTAS GOODCARD (à vista)\n", "header")
            saida.insert(tk.END, "─" * 44 + "\n", "separator")
            if r["notas_good"]:
                for x in r["notas_good"]:
                    saida.insert(tk.END, f"  Série {x['serie']}  Nº {x['numero']}  {_fmt(x['valor'])}\n", "warn")
            else:
                saida.insert(tk.END, "  Nenhuma nota com COND. = GOOD encontrada.\n", "ok")
        except Exception as e:
            messagebox.showerror("Erro", str(e))

    # ── Barra de botões ──────────────────────────────────────────────────────
    btn_bar = tk.Frame(parent, bg=_C("BG"), pady=6)
    btn_bar.pack(fill="x", padx=12)

    _btn(btn_bar, "▶  Executar", executar).pack(side="left", padx=(0, 6))
    _btn(btn_bar, "🗑  Limpar",
         lambda: saida.delete("1.0", tk.END), danger=True).pack(side="left")
    if on_voltar:
        _btn(btn_bar, "← Voltar", on_voltar, secondary=True).pack(side="right")


# ══════════════════════════════════════════════════════════════════════════════
#  TELA 2 — Livro Fiscal × Contabilidade
# ══════════════════════════════════════════════════════════════════════════════

def _build_contabilidade(parent, on_voltar=None):
    """Monta a UI de Livro Fiscal × Contabilidade dentro de `parent`."""

    for w in parent.winfo_children():
        w.destroy()

    parent.configure(bg=_C("BG"))

    # ── Cabeçalho ────────────────────────────────────────────────────────────
    header = tk.Frame(parent, bg=_C("PRIMARY"), pady=10)
    header.pack(fill="x")
    tk.Label(header, text="📊  Livro Fiscal × Contabilidade",
             font=("Segoe UI Semibold", 13), bg=_C("PRIMARY"), fg="white").pack(padx=16)

    # ── Card de entradas ─────────────────────────────────────────────────────
    card = tk.Frame(parent, bg=_C("BG2"), bd=0,
                    highlightthickness=1, highlightbackground=_C("GRID"))
    card.pack(padx=12, pady=10, fill="x")

    inner = tk.Frame(card, bg=_C("BG2"))
    inner.pack(padx=14, pady=12, fill="x")
    inner.columnconfigure(1, weight=1)

    _section_header(inner, "Arquivos de Entrada").grid(
        row=0, column=0, columnspan=3, sticky="ew", pady=(0, 8))

    entry_pdf   = _file_row(inner, "Livro Fiscal",   1, _selecionar_pdf)
    entry_excel = _file_row(inner, "Contabilidade",  2, _selecionar_excel)

    # ── Área de saída ────────────────────────────────────────────────────────
    saida = _saida_text(parent, height=26)

    # ── Lógica de execução ──
    def executar():
        try:
            caminho_pdf   = entry_pdf.get().strip()
            caminho_excel = entry_excel.get().strip()
            if not caminho_pdf or not caminho_excel:
                messagebox.showwarning("Aviso", "Selecione os dois arquivos antes de executar.")
                return
            r = analisar_contabilidade(caminho_pdf, caminho_excel)
            saida.delete("1.0", tk.END)
            saida.insert(tk.END, "LIVRO × CONTABILIDADE — DIÁRIO\n", "header")
            saida.insert(tk.END, "─" * 44 + "\n", "separator")
            for x in r["dias"]:
                saida.insert(tk.END, f"\n  📅 Dia {x['dia']}\n", "header")
                saida.insert(tk.END, f"  Livro NFCE   : {_fmt(x['livro_nfce'])}\n")
                saida.insert(tk.END, f"  Contab. NFCE : {_fmt(x['cont_nfce'])}\n",
                             "ok" if abs(x["livro_nfce"] - x["cont_nfce"]) < 0.01 else "err")
                saida.insert(tk.END, f"  Livro NFS    : {_fmt(x['livro_nfs'])}\n")
                saida.insert(tk.END, f"  Contab. NFS  : {_fmt(x['cont_nfs'])}\n",
                             "ok" if abs(x["livro_nfs"] - x["cont_nfs"]) < 0.01 else "err")
            t = r["totais"]
            saida.insert(tk.END, "\n")
            saida.insert(tk.END, "SOMATÓRIA DO PERÍODO\n", "header")
            saida.insert(tk.END, "─" * 44 + "\n", "separator")
            saida.insert(tk.END, f"  Livro   NFCE total : {_fmt(t['livro_nfce'])}\n")
            saida.insert(tk.END, f"  Contab. NFCE total : {_fmt(t['cont_nfce'])}\n")
            d1 = t["livro_nfce"] - t["cont_nfce"]
            saida.insert(tk.END, f"  Dif. NFCE          : {_fmt(d1)}\n\n", "ok" if abs(d1) < 0.01 else "err")
            saida.insert(tk.END, f"  Livro   NFS  total : {_fmt(t['livro_nfs'])}\n")
            saida.insert(tk.END, f"  Contab. NFS  total : {_fmt(t['cont_nfs'])}\n")
            d2 = t["livro_nfs"] - t["cont_nfs"]
            saida.insert(tk.END, f"  Dif. NFS           : {_fmt(d2)}\n\n", "ok" if abs(d2) < 0.01 else "err")
            saida.insert(tk.END, f"  Livro   TOTAL      : {_fmt(t['livro_nfce'] + t['livro_nfs'])}\n")
            saida.insert(tk.END, f"  Contab. TOTAL      : {_fmt(t['cont_nfce'] + t['cont_nfs'])}\n")
            saida.insert(tk.END, "─" * 44 + "\n\n", "separator")
            if r["divergencias"]:
                saida.insert(tk.END, "DIVERGÊNCIAS ENCONTRADAS\n", "header")
                saida.insert(tk.END, "─" * 44 + "\n", "separator")
                for x in r["divergencias"]:
                    saida.insert(tk.END, f"  Dia {x['dia']}  {x['tipo']}\n"
                                         f"  Livro: {_fmt(x['livro'])}   Contab: {_fmt(x['contab'])}   "
                                         f"Dif: {_fmt(x['livro'] - x['contab'])}\n\n", "err")
            else:
                saida.insert(tk.END, "  ✅ Nenhuma divergência encontrada.\n", "ok")
        except Exception as e:
            messagebox.showerror("Erro", str(e))

    # ── Barra de botões ──────────────────────────────────────────────────────
    btn_bar = tk.Frame(parent, bg=_C("BG"), pady=6)
    btn_bar.pack(fill="x", padx=12)

    _btn(btn_bar, "▶  Executar", executar).pack(side="left", padx=(0, 6))
    _btn(btn_bar, "🗑  Limpar",
         lambda: saida.delete("1.0", tk.END), danger=True).pack(side="left")
    if on_voltar:
        _btn(btn_bar, "← Voltar", on_voltar, secondary=True).pack(side="right")


# ══════════════════════════════════════════════════════════════════════════════
#  TELA PRINCIPAL — submenu com abas (Notebook estilizado)
# ══════════════════════════════════════════════════════════════════════════════

def _estilizar_notebook(root):
    """Aplica estilo moderno ao Notebook usando as cores do theme."""
    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except Exception:
        pass
    style.configure("LF.TNotebook",
                    background=_C("BG"),
                    borderwidth=0,
                    tabmargins=[0, 0, 0, 0])
    style.configure("LF.TNotebook.Tab",
                    background=_C("BG2"),
                    foreground=_C("MUTED"),
                    font=("Segoe UI Semibold", 10),
                    padding=[18, 8],
                    borderwidth=0)
    style.map("LF.TNotebook.Tab",
              background=[("selected", _C("PRIMARY")), ("active", _C("PRIMARY_H"))],
              foreground=[("selected", "white"),       ("active", "white")])


def _build_content(root):
    """
    Monta toda a UI do módulo Livro Fiscal dentro de `root`
    (pode ser Tk, Toplevel ou qualquer Frame pai).
    """
    root.configure(bg=_C("BG"))
    _estilizar_notebook(root)

    nb = ttk.Notebook(root, style="LF.TNotebook")
    nb.pack(fill="both", expand=True, padx=0, pady=0)

    aba1 = tk.Frame(nb, bg=_C("BG"))
    aba2 = tk.Frame(nb, bg=_C("BG"))
    nb.add(aba1, text="  📄 Livro × Relatórios  ")
    nb.add(aba2, text="  📊 Livro × Contabilidade  ")

    _build_relatorios(aba1)
    _build_contabilidade(aba2)


# ══════════════════════════════════════════════════════════════════════════════
#  STANDALONE
# ══════════════════════════════════════════════════════════════════════════════

def main():
    root = tk.Tk()
    root.title("Livro Fiscal")
    root.geometry("1100x740")
    root.minsize(900, 580)
    core.theme.apply_theme(root)   # aplica paleta base do sistema
    _build_content(root)
    root.mainloop()


if __name__ == "__main__":
    main()