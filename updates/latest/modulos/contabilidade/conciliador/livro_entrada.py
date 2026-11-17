import tkinter as tk
from tkinter import filedialog, messagebox
from datetime import datetime

# Regras (leitura do PDF e do razão, divergências): conciliador/regras_livro.py
from conciliador import regras_livro as _regras
from conciliador.regras_livro import (  # noqa: F401
    CFOPS_ALVO, CONTA_CONTAB, _buscar_candidatos, _fmt, _regs_sem_par, ler_livro,
)


def ler_contabilidade(excel_path):
    try:
        return _regras.ler_contabilidade(excel_path)
    except ValueError as e:
        messagebox.showerror("Erro", str(e))
        return {}, {}


# ─────────────────────────────────────────────
#  Interface
# ─────────────────────────────────────────────
from core import theme as _t     # identidade visual do Prisma (core/theme.py)

BG      = _t.BG_APP
BG2     = _t.CARD_BG
BG3     = _t.SURFACE2
BORDA   = _t.GRID_LINE
AZUL    = _t.ACCENT_BLUE
AZUL2   = _t.PRIMARY
VERDE   = _t.ACCENT_GREEN
VERM    = _t.ACCENT_RED
AMARELO = _t.ACCENT_ORANGE
TEXTO   = _t.FG_TEXT
SUBTXT  = _t.FG_MUTED
MONO    = "Consolas"
LABEL_F = ("Segoe UI", 9)
BTN_F   = ("Segoe UI", 9, "bold")
MONO_F  = (MONO, 9)


def _build_content(root):
    hdr = tk.Frame(root, bg=BG, pady=14, padx=24)
    hdr.pack(fill="x")
    tk.Label(hdr, text="LIVRO DE ENTRADAS", font=("Segoe UI",11,"bold"),
             bg=BG, fg=AZUL).pack(side="left")
    tk.Label(hdr, text="  ×  ", font=("Segoe UI",11), bg=BG, fg=SUBTXT).pack(side="left")
    tk.Label(hdr, text="CONTABILIDADE", font=("Segoe UI",11,"bold"),
             bg=BG, fg=AMARELO).pack(side="left")
    tk.Label(hdr, text=f"  —  conta {CONTA_CONTAB}",
             font=("Segoe UI",9), bg=BG, fg=SUBTXT).pack(side="left")
    tk.Label(hdr, text="CFOPs: " + "  ".join(sorted(CFOPS_ALVO)),
             font=("Segoe UI",7), bg=BG, fg=SUBTXT).pack(side="right")

    tk.Frame(root, bg=BORDA, height=1).pack(fill="x")

    top = tk.Frame(root, bg=BG2, padx=20, pady=16)
    top.pack(fill="x")

    def _entry_row(label, color, row):
        tk.Label(top, text=label, font=LABEL_F, bg=BG2, fg=color,
                 width=22, anchor="w").grid(row=row, column=0, padx=(0,8), pady=5)
        e = tk.Entry(top, bg=BG3, fg=TEXTO, insertbackground=TEXTO,
                     relief="flat", font=MONO_F, bd=0,
                     highlightthickness=1, highlightbackground=BORDA, highlightcolor=AZUL)
        e.grid(row=row, column=1, sticky="ew", padx=(0,8), ipady=5)
        top.columnconfigure(1, weight=1)
        return e

    def _btn(txt, cmd, col=AZUL):
        return tk.Button(top, text=txt, command=cmd, bg=col, fg="#fff",
                         font=BTN_F, relief="flat", bd=0,
                         activebackground=AZUL2, activeforeground="#fff",
                         padx=12, pady=6, cursor="hand2")

    entry_pdf   = _entry_row("📘 Livro (PDF)", AZUL, 0)
    entry_excel = _entry_row("📊 Contabilidade (Excel)", AMARELO, 1)

    def _sel_pdf():
        p = filedialog.askopenfilename(filetypes=[("PDF","*.pdf")])
        if p: entry_pdf.delete(0,"end"); entry_pdf.insert(0, p)

    def _sel_excel():
        p = filedialog.askopenfilename(filetypes=[("Excel","*.xlsx *.xls")])
        if p: entry_excel.delete(0,"end"); entry_excel.insert(0, p)

    _btn("Selecionar", _sel_pdf).grid(row=0, column=2, padx=4)
    _btn("Selecionar", _sel_excel, col=_t.PRIMARY).grid(row=1, column=2, padx=4)

    btn_exec = _btn("▶  Executar análise", None, col=VERDE)
    btn_exec.grid(row=0, column=3, rowspan=2, padx=(16,0), pady=4, sticky="ns")

    tk.Frame(root, bg=BORDA, height=1).pack(fill="x")

    frame_out = tk.Frame(root, bg=BG)
    frame_out.pack(fill="both", expand=True)

    saida = tk.Text(frame_out, bg=BG2, fg=TEXTO, font=MONO_F,
                    insertbackground=TEXTO, relief="flat", bd=0,
                    padx=20, pady=16, wrap="none",
                    selectbackground=AZUL2, selectforeground="#fff")
    vsb = tk.Scrollbar(frame_out, orient="vertical",  command=saida.yview, bg=BG3)
    hsb = tk.Scrollbar(frame_out, orient="horizontal", command=saida.xview, bg=BG3)
    saida.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
    vsb.pack(side="right",  fill="y")
    hsb.pack(side="bottom", fill="x")
    saida.pack(fill="both", expand=True)

    saida.tag_configure("titulo",    foreground=AZUL,    font=(MONO, 9, "bold"))
    saida.tag_configure("dia",       foreground=AMARELO, font=(MONO, 9, "bold"))
    saida.tag_configure("livro",     foreground="#60a5fa")
    saida.tag_configure("contab",    foreground="#fbbf24")
    saida.tag_configure("ok",        foreground=VERDE)
    saida.tag_configure("dif",       foreground=VERM,    font=(MONO, 9, "bold"))
    saida.tag_configure("sep",       foreground=SUBTXT)
    saida.tag_configure("cfop_hdr",  foreground="#a78bfa", font=(MONO, 8, "bold"))
    saida.tag_configure("cfop_ln",   foreground="#c4b5fd", font=(MONO, 8))
    saida.tag_configure("div_hdr",   foreground=VERM,    font=(MONO, 8, "bold"))
    saida.tag_configure("div_livro", foreground="#93c5fd", font=(MONO, 8))
    saida.tag_configure("div_cont",  foreground="#fcd34d", font=(MONO, 8))

    def _ins(txt, tag=""):
        saida.insert("end", txt, tag)

    def executar():
        pdf_path   = entry_pdf.get().strip()
        excel_path = entry_excel.get().strip()

        if not pdf_path:
            messagebox.showwarning("Aviso", "Selecione o PDF do livro fiscal.")
            return

        saida.config(state="normal")
        saida.delete("1.0","end")
        _ins("⏳ Lendo arquivos…\n", "sep")
        root.update_idletasks()

        livro_por_dia, livro_regs = ler_livro(pdf_path)

        if excel_path:
            cont_por_dia, cont_regs = ler_contabilidade(excel_path)
            if excel_path and not cont_por_dia:
                _ins("⚠️  Excel carregado mas nenhum lançamento da conta 446 foi encontrado.\n", "dif")
                _ins("   Verifique se o arquivo é o razão correto e se a conta 446 está presente.\n\n", "sep")
        else:
            cont_por_dia, cont_regs = {}, {}

        saida.delete("1.0","end")

        todos_os_dias = sorted(
            set(livro_por_dia) | set(cont_por_dia),
            key=lambda d: datetime.strptime(d, "%d/%m")
        )

        if not todos_os_dias:
            _ins("⚠️  Nenhum dado encontrado. Verifique os arquivos.\n", "dif")
            return

        _ins("📘 LIVRO DE ENTRADAS  ×  CONTABILIDADE (conta 446)\n", "titulo")
        _ins(f"CFOPs: {', '.join(sorted(CFOPS_ALVO))}\n", "sep")
        _ins("─" * 90 + "\n\n", "sep")

        _ins("DETALHE DIÁRIO\n", "titulo")
        _ins("─" * 90 + "\n", "sep")

        divergencias = []

        for dia in todos_os_dias:
            cfops_dia   = livro_por_dia.get(dia, {})
            total_livro = sum(cfops_dia.values())
            total_cont  = cont_por_dia.get(dia, 0.0)
            dif         = total_livro - total_cont

            _ins(f"\n• {dia}\n", "dia")
            _ins(f"  {'Livro total':30s}  {_fmt(total_livro)}\n", "livro")
            _ins(f"  {'Contabilidade (446)':30s}  {_fmt(total_cont)}\n", "contab")

            if abs(dif) < 0.01:
                _ins(f"  {'Diferença':30s}  {_fmt(0.0)}  ✓\n", "ok")
            else:
                _ins(f"  {'Diferença':30s}  {_fmt(dif)}  ◀ DIVERGÊNCIA\n", "dif")
                divergencias.append((dia, total_livro, total_cont, dif))

            if cfops_dia:
                _ins("  CFOPs do dia:\n", "cfop_hdr")
                for cfop, val in sorted(cfops_dia.items()):
                    _ins(f"    {cfop}  →  {_fmt(val)}\n", "cfop_ln")

        # ── Somatória do período ──
        _ins("\n" + "═" * 90 + "\n", "sep")
        _ins("📊 SOMATÓRIA DO PERÍODO\n", "titulo")
        _ins("─" * 90 + "\n", "sep")

        tot_livro = sum(sum(v.values()) for v in livro_por_dia.values())
        tot_cont  = sum(cont_por_dia.values())
        tot_dif   = tot_livro - tot_cont

        _ins(f"\n  {'Livro (total período)':38s}  {_fmt(tot_livro)}\n", "livro")
        _ins(f"  {'Contabilidade 446 (total período)':38s}  {_fmt(tot_cont)}\n", "contab")
        tag_t = "ok" if abs(tot_dif) < 0.01 else "dif"
        suf   = "  ✓ OK" if abs(tot_dif) < 0.01 else "  ◀ DIVERGÊNCIA"
        _ins(f"  {'Diferença':38s}  {_fmt(tot_dif)}{suf}\n", tag_t)

        _ins("\n  Breakdown por CFOP (período completo):\n", "cfop_hdr")
        totais_cfop: dict = {}
        for d_cfops in livro_por_dia.values():
            for cfop, val in d_cfops.items():
                totais_cfop[cfop] = totais_cfop.get(cfop, 0.0) + val
        for cfop, val in sorted(totais_cfop.items()):
            _ins(f"    {cfop}  →  {_fmt(val)}\n", "cfop_ln")

        # ── Divergências detalhadas ──
        _ins("\n" + "═" * 90 + "\n", "sep")

        if not divergencias:
            _ins("✅ Nenhuma divergência encontrada.\n", "ok")
        else:
            _ins(f"🚨 {len(divergencias)} DIVERGÊNCIA(S) — DETALHAMENTO\n", "dif")

            for dia, vl, vc, dif in divergencias:
                _ins("─" * 90 + "\n", "sep")
                _ins(f"  Dia {dia}  |  Livro: {_fmt(vl)}  |  Contab: {_fmt(vc)}  |  Dif: {_fmt(dif)}\n", "dif")

                if dif > 0:
                    # ── Livro > Contabilidade ──
                    # Tenta identificar lançamentos do livro sem par na contabilidade
                    regs_livro = livro_regs.get(dia, [])
                    regs_cont  = cont_regs.get(dia, [])

                    # Monta lista de valores da contabilidade para matching
                    cont_valores = sorted([r["valor"] for r in regs_cont])

                    # Tentativa de subset-sum: quais notas do livro somam a diferença
                    candidatos = _buscar_candidatos(regs_livro, abs(dif))

                    if regs_livro:
                        _ins(f"\n  ↳ Livro maior (+{_fmt(abs(dif))}) — lançamentos do livro sem correspondência na contabilidade:\n", "div_hdr")
                        _ins(
                            f"    {'ESP':<5} {'SER':<5} {'NÚMERO':<12} {'CFOP':<7} {'VALOR':>14}  EMITENTE\n",
                            "div_hdr"
                        )
                        _ins("    " + "·" * 82 + "\n", "sep")

                        # Se encontrou subconjunto exato, destaca só eles; senão mostra todos
                        exibir = candidatos if candidatos else regs_livro
                        sem_par = _regs_sem_par(regs_livro, cont_valores)
                        if sem_par:
                            exibir = sem_par

                        for r in exibir:
                            _ins(
                                f"    {r['esp']:<5} {r['ser']:<5} {r['numero']:<12} "
                                f"{r['cfop']:<7} {_fmt(r['valor']):>14}  {r['emitente']}\n",
                                "div_livro"
                            )
                        _ins(
                            f"    {'':5} {'':5} {'TOTAL':>12}  {'':7} {_fmt(sum(r['valor'] for r in exibir)):>14}",
                            "div_hdr"
                        )
                        if not candidatos and not sem_par:
                            _ins("  (todos os lançamentos do dia exibidos)", "sep")
                        _ins("\n", "")

                else:
                    # ── Contabilidade > Livro ──
                    regs_cont  = cont_regs.get(dia, [])
                    regs_livro = livro_regs.get(dia, [])

                    # Monta lista de valores do livro para matching
                    livro_valores = sorted([r["valor"] for r in regs_livro])

                    candidatos = _buscar_candidatos(regs_cont, abs(dif))

                    if regs_cont:
                        _ins(f"\n  ↳ Contabilidade maior (+{_fmt(abs(dif))}) — lançamentos da contabilidade sem correspondência no livro:\n", "div_hdr")
                        _ins(
                            f"    {'SEQ':<10} {'DOC':<12} {'CONTA PART.':<16} {'VALOR':>14}  HISTÓRICO\n",
                            "div_hdr"
                        )
                        _ins("    " + "·" * 82 + "\n", "sep")

                        sem_par = _regs_sem_par(regs_cont, livro_valores)
                        exibir  = candidatos if candidatos else (sem_par if sem_par else regs_cont)

                        for r in exibir:
                            _ins(
                                f"    {r['seq']:<10} {r['doc']:<12} {r['conta_partida']:<16} "
                                f"{_fmt(r['valor']):>14}  {r['hist']}\n",
                                "div_cont"
                            )
                        _ins(
                            f"    {'':10} {'':12} {'TOTAL':>16} {_fmt(sum(r['valor'] for r in exibir)):>14}",
                            "div_hdr"
                        )
                        if not candidatos and not sem_par:
                            _ins("  (todos os lançamentos do dia exibidos)", "sep")
                        _ins("\n", "")

        saida.config(state="disabled")

    btn_exec.config(command=executar)

    tk.Frame(root, bg=BORDA, height=1).pack(fill="x")
    tk.Label(root, text="Selecione os arquivos e clique em Executar.",
             font=("Segoe UI",8), bg=BG, fg=SUBTXT, anchor="w", padx=16, pady=4).pack(fill="x")


def criar_janela():
    root = tk.Tk()
    root.title("Livro de Entradas × Contabilidade  (conta 446)")
    root.configure(bg=BG)
    root.geometry("1200x820")
    root.minsize(900, 600)
    _build_content(root)
    root.mainloop()


if __name__ == "__main__":
    criar_janela()