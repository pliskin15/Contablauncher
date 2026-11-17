"""Conferência Legado x Protheus por filial e CFOP.

Protheus = sistema novo (relatório Validação); Legado = sistema anterior (abas por filial).
"""
import argparse
import json
import os
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox

from core import theme
# regras (leitura, comparação, Excel): conferencia_regras.py — as mesmas da tela nova
from conferencia_regras import SEM_CFOP, comparar, destino_seguro, excel, ler, resumo  # noqa: F401


class ConferenciaFrame(tk.Frame):
    def __init__(self, master):
        super().__init__(master, bg=theme.BG_APP)
        self.paths = [tk.StringVar(value="Nenhum arquivo selecionado"),
                      tk.StringVar(value="Nenhum arquivo selecionado")]
        self._sel = [None, None]
        self.msg = tk.StringVar(value="Selecione os dois relatórios originais de Excel.")
        self._build()

    def _build(self):
        bar = tk.Frame(self, bg=theme.PRIMARY, height=44)
        bar.pack(fill="x")
        bar.pack_propagate(False)
        tk.Label(bar, text="⚖️  Conferência Legado x Protheus",
                 bg=theme.PRIMARY, fg="white",
                 font=("Segoe UI Semibold", 12)).pack(side="left", padx=16, pady=10)

        body = tk.Frame(self, bg=theme.BG_APP, padx=24, pady=16)
        body.pack(fill="both", expand=True)
        body.columnconfigure(0, weight=1)

        tk.Label(body, text="Compara os totais por filial e CFOP entre os dois sistemas.",
                 bg=theme.BG_APP, fg=theme.FG_MUTED,
                 font=("Segoe UI", 9)).grid(row=0, column=0, sticky="w")

        self._row(body, "🅿️  Protheus — Validação (Filial / Cod. Fiscal / Vlr.Total)", 0, 1)
        self._row(body, "📜  Legado — abas por filial (CFOP / TOTAL)", 1, 3)

        rodape = tk.Frame(self, bg=theme.BG_APP, padx=24)
        rodape.pack(fill="x", pady=(0, 12))
        self.btn = tk.Button(rodape, text="📊  Gerar planilha de resultado",
                             bg=theme.PRIMARY, fg="white",
                             activebackground=theme.PRIMARY_HOVER, activeforeground="white",
                             font=("Segoe UI Semibold", 11), relief="flat", bd=0,
                             cursor="hand2", padx=18, pady=7, command=self._gerar)
        self.btn.pack(side="right")
        tk.Label(rodape, textvariable=self.msg, bg=theme.BG_APP, fg=theme.FG_MUTED,
                 font=("Segoe UI", 9), anchor="w", justify="left",
                 wraplength=420).pack(side="left", fill="x", expand=True)

    def _row(self, parent, label, i, row):
        tk.Label(parent, text=label, bg=theme.BG_APP, fg=theme.FG_TEXT,
                 font=("Segoe UI Semibold", 10)).grid(row=row, column=0, sticky="w", pady=(14, 2))
        frm = tk.Frame(parent, bg=theme.BG_APP)
        frm.grid(row=row + 1, column=0, sticky="ew")
        tk.Label(frm, textvariable=self.paths[i], bg=theme.CARD_BG, fg=theme.FG_MUTED,
                 font=("Segoe UI", 9), anchor="w", padx=8, pady=5, wraplength=420,
                 justify="left").pack(side="left", fill="x", expand=True)
        tk.Button(frm, text="Procurar", bg=theme.SURFACE2, fg=theme.FG_TEXT,
                  activebackground=theme.GRID_LINE, activeforeground="white",
                  font=("Segoe UI", 10), relief="flat", bd=0, cursor="hand2",
                  padx=10, pady=5,
                  command=lambda: self._escolher(i)).pack(side="left", padx=(6, 0))

    def _escolher(self, i):
        p = filedialog.askopenfilename(parent=self, filetypes=[("Excel", "*.xlsx *.xls")])
        if p:
            self._sel[i] = p
            self.paths[i].set(os.path.basename(p))

    def _gerar(self):
        if not all(self._sel):
            messagebox.showerror("Arquivos", "Selecione os dois arquivos.", parent=self); return
        dest = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                            initialfile="Resultado_conferencia.xlsx",
                                            filetypes=[("Excel", "*.xlsx")])
        if not dest:
            return
        src = list(self._sel)   # [Protheus, Legado]
        try:
            destino_seguro(dest, src)
        except ValueError as e:
            messagebox.showerror("Destino", str(e), parent=self); return
        self.btn.config(state="disabled")
        self.msg.set("Processando. Aguarde a confirmação…")

        def trabalho():
            try:
                dados = comparar(*src); excel(dados, dest)
                qtd = sum(r[5] != "OK" for r in dados["rows"])
                try:
                    from fiscal import historico
                    historico.registrar("Legado x Protheus", dest, f"{qtd} grupos com divergência ou pendência", **resumo(dados))
                except Exception:
                    pass   # histórico é auxiliar: nunca impede a conferência
                self.after(0, lambda: self._concluir(
                    f"Arquivo salvo: {dest}\n{qtd} grupos com divergência ou ausência.",
                    False, dest))
            except Exception as e:
                mensagem = str(e)
                self.after(0, lambda: self._concluir(mensagem, True))
        threading.Thread(target=trabalho, daemon=True).start()

    def _concluir(self, m, erro, dest=None):
        self.btn.config(state="normal")
        self.msg.set("Erro na leitura." if erro else "Conferência concluída.")
        if erro:
            messagebox.showerror("Conferência", m, parent=self)
        elif messagebox.askyesno("Conferência", m + "\n\nDeseja abrir o arquivo?", parent=self):
            try:
                os.startfile(dest)
            except Exception:
                pass


def _build_content(win):
    win.title("Conferência Legado x Protheus")
    win.geometry("660x330")
    win.minsize(560, 320)
    win.configure(bg=theme.BG_APP)
    theme.apply_theme(win)
    ConferenciaFrame(win).pack(fill="both", expand=True)


def janela():
    root = tk.Tk()
    _build_content(root)
    root.mainloop()


if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('--novo', help='Protheus');p.add_argument('--anterior', help='Legado');p.add_argument('--json');p.add_argument('--saida');args=p.parse_args()
    if args.novo and args.anterior:
        d=comparar(args.novo,args.anterior)
        if args.json:Path(args.json).write_text(json.dumps(d,ensure_ascii=False),encoding='utf-8')
        if args.saida:excel(d,args.saida)
        print(f'{len(d["rows"])} grupos; {sum(x[5]!="OK" for x in d["rows"])} divergências/ausências')
    else:janela()
