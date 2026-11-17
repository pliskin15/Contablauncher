"""
Cruzamento Balancete x Adiantamento — tela antiga (Tkinter). Regras em adiantamento/regras_adiantamento.py.
"""

import os
import sys
import threading
import traceback
from datetime import datetime

from adiantamento.regras_adiantamento import *  # noqa: F401,F403
from adiantamento.regras_adiantamento import processa


# --------------------------------------------------------------------------
# INTERFACE TKINTER
# --------------------------------------------------------------------------
import tkinter as tk
from tkinter import ttk, filedialog, messagebox


class CruzamentoFrame(ttk.Frame):
    def __init__(self, master=None):
        super().__init__(master)
        self.v_ad = tk.StringVar()
        self.v_bal = tk.StringVar()
        self.v_out = tk.StringVar()
        self._monta()

    def _monta(self):
        pad = {"padx": 10, "pady": 6}
        fr = ttk.Frame(self, padding=12)
        fr.pack(fill="both", expand=True)
        fr.columnconfigure(1, weight=1)
        fr.rowconfigure(5, weight=1)

        ttk.Label(fr, text="Cruzamento Balancete x Adiantamento",
                  font=("Segoe UI", 14, "bold")).grid(row=0, column=0, columnspan=3, sticky="w", **pad)

        ttk.Label(fr, text="Adiantamento (.xlsx):").grid(row=1, column=0, sticky="w", **pad)
        ttk.Entry(fr, textvariable=self.v_ad).grid(row=1, column=1, sticky="ew", **pad)
        ttk.Button(fr, text="Procurar...", command=self._pick_ad).grid(row=1, column=2, **pad)

        ttk.Label(fr, text="Balancete (.xls/.xlsx):").grid(row=2, column=0, sticky="w", **pad)
        ttk.Entry(fr, textvariable=self.v_bal).grid(row=2, column=1, sticky="ew", **pad)
        ttk.Button(fr, text="Procurar...", command=self._pick_bal).grid(row=2, column=2, **pad)

        ttk.Label(fr, text="Salvar análise em:").grid(row=3, column=0, sticky="w", **pad)
        ttk.Entry(fr, textvariable=self.v_out).grid(row=3, column=1, sticky="ew", **pad)
        ttk.Button(fr, text="Escolher...", command=self._pick_out).grid(row=3, column=2, **pad)

        self.btn = ttk.Button(fr, text="Gerar análise", command=self._executar)
        self.btn.grid(row=4, column=0, columnspan=3, sticky="ew", **pad)

        self.txt = tk.Text(fr, height=12, state="disabled", font=("Consolas", 9), wrap="word")
        self.txt.grid(row=5, column=0, columnspan=3, sticky="nsew", **pad)
        sb = ttk.Scrollbar(fr, command=self.txt.yview)
        sb.grid(row=5, column=3, sticky="ns")
        self.txt["yscrollcommand"] = sb.set

        self.pb = ttk.Progressbar(fr, mode="indeterminate")
        self.pb.grid(row=6, column=0, columnspan=3, sticky="ew", **pad)

    # --- seleção de arquivos
    def _pick_ad(self):
        p = filedialog.askopenfilename(title="Planilha de adiantamento",
                                       filetypes=[("Excel", "*.xlsx *.xlsm"), ("Todos", "*.*")])
        if p:
            self.v_ad.set(p)
            self._sugere_saida(p)

    def _pick_bal(self):
        p = filedialog.askopenfilename(title="Balancete",
                                       filetypes=[("Excel", "*.xls *.xlsx"), ("Todos", "*.*")])
        if p:
            self.v_bal.set(p)

    def _pick_out(self):
        p = filedialog.asksaveasfilename(title="Salvar análise", defaultextension=".xlsx",
                                         filetypes=[("Excel", "*.xlsx")],
                                         initialfile=self._nome_padrao())
        if p:
            self.v_out.set(p)

    def _nome_padrao(self):
        return f"analise_balancete_adiantamento_{datetime.now():%Y%m%d_%H%M}.xlsx"

    def _sugere_saida(self, base):
        if not self.v_out.get():
            self.v_out.set(os.path.join(os.path.dirname(base), self._nome_padrao()))

    # --- log
    def _log(self, msg):
        def _w():
            self.txt.configure(state="normal")
            self.txt.insert("end", msg + "\n")
            self.txt.see("end")
            self.txt.configure(state="disabled")
        self.after(0, _w)

    # --- execução em thread (não trava a janela)
    def _executar(self):
        ad, bal, out = self.v_ad.get().strip(), self.v_bal.get().strip(), self.v_out.get().strip()
        if not (ad and os.path.isfile(ad)):
            return messagebox.showwarning("Atenção", "Selecione a planilha de adiantamento.")
        if not (bal and os.path.isfile(bal)):
            return messagebox.showwarning("Atenção", "Selecione o balancete.")
        if not out:
            return messagebox.showwarning("Atenção", "Escolha onde salvar a análise.")

        self.btn.configure(state="disabled")
        self.pb.start(12)
        self.txt.configure(state="normal"); self.txt.delete("1.0", "end"); self.txt.configure(state="disabled")

        def trabalho():
            try:
                processa(ad, bal, out, log=self._log)
                self.after(0, lambda: self._fim(True, out))
            except PermissionError:
                self._log("ERRO: não foi possível gravar o arquivo. Ele está aberto no Excel?")
                self.after(0, lambda: self._fim(False, "Não foi possível gravar o arquivo de saída.\nFeche-o no Excel e tente de novo."))
            except Exception as e:  # noqa: BLE001
                self._log("ERRO: " + str(e))
                self._log(traceback.format_exc())
                self.after(0, lambda: self._fim(False, str(e)))

        threading.Thread(target=trabalho, daemon=True).start()

    def _fim(self, ok, msg):
        self.pb.stop()
        self.btn.configure(state="normal")
        if ok:
            if messagebox.askyesno("Concluído", "Análise gerada com sucesso.\n\nAbrir o arquivo agora?"):
                try:
                    os.startfile(msg)  # Windows
                except AttributeError:
                    import subprocess
                    subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", msg])
        else:
            messagebox.showerror("Erro", msg)


def main():
    root = tk.Tk()
    root.title("Cruzamento Balancete x Adiantamento")
    root.geometry("760x520")
    root.minsize(680, 460)
    CruzamentoFrame(root).pack(fill="both", expand=True)
    root.mainloop()



if __name__ == "__main__":
    main()