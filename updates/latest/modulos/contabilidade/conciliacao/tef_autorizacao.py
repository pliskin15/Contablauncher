"""
Conciliador de Autorização — tela antiga (Tkinter). Regras em conciliacao/tef_regras.py.
"""

import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from conciliacao.tef_regras import *  # noqa: F401,F403
from conciliacao.tef_regras import gerar_relatorio
from core import theme


# ----------------------------------------------------------------------
# Interface gráfica (Tkinter)
# ----------------------------------------------------------------------

class App(tk.Frame):
    def __init__(self, master=None):
        super().__init__(master, bg=theme.BG_APP)

        self.caminho_transacoes = tk.StringVar()
        self.caminho_conciliacao = tk.StringVar()

        self._montar_interface()

    def _montar_interface(self):
        tk.Label(self, text="Conciliador de Autorização", font=("Segoe UI", 14, "bold"),
                 bg=theme.BG_APP, fg=theme.FG_TEXT).pack(pady=(18, 4))
        tk.Label(
            self,
            text='Cruza a coluna "Autorização" do relatório de Transações\n'
                 'com a coluna "AUTHO" da aba "Banco" do arquivo de conciliação.',
            font=("Segoe UI", 9), bg=theme.BG_APP, fg=theme.FG_MUTED, justify="center",
        ).pack(pady=(0, 12))

        frame = tk.Frame(self, bg=theme.BG_APP)
        frame.pack(fill="x", padx=16, pady=8)
        frame.columnconfigure(1, weight=1)

        self._linha_arquivo(frame, 0, "Relatório de Transações:", self.caminho_transacoes)
        self._linha_arquivo(frame, 1, "Arquivo de Conciliação:", self.caminho_conciliacao)

        self.botao_gerar = tk.Button(
            self, text="Gerar relatório", font=("Segoe UI", 11, "bold"),
            bg=theme.PRIMARY, fg="white", activebackground=theme.PRIMARY_HOVER,
            activeforeground="white", relief="flat", bd=0, cursor="hand2",
            padx=24, pady=9, command=self._ao_clicar_gerar,
        )
        self.botao_gerar.pack(pady=18)

        self.barra_progresso = ttk.Progressbar(self, mode="indeterminate", length=420)
        self.label_status = tk.Label(self, text="", font=("Segoe UI", 9),
                                     bg=theme.BG_APP, fg=theme.FG_MUTED)
        self.label_status.pack()

    def _linha_arquivo(self, frame, linha, rotulo, variavel):
        tk.Label(frame, text=rotulo, font=("Segoe UI", 10), bg=theme.BG_APP,
                 fg=theme.FG_TEXT).grid(row=linha, column=0, sticky="w", pady=6)
        tk.Entry(frame, textvariable=variavel, font=("Segoe UI", 9), state="readonly",
                 readonlybackground=theme.SURFACE2, fg=theme.FG_TEXT, relief="flat", bd=0,
                 highlightthickness=1, highlightbackground=theme.GRID_LINE).grid(
            row=linha, column=1, sticky="ew", padx=8, ipady=4)
        tk.Button(frame, text="Procurar...", font=("Segoe UI", 9), bg=theme.SURFACE2,
                  fg=theme.FG_TEXT, activebackground=theme.GRID_LINE, activeforeground="white",
                  relief="flat", bd=0, cursor="hand2", padx=12, pady=4,
                  command=lambda: self._escolher_arquivo(variavel)).grid(row=linha, column=2)

    def _escolher_arquivo(self, variavel):
        caminho = filedialog.askopenfilename(
            title="Selecione o arquivo", filetypes=[("Arquivos Excel", "*.xlsx *.xlsm")])
        if caminho:
            variavel.set(caminho)

    def _ao_clicar_gerar(self):
        caminho_t = self.caminho_transacoes.get().strip()
        caminho_c = self.caminho_conciliacao.get().strip()

        if not caminho_t or not caminho_c:
            messagebox.showwarning("Arquivos faltando", "Selecione os dois arquivos antes de gerar o relatório.")
            return

        caminho_saida = filedialog.asksaveasfilename(
            title="Salvar relatório como", defaultextension=".xlsx",
            filetypes=[("Arquivo Excel", "*.xlsx")], initialfile="cruzamento_autorizacao.xlsx",
        )
        if not caminho_saida:
            return

        self.botao_gerar.config(state="disabled")
        self.barra_progresso.pack(pady=(0, 8))
        self.barra_progresso.start(10)
        self.label_status.config(text="Processando...")

        threading.Thread(target=self._gerar_em_segundo_plano, args=(caminho_t, caminho_c, caminho_saida)).start()

    def _gerar_em_segundo_plano(self, caminho_t, caminho_c, caminho_saida):
        try:
            resultado = gerar_relatorio(caminho_t, caminho_c, caminho_saida)
            self.after(0, self._ao_terminar_sucesso, resultado, caminho_saida)
        except Exception as e:
            self.after(0, self._ao_terminar_erro, str(e))

    def _ao_terminar_sucesso(self, resultado, caminho_saida):
        self.barra_progresso.stop()
        self.barra_progresso.pack_forget()
        self.botao_gerar.config(state="normal")
        self.label_status.config(text=f"Relatório salvo em: {os.path.basename(caminho_saida)}")
        messagebox.showinfo(
            "Concluído",
            "Relatório gerado com sucesso!\n\n"
            f"Relacionadas: {resultado['relacionadas']}\n"
            f"Só em Transações: {resultado['so_transacoes']}\n"
            f"Só no Banco: {resultado['so_banco']}\n"
            f"Valores divergentes: {resultado['divergentes']}\n\n"
            f"Salvo em:\n{caminho_saida}",
        )

    def _ao_terminar_erro(self, mensagem_erro):
        self.barra_progresso.stop()
        self.barra_progresso.pack_forget()
        self.botao_gerar.config(state="normal")
        self.label_status.config(text="Erro ao gerar o relatório.")
        messagebox.showerror("Erro", f"Não foi possível gerar o relatório:\n\n{mensagem_erro}")


def _build_content(win) -> None:
    win.title("Conciliador de Autorização")
    win.geometry("580x320")
    win.minsize(540, 300)
    win.configure(bg=theme.BG_APP)
    theme.apply_theme(win)
    App(win).pack(fill="both", expand=True)


if __name__ == "__main__":
    root = tk.Tk()
    _build_content(root)
    root.mainloop()
