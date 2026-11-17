# -*- coding: utf-8 -*-
"""
Ferramenta para reduzir a base de Notas Fiscais e enviar por email.

Fluxo:
1. Usuário seleciona o arquivo .xlsx de origem (base completa).
2. O programa filtra as linhas com STATUS = "AUTORIZADA" e cujo
   número de dias em atraso (hoje - EMISSAO) esteja entre 83 e 90
   (intervalo inclusive, configurável no topo do arquivo).
3. Gera uma nova planilha .xlsx apenas com as colunas solicitadas.
4. Envia essa planilha por email (Outlook/Office365 - SMTP) para o
   destinatário fixo, anexando o arquivo gerado.

Requisitos:
    pip install openpyxl

Autor: gerado com apoio do Claude
"""

import os
import threading
from datetime import datetime, date

import tkinter as tk
from tkinter import ttk, filedialog, messagebox


# Tema do app principal — usa as cores do core/theme.py quando disponível.
# Se o arquivo for rodado sozinho (fora do app), cai num tema padrão simples.
try:
    from core.theme import T, registrar_callback
except Exception:
    def T(chave: str) -> str:
        _FALLBACK = {
            "BG": "#0f1521", "PAINEL": "#161d2c", "BORDA": "#2a3344",
            "ACENTO": "#5b9bf5", "ACENTO2": "#3d7fe0", "TEXTO": "#e3e8f0",
            "TEXTO_SEC": "#7c8aa0", "VERDE": "#4ec98c", "AMARELO": "#e0a23c",
            "VERMELHO": "#e0586c",
        }
        return _FALLBACK.get(chave, "#e3e8f0")

    def registrar_callback(fn) -> None:
        pass

# regras (filtro, planilha reduzida, e-mail): notas/regras_atraso.py — as mesmas da tela nova
import smtplib  # noqa: E402  (a tela trata SMTPAuthenticationError)
from notas.regras_atraso import *  # noqa: E402,F401,F403
from notas.regras_atraso import EMAIL_DESTINATARIO, enviar_email, processar_planilha  # noqa: E402


# --------------------------------------------------------------------------- #
# INTERFACE GRÁFICA (TKINTER)
# --------------------------------------------------------------------------- #

class NotasEmAtrasoFrame(tk.Frame):
    """Frame embutível — usado dentro de um Toplevel do app principal,
    seguindo o tema (core/theme.py). Também pode rodar sozinho (ver o
    bloco no final do arquivo)."""

    def __init__(self, master):
        super().__init__(master, bg=T("BG"))

        self.caminho_origem = tk.StringVar()
        self.caminho_saida = None
        self.linhas_filtradas = []

        self._montar_layout()
        registrar_callback(self._reaplicar_tema)

    # ------------------------------------------------------------------ #
    def _montar_layout(self):
        pad = {"padx": 12, "pady": 6}

        self.lbl_titulo = tk.Label(
            self,
            text="Redutor de Notas Fiscais em Atraso",
            font=("Segoe UI Semibold", 14),
            bg=T("BG"), fg=T("ACENTO"),
        )
        self.lbl_titulo.pack(pady=(16, 4))

        self.lbl_subtitulo = tk.Label(
            self,
            text="Status = AUTORIZADA  |  Atraso entre {} e {} dias".format(
                DIAS_ATRASO_MIN, DIAS_ATRASO_MAX
            ),
            font=("Segoe UI", 10),
            bg=T("BG"), fg=T("TEXTO_SEC"),
        )
        self.lbl_subtitulo.pack(pady=(0, 12))

        # --- Seleção de arquivo ---------------------------------------- #
        self.frame_arquivo = tk.LabelFrame(
            self, text="1. Arquivo de origem (base completa)", padx=10, pady=10,
            bg=T("PAINEL"), fg=T("TEXTO"),
        )
        self.frame_arquivo.pack(fill="x", **pad)

        linha_arquivo = tk.Frame(self.frame_arquivo, bg=T("PAINEL"))
        linha_arquivo.pack(fill="x")
        self.linha_arquivo = linha_arquivo

        self.entry_arquivo = tk.Entry(
            linha_arquivo, textvariable=self.caminho_origem, state="readonly",
            readonlybackground=T("BG"), fg=T("TEXTO"), relief="flat",
        )
        self.entry_arquivo.pack(side="left", fill="x", expand=True, padx=(0, 8), ipady=3)

        self.btn_selecionar = tk.Button(
            linha_arquivo, text="Selecionar arquivo...", command=self.selecionar_arquivo,
            bg=T("BORDA"), fg=T("TEXTO"), relief="flat", cursor="hand2",
            activebackground=T("ACENTO2"), activeforeground="#ffffff",
        )
        self.btn_selecionar.pack(side="right")

        # --- Processamento ------------------------------------------------ #
        self.frame_processo = tk.LabelFrame(
            self, text="2. Gerar planilha reduzida", padx=10, pady=10,
            bg=T("PAINEL"), fg=T("TEXTO"),
        )
        self.frame_processo.pack(fill="x", **pad)

        self.btn_processar = tk.Button(
            self.frame_processo, text="Gerar planilha reduzida", command=self.processar,
            state="disabled", bg=T("BORDA"), fg=T("TEXTO"), relief="flat", cursor="hand2",
            activebackground=T("ACENTO2"), activeforeground="#ffffff",
        )
        self.btn_processar.pack(anchor="w")

        self.label_resultado = tk.Label(
            self.frame_processo, text="Nenhum arquivo gerado ainda.",
            bg=T("PAINEL"), fg=T("TEXTO_SEC"),
        )
        self.label_resultado.pack(anchor="w", pady=(6, 0))

        # --- Envio de email ------------------------------------------------ #
        self.frame_email = tk.LabelFrame(
            self, text="3. Enviar por email", padx=10, pady=10,
            bg=T("PAINEL"), fg=T("TEXTO"),
        )
        self.frame_email.pack(fill="x", **pad)

        self.lbl_de = tk.Label(self.frame_email, text="De: {}".format(EMAIL_REMETENTE),
                                bg=T("PAINEL"), fg=T("TEXTO_SEC"))
        self.lbl_de.grid(row=0, column=0, sticky="w")
        self.lbl_para = tk.Label(self.frame_email, text="Para: {}".format(EMAIL_DESTINATARIO),
                                  bg=T("PAINEL"), fg=T("TEXTO_SEC"))
        self.lbl_para.grid(row=1, column=0, sticky="w")

        self.lbl_senha = tk.Label(self.frame_email, text="Senha do email:",
                                   bg=T("PAINEL"), fg=T("TEXTO"))
        self.lbl_senha.grid(row=2, column=0, sticky="w", pady=(8, 0))
        self.entry_senha = tk.Entry(
            self.frame_email, show="*", width=30,
            bg=T("BG"), fg=T("TEXTO"), insertbackground=T("TEXTO"), relief="flat",
        )
        self.entry_senha.grid(row=2, column=1, sticky="w", pady=(8, 0), ipady=3)

        self.btn_enviar = tk.Button(
            self.frame_email, text="Enviar email", command=self.enviar, state="disabled",
            bg=T("BORDA"), fg=T("TEXTO"), relief="flat", cursor="hand2",
            activebackground=T("ACENTO2"), activeforeground="#ffffff",
        )
        self.btn_enviar.grid(row=3, column=0, columnspan=2, sticky="w", pady=(10, 0))

        # --- Log ------------------------------------------------------------ #
        self.frame_log = tk.LabelFrame(
            self, text="Status", padx=10, pady=10, bg=T("PAINEL"), fg=T("TEXTO"),
        )
        self.frame_log.pack(fill="both", expand=True, **pad)

        self.text_log = tk.Text(
            self.frame_log, height=8, state="disabled", wrap="word",
            bg=T("BG"), fg=T("TEXTO"), insertbackground=T("TEXTO"),
            relief="flat", borderwidth=0,
        )
        self.text_log.pack(fill="both", expand=True)

    # ------------------------------------------------------------------ #
    def _reaplicar_tema(self):
        """Reaplica as cores quando o usuário troca de tema no app."""
        self.config(bg=T("BG"))
        self.lbl_titulo.config(bg=T("BG"), fg=T("ACENTO"))
        self.lbl_subtitulo.config(bg=T("BG"), fg=T("TEXTO_SEC"))

        for frame in (self.frame_arquivo, self.frame_processo, self.frame_email, self.frame_log):
            frame.config(bg=T("PAINEL"), fg=T("TEXTO"))

        self.linha_arquivo.config(bg=T("PAINEL"))
        self.entry_arquivo.config(readonlybackground=T("BG"), fg=T("TEXTO"))
        self.btn_selecionar.config(bg=T("BORDA"), fg=T("TEXTO"), activebackground=T("ACENTO2"))
        self.btn_processar.config(bg=T("BORDA"), fg=T("TEXTO"), activebackground=T("ACENTO2"))
        self.label_resultado.config(bg=T("PAINEL"))
        self.lbl_de.config(bg=T("PAINEL"), fg=T("TEXTO_SEC"))
        self.lbl_para.config(bg=T("PAINEL"), fg=T("TEXTO_SEC"))
        self.lbl_senha.config(bg=T("PAINEL"), fg=T("TEXTO"))
        self.entry_senha.config(bg=T("BG"), fg=T("TEXTO"), insertbackground=T("TEXTO"))
        self.btn_enviar.config(bg=T("BORDA"), fg=T("TEXTO"), activebackground=T("ACENTO2"))
        self.text_log.config(bg=T("BG"), fg=T("TEXTO"), insertbackground=T("TEXTO"))

    # ------------------------------------------------------------------ #
    def log(self, mensagem):
        self.text_log.configure(state="normal")
        self.text_log.insert("end", mensagem + "\n")
        self.text_log.see("end")
        self.text_log.configure(state="disabled")
        self.update_idletasks()

    # ------------------------------------------------------------------ #
    def selecionar_arquivo(self):
        caminho = filedialog.askopenfilename(
            title="Selecione a planilha de origem",
            filetypes=[("Arquivos Excel", "*.xlsx")],
        )
        if caminho:
            self.caminho_origem.set(caminho)
            self.btn_processar.config(state="normal")
            self.label_resultado.config(text="Arquivo selecionado. Clique em 'Gerar planilha reduzida'.")
            self.btn_enviar.config(state="disabled")
            self.caminho_saida = None

    # ------------------------------------------------------------------ #
    def processar(self):
        caminho = self.caminho_origem.get()
        if not caminho:
            messagebox.showwarning("Atenção", "Selecione um arquivo primeiro.")
            return

        self.btn_processar.config(state="disabled")
        self.log("Iniciando processamento de: {}".format(caminho))

        def tarefa():
            try:
                linhas, caminho_saida = processar_planilha(caminho, log_callback=self.log)
                self.linhas_filtradas = linhas
                self.caminho_saida = caminho_saida

                if len(linhas) == 0:
                    self.label_resultado.config(
                        text="Nenhuma nota encontrada dentro do critério de atraso.",
                        fg=T("AMARELO"),
                    )
                    self.btn_enviar.config(state="disabled")
                else:
                    self.label_resultado.config(
                        text="{} nota(s) encontrada(s). Arquivo salvo em:\n{}".format(
                            len(linhas), caminho_saida
                        ),
                        fg=T("VERDE"),
                    )
                    self.btn_enviar.config(state="normal")
            except Exception as exc:
                self.log("ERRO: {}".format(exc))
                messagebox.showerror("Erro ao processar", str(exc))
            finally:
                self.btn_processar.config(state="normal")

        threading.Thread(target=tarefa, daemon=True).start()

    # ------------------------------------------------------------------ #
    def enviar(self):
        if not self.caminho_saida or not os.path.exists(self.caminho_saida):
            messagebox.showwarning("Atenção", "Gere a planilha reduzida antes de enviar.")
            return

        senha = self.entry_senha.get()
        if not senha:
            messagebox.showwarning("Atenção", "Digite a senha do email antes de enviar.")
            return

        confirmar = messagebox.askyesno(
            "Confirmar envio",
            "Enviar o arquivo:\n{}\n\nPara: {}\n\nConfirma?".format(
                os.path.basename(self.caminho_saida), EMAIL_DESTINATARIO
            ),
        )
        if not confirmar:
            return

        self.btn_enviar.config(state="disabled")

        def tarefa():
            try:
                enviar_email(self.caminho_saida, senha, log_callback=self.log)
                messagebox.showinfo("Sucesso", "Email enviado com sucesso!")
                self.entry_senha.delete(0, "end")
            except smtplib.SMTPAuthenticationError as exc:
                codigo = getattr(exc, "smtp_code", "?")
                detalhe = getattr(exc, "smtp_error", b"")
                if isinstance(detalhe, bytes):
                    detalhe = detalhe.decode("utf-8", errors="replace")
                self.log("ERRO DE AUTENTICAÇÃO (código {}):".format(codigo))
                self.log(detalhe)
                messagebox.showerror(
                    "Erro de autenticação",
                    "O servidor recusou a autenticação.\n\n"
                    "Código: {}\nDetalhe do servidor:\n{}\n\n"
                    "Veja a janela de Status para o texto completo. "
                    "Normalmente indica que é preciso usar uma 'senha de "
                    "aplicativo' (MFA ativo) ou que o SMTP AUTH está "
                    "desabilitado pelo TI.".format(codigo, detalhe[:300]),
                )
            except smtplib.SMTPException as exc:
                self.log("ERRO SMTP: {} - {}".format(type(exc).__name__, exc))
                messagebox.showerror("Erro ao enviar email", "{}: {}".format(type(exc).__name__, exc))
            except Exception as exc:
                self.log("ERRO: {} - {}".format(type(exc).__name__, exc))
                messagebox.showerror("Erro ao enviar email", str(exc))
            finally:
                self.btn_enviar.config(state="normal")

        threading.Thread(target=tarefa, daemon=True).start()


# --------------------------------------------------------------------------- #
# INTEGRAÇÃO COM O MENU PRINCIPAL
# --------------------------------------------------------------------------- #

def _build_content(win):
    """Monta a tela dentro de uma janela (Toplevel) já criada pelo
    menu_principal.py, seguindo o padrão dos outros módulos do app."""
    win.title("Redutor de Notas Fiscais em Atraso")
    win.geometry("620x560")
    win.minsize(560, 480)
    win.configure(bg=T("BG"))

    frame = NotasEmAtrasoFrame(win)
    frame.pack(fill="both", expand=True)
    return frame


if __name__ == "__main__":
    # Execução independente (fora do app principal), útil para testes.
    root = tk.Tk()
    root.title("Redutor de Notas Fiscais em Atraso")
    root.geometry("620x560")
    root.minsize(560, 480)
    root.configure(bg=T("BG"))
    NotasEmAtrasoFrame(root).pack(fill="both", expand=True)
    root.mainloop()