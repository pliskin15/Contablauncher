"""
core/login.py
Telas de autenticação em Tkinter (mesmo fluxo do Prisma V22):
- LoginDialog           : modal de login com link "Esqueci minha senha"
- WizardAdminDialog     : cria o 1º administrador quando não há usuários
- RecuperarSenhaDialog  : um administrador redefine a senha de outro usuário

exigir_login(parent) devolve o usuário autenticado (dict, com a função em "role") ou None.
"""

from __future__ import annotations

import logging
import tkinter as tk
from tkinter import messagebox

from core import auth, theme, versao

log = logging.getLogger(__name__)

SENHA_MIN = 6


class _Dialogo(tk.Toplevel):
    """Base: janela modal centralizada, com os campos e o rótulo de erro."""

    def __init__(self, parent: tk.Misc | None, titulo: str, largura: int, altura: int):
        super().__init__(parent)
        self.title(titulo)
        self.configure(bg=theme.BG_APP)
        self.resizable(False, False)
        self._parent = parent
        self._centralizar(largura, altura)
        self.protocol("WM_DELETE_WINDOW", self.cancelar)
        self.bind("<Escape>", lambda _e: self.cancelar())
        self.corpo = tk.Frame(self, bg=theme.BG_APP, padx=28, pady=20)
        self.corpo.pack(fill="both", expand=True)
        self._erro = tk.Label(self.corpo, text="", bg=theme.BG_APP, fg=theme.ACCENT_RED,
                              font=("Segoe UI", 9), wraplength=largura - 70, justify="left")

    def _centralizar(self, w: int, h: int) -> None:
        x = (self.winfo_screenwidth() - w) // 2
        y = max((self.winfo_screenheight() - h) // 2 - 30, 0)
        self.geometry(f"{w}x{h}+{x}+{y}")

    def campo(self, rotulo: str, senha: bool = False, texto: str = "") -> tk.Entry:
        tk.Label(self.corpo, text=rotulo, bg=theme.BG_APP, fg=theme.FG_MUTED,
                 font=("Segoe UI", 9)).pack(anchor="w", pady=(8, 2))
        e = tk.Entry(self.corpo, show="•" if senha else "", bg=theme.CARD_BG, fg=theme.FG_TEXT,
                     insertbackground=theme.FG_TEXT, relief="flat", font=("Segoe UI", 11),
                     highlightthickness=1, highlightbackground=theme.GRID_LINE, highlightcolor=theme.ACCENT_CYAN)
        e.pack(fill="x", ipady=5)
        if texto:
            e.insert(0, texto)
        return e

    def botao(self, pai: tk.Misc, texto: str, comando, principal: bool = True) -> tk.Button:
        return tk.Button(pai, text=texto, command=comando, relief="flat", bd=0, cursor="hand2",
                         bg=theme.PRIMARY if principal else theme.SURFACE2, fg="white" if principal else theme.FG_TEXT,
                         activebackground=theme.PRIMARY_HOVER if principal else theme.GRID_LINE, activeforeground="white",
                         font=("Segoe UI Semibold", 10) if principal else ("Segoe UI", 10), padx=18, pady=7)

    def mostrar_erro(self, msg: str) -> None:
        self._erro.config(text=msg)
        if not self._erro.winfo_ismapped():
            self._erro.pack(fill="x", pady=(8, 0))

    def limpar_erro(self) -> None:
        self._erro.config(text="")
        self._erro.pack_forget()

    def abrir(self) -> None:
        """Mostra como modal e só retorna quando a janela fechar."""
        self.update_idletasks()
        self.deiconify()
        self.lift()
        self.attributes("-topmost", True)
        self.after(200, lambda: self.attributes("-topmost", False))
        self.grab_set()
        self.focus_force()
        self.wait_window(self)

    def cancelar(self) -> None:
        self.destroy()


# ─────────────────────────────────────────────────────────────────────────────
# RECUPERAR SENHA
# ─────────────────────────────────────────────────────────────────────────────

class RecuperarSenhaDialog(_Dialogo):
    def __init__(self, parent: tk.Misc | None = None):
        super().__init__(parent, "Recuperar senha", 400, 470)
        tk.Label(self.corpo, text="Só um administrador pode redefinir senhas.", bg=theme.BG_APP,
                 fg=theme.FG_MUTED, font=("Segoe UI", 9)).pack(anchor="w")
        self._adm = self.campo("Username de um administrador")
        self._adm_p = self.campo("Senha do administrador", senha=True)
        self._user = self.campo("Username que terá a senha redefinida")
        self._nova = self.campo("Nova senha", senha=True)
        self._rep = self.campo("Confirmar nova senha", senha=True)
        linha = tk.Frame(self.corpo, bg=theme.BG_APP)
        linha.pack(fill="x", pady=(16, 0))
        self.botao(linha, "Salvar", self._salvar).pack(side="left")
        self.botao(linha, "Cancelar", self.cancelar, principal=False).pack(side="left", padx=8)
        self._adm.focus_set()

    def _salvar(self) -> None:
        self.limpar_erro()
        username, nova, rep = self._user.get().strip(), self._nova.get(), self._rep.get()
        if not username:
            return self.mostrar_erro("Informe o username.")
        try:
            adm = auth.authenticate(self._adm.get().strip(), self._adm_p.get())
        except auth.LoginBloqueado as e:
            return self.mostrar_erro(str(e))
        except Exception as e:
            log.exception("Falha ao autenticar administrador")
            return self.mostrar_erro(f"Erro: {e}")
        if not adm or auth.normalizar_role(adm.get("role")) != "admin":
            return self.mostrar_erro("Credenciais de administrador inválidas.")
        if not auth.find_user(username, only_active=True):
            return self.mostrar_erro("Usuário não encontrado ou inativo.")
        if len(nova) < SENHA_MIN:
            return self.mostrar_erro(f"A nova senha deve ter pelo menos {SENHA_MIN} caracteres.")
        if nova != rep:
            return self.mostrar_erro("A confirmação não confere com a nova senha.")
        try:
            auth.set_password(username, nova)
        except Exception as e:
            log.exception("Falha ao alterar senha")
            return self.mostrar_erro(f"Erro ao alterar senha: {e}")
        messagebox.showinfo("Recuperar senha", "Senha alterada com sucesso.", parent=self)
        self.destroy()


# ─────────────────────────────────────────────────────────────────────────────
# LOGIN
# ─────────────────────────────────────────────────────────────────────────────

class LoginDialog(_Dialogo):
    """Modal de login. O usuário autenticado fica em self.usuario (None se cancelou)."""

    def __init__(self, parent: tk.Misc | None = None):
        super().__init__(parent, "Entrar — Contabilidade", 380, 390)
        self.usuario: dict | None = None
        tk.Label(self.corpo, text="Contabilidade", bg=theme.BG_APP, fg=theme.ACCENT_CYAN,
                 font=("Segoe UI", 20, "bold")).pack(pady=(0, 4))
        self._user = self.campo("Username")
        self._pwd = self.campo("Senha", senha=True)
        link = tk.Label(self.corpo, text="Esqueci minha senha", bg=theme.BG_APP, fg=theme.ACCENT_BLUE,
                        font=("Segoe UI", 9, "underline"), cursor="hand2")
        link.pack(anchor="e", pady=(6, 0))
        link.bind("<Button-1>", lambda _e: self._recuperar())
        linha = tk.Frame(self.corpo, bg=theme.BG_APP)
        linha.pack(fill="x", pady=(14, 0))
        self._btn = self.botao(linha, "Entrar", self._entrar)
        self._btn.pack(side="left")
        self.botao(linha, "Cancelar", self.cancelar, principal=False).pack(side="left", padx=8)
        tk.Label(self.corpo, text=f"Versão {versao.obter()}", bg=theme.BG_APP, fg=theme.FG_DIM,
                 font=("Segoe UI", 8)).pack(side="bottom", pady=(10, 0))
        self._user.bind("<Return>", lambda _e: self._pwd.focus_set())
        self._pwd.bind("<Return>", lambda _e: self._entrar())
        self._user.focus_set()

    def _entrar(self) -> None:
        self.limpar_erro()
        username, senha = self._user.get().strip(), self._pwd.get()
        if not username or not senha:
            return self.mostrar_erro("Preencha username e senha.")
        self._btn.config(state="disabled", text="Entrando…")
        self.update_idletasks()
        try:
            u = auth.authenticate(username, senha)
        except auth.LoginBloqueado as e:
            self._pwd.delete(0, "end")
            return self._falhou(str(e))
        except Exception as e:
            log.exception("Falha no login")
            return self._falhou(f"Erro: {e}")
        if not u:
            self._pwd.delete(0, "end")
            self._pwd.focus_set()
            return self._falhou("Usuário ou senha inválidos.")
        self.usuario = u
        self.destroy()

    def _falhou(self, msg: str) -> None:
        self._btn.config(state="normal", text="Entrar")
        self.mostrar_erro(msg)

    def _recuperar(self) -> None:
        RecuperarSenhaDialog(self).abrir()


# ─────────────────────────────────────────────────────────────────────────────
# WIZARD PRIMEIRO ADMIN
# ─────────────────────────────────────────────────────────────────────────────

class WizardAdminDialog(_Dialogo):
    """Cria o primeiro administrador quando não há usuários cadastrados."""

    def __init__(self, parent: tk.Misc | None = None):
        super().__init__(parent, "Criar administrador", 400, 440)
        self.criado = False
        tk.Label(self.corpo, text="Criar usuário Administrador", bg=theme.BG_APP, fg=theme.ACCENT_CYAN,
                 font=("Segoe UI", 13, "bold")).pack()
        self._nome = self.campo("Nome completo")
        self._user = self.campo("Username")
        self._email = self.campo("E-mail")
        self._pwd = self.campo(f"Senha (mín. {SENHA_MIN} caracteres)", senha=True)
        self.botao(self.corpo, "Criar administrador", self._salvar).pack(anchor="w", pady=(16, 0))
        self._nome.focus_set()

    def _salvar(self) -> None:
        self.limpar_erro()
        nome, user, email, senha = (self._nome.get().strip(), self._user.get().strip(),
                                    self._email.get().strip(), self._pwd.get())
        if not all([nome, user, email, senha]):
            return self.mostrar_erro("Preencha todos os campos.")
        if len(senha) < SENHA_MIN:
            return self.mostrar_erro(f"A senha deve ter pelo menos {SENHA_MIN} caracteres.")
        try:
            auth.create_user(username=user, senha=senha, email=email, role="admin", nome=nome)
        except Exception as e:
            return self.mostrar_erro(f"Falha ao criar administrador:\n{e}")
        self.criado = True
        messagebox.showinfo("Criar administrador", "Administrador criado com sucesso.\nFaça login em seguida.", parent=self)
        self.destroy()


# ─────────────────────────────────────────────────────────────────────────────
# FUNÇÃO DE ENTRADA — usada pelo menu_principal
# ─────────────────────────────────────────────────────────────────────────────

def exigir_login(parent: tk.Misc | None = None) -> dict | None:
    """
    1. Se não houver usuários → abre o wizard do 1º administrador.
    2. Abre o modal de login.
    Registra a sessão (auth.set_current_user) e devolve o usuário, ou None se cancelado.
    """
    if not auth.existe_usuario():
        wiz = WizardAdminDialog(parent)
        wiz.abrir()
        if not wiz.criado:
            return None
    dlg = LoginDialog(parent)
    dlg.abrir()
    if dlg.usuario:
        auth.set_current_user(dlg.usuario)
    return dlg.usuario
