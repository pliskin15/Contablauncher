"""
ui/login.py
Telas de autenticação em PyQt6:
- LoginDialog   : modal de login com logo, campos e link "Esqueci minha senha"
- WizardAdminDialog : wizard para criar o 1º administrador
- RecuperarSenhaDialog : modal para redefinir senha sem a senha atual
"""

from __future__ import annotations

import logging
from pathlib import Path

from PyQt6.QtCore import Qt, QSize
from PyQt6.QtGui import QIcon, QPixmap
from PyQt6.QtWidgets import (
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from config import APP_VERSION, LOGO_PATH
from core.auth import (
    LoginBloqueado,
    authenticate,
    create_user,
    find_user,
    load_users,
    set_password,
)
from theme import COLORS

log = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _campo(placeholder: str = "", senha: bool = False) -> QLineEdit:
    e = QLineEdit()
    e.setPlaceholderText(placeholder)
    if senha:
        e.setEchoMode(QLineEdit.EchoMode.Password)
    return e


def _erro_label() -> QLabel:
    lbl = QLabel("")
    lbl.setStyleSheet(f"color: {COLORS['NEGATIVO']}; font-size: 9pt; background: transparent; border: none;")
    lbl.setWordWrap(True)
    lbl.hide()
    return lbl


def _mostrar_erro(lbl: QLabel, msg: str) -> None:
    lbl.setText(msg)
    lbl.show()


def _limpar_erro(lbl: QLabel) -> None:
    lbl.clear()
    lbl.hide()


# ─────────────────────────────────────────────────────────────────────────────
# RECUPERAR SENHA
# ─────────────────────────────────────────────────────────────────────────────

class RecuperarSenhaDialog(QDialog):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Recuperar senha")
        self.setFixedSize(400, 300)
        self.setModal(True)

        layout = QVBoxLayout(self)
        layout.setSpacing(12)
        layout.setContentsMargins(24, 20, 24, 20)

        form = QFormLayout()
        form.setSpacing(10)

        self._e_adm   = _campo("Username de um administrador")
        self._e_adm_p = _campo("Senha do administrador", senha=True)
        self._e_user  = _campo("Username")
        self._e_nova  = _campo("Nova senha", senha=True)
        self._e_rep   = _campo("Confirmar nova senha", senha=True)
        form.addRow("Admin:",               self._e_adm)
        form.addRow("Senha do admin:",      self._e_adm_p)
        form.addRow("Username:",            self._e_user)
        form.addRow("Nova senha:",          self._e_nova)
        form.addRow("Confirmar:",           self._e_rep)
        layout.addLayout(form)

        self._erro = _erro_label()
        layout.addWidget(self._erro)

        btns = QHBoxLayout()
        btn_salvar   = QPushButton("Salvar")
        btn_cancelar = QPushButton("Cancelar")
        btn_cancelar.setObjectName("btn_perigo")
        btn_salvar.clicked.connect(self._salvar)
        btn_cancelar.clicked.connect(self.reject)
        btns.addWidget(btn_salvar)
        btns.addWidget(btn_cancelar)
        layout.addLayout(btns)

        self._e_user.setFocus()

    def _salvar(self) -> None:
        username = self._e_user.text().strip()
        nova     = self._e_nova.text()
        repetir  = self._e_rep.text()

        if not username:
            _mostrar_erro(self._erro, "Informe o username.")
            return
        # Só um administrador autenticado pode redefinir senhas
        try:
            adm = authenticate(self._e_adm.text().strip(), self._e_adm_p.text())
        except LoginBloqueado as e:
            _mostrar_erro(self._erro, str(e))
            return
        except Exception as e:
            log.exception("Falha ao autenticar administrador")
            _mostrar_erro(self._erro, f"Erro: {e}")
            return
        if not adm or adm.get("role") != "admin":
            _mostrar_erro(self._erro, "Credenciais de administrador inválidas.")
            return
        u = find_user(username, only_active=True)
        if not u:
            _mostrar_erro(self._erro, "Usuário não encontrado ou inativo.")
            return
        if len(nova) < 6:
            _mostrar_erro(self._erro, "A nova senha deve ter pelo menos 6 caracteres.")
            return
        if nova != repetir:
            _mostrar_erro(self._erro, "A confirmação não confere com a nova senha.")
            return

        try:
            set_password(username, nova)
            QMessageBox.information(self, "Sucesso", "Senha alterada com sucesso.")
            self.accept()
        except Exception as e:
            log.exception("Falha ao alterar senha")
            _mostrar_erro(self._erro, f"Erro ao alterar senha: {e}")


# ─────────────────────────────────────────────────────────────────────────────
# LOGIN
# ─────────────────────────────────────────────────────────────────────────────

class LoginDialog(QDialog):
    """Modal de login. Retorna o dict do usuário via self.usuario após accept()."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Entrar — PRISMA")
        self.setFixedSize(360, 380)
        self.setModal(True)
        self.usuario: dict | None = None

        layout = QVBoxLayout(self)
        layout.setSpacing(10)
        layout.setContentsMargins(28, 20, 28, 20)

        # Logo
        lbl_logo = QLabel()
        lbl_logo.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        if LOGO_PATH.exists():
            px = QPixmap(str(LOGO_PATH)).scaled(
                100, 100,
                Qt.AspectRatioMode.KeepAspectRatio,
                Qt.TransformationMode.SmoothTransformation,
            )
            lbl_logo.setPixmap(px)
        else:
            lbl_logo.setText("PRISMA")
            lbl_logo.setStyleSheet(
                f"color: {COLORS['ACENTO']}; font-size: 16pt; font-weight: bold;"
                " background: transparent; border: none;"
            )
        layout.addWidget(lbl_logo)

        # Formulário
        form = QFormLayout()
        form.setSpacing(10)
        self._e_user = _campo("Seu username")
        self._e_pwd  = _campo("Sua senha", senha=True)
        form.addRow("Username:", self._e_user)
        form.addRow("Senha:",    self._e_pwd)
        layout.addLayout(form)

        # Link "Esqueci minha senha"
        link = QLabel('<a href="#" style="color:#3498db;">Esqueci minha senha</a>')
        link.setTextFormat(Qt.TextFormat.RichText)
        link.setStyleSheet("background: transparent; border: none;")
        link.setAlignment(Qt.AlignmentFlag.AlignRight)
        link.setOpenExternalLinks(False)
        link.linkActivated.connect(self._recuperar_senha)
        layout.addWidget(link)

        # Erro
        self._erro = _erro_label()
        layout.addWidget(self._erro)

        # Botões
        btns = QHBoxLayout()
        btn_entrar   = QPushButton("Entrar")
        btn_cancelar = QPushButton("Cancelar")
        btn_cancelar.setObjectName("btn_perigo")
        btn_entrar.setDefault(True)
        btn_entrar.clicked.connect(self._entrar)
        btn_cancelar.clicked.connect(self.reject)
        btns.addWidget(btn_entrar)
        btns.addWidget(btn_cancelar)
        layout.addLayout(btns)

        lbl_versao = QLabel(f"Versão {APP_VERSION}")
        lbl_versao.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        lbl_versao.setObjectName("versao_app")
        lbl_versao.setStyleSheet(
            f"color: {COLORS['TEXTO_SEC']}; font-size: 8pt; background: transparent; border: none;"
        )
        layout.addWidget(lbl_versao)

        self._e_user.setFocus()
        # Enter confirma login
        self._e_pwd.returnPressed.connect(self._entrar)
        self._e_user.returnPressed.connect(self._e_pwd.setFocus)

    def _entrar(self) -> None:
        _limpar_erro(self._erro)
        username = self._e_user.text().strip()
        senha    = self._e_pwd.text()
        if not username or not senha:
            _mostrar_erro(self._erro, "Preencha username e senha.")
            return
        try:
            u = authenticate(username, senha)
        except LoginBloqueado as e:
            _mostrar_erro(self._erro, str(e))
            self._e_pwd.clear()
            return
        except Exception as e:
            log.exception("Falha no login")
            _mostrar_erro(self._erro, f"Erro: {e}")
            return
        if u:
            self.usuario = u
            self.accept()
        else:
            _mostrar_erro(self._erro, "Usuário ou senha inválidos.")
            self._e_pwd.clear()
            self._e_pwd.setFocus()

    def _recuperar_senha(self) -> None:
        dlg = RecuperarSenhaDialog(self)
        dlg.exec()


# ─────────────────────────────────────────────────────────────────────────────
# WIZARD PRIMEIRO ADMIN
# ─────────────────────────────────────────────────────────────────────────────

class WizardAdminDialog(QDialog):
    """Cria o primeiro administrador quando não há usuários cadastrados."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Criar Administrador")
        self.setFixedSize(380, 260)
        self.setModal(True)

        layout = QVBoxLayout(self)
        layout.setSpacing(12)
        layout.setContentsMargins(24, 20, 24, 20)

        titulo = QLabel("Criar usuário Administrador")
        titulo.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        titulo.setStyleSheet(
            f"color: {COLORS['ACENTO']}; font-size: 12pt; font-weight: bold;"
            " background: transparent; border: none;"
        )
        layout.addWidget(titulo)

        form = QFormLayout()
        form.setSpacing(10)
        self._e_nome  = _campo("Nome completo")
        self._e_user  = _campo("Username")
        self._e_email = _campo("E-mail")
        self._e_pwd   = _campo("Senha (mín. 6 caracteres)", senha=True)
        form.addRow("Nome:",     self._e_nome)
        form.addRow("Username:", self._e_user)
        form.addRow("E-mail:",   self._e_email)
        form.addRow("Senha:",    self._e_pwd)
        layout.addLayout(form)

        self._erro = _erro_label()
        layout.addWidget(self._erro)

        btn_salvar = QPushButton("Criar administrador")
        btn_salvar.clicked.connect(self._salvar)
        layout.addWidget(btn_salvar)

        self._e_nome.setFocus()

    def _salvar(self) -> None:
        nome  = self._e_nome.text().strip()
        user  = self._e_user.text().strip()
        email = self._e_email.text().strip()
        senha = self._e_pwd.text()

        if not all([nome, user, email, senha]):
            _mostrar_erro(self._erro, "Preencha todos os campos.")
            return
        if len(senha) < 6:
            _mostrar_erro(self._erro, "A senha deve ter pelo menos 6 caracteres.")
            return

        try:
            create_user(
                username=user,
                senha=senha,
                email=email,
                role="admin",
                nome=nome,
            )
            QMessageBox.information(
                self, "Sucesso",
                "Administrador criado com sucesso.\nFaça login em seguida.",
            )
            self.accept()
        except Exception as e:
            _mostrar_erro(self._erro, f"Falha ao criar administrador:\n{e}")


# ─────────────────────────────────────────────────────────────────────────────
# FUNÇÃO DE ENTRADA — usada pelo main.py
# ─────────────────────────────────────────────────────────────────────────────

def exigir_login(parent: QWidget | None = None) -> dict | None:
    """
    1. Se não houver usuários → abre o wizard do 1º admin.
    2. Abre o modal de login.
    Retorna o dict do usuário autenticado ou None se cancelado.
    """
    usuarios = load_users()
    if not usuarios:
        wizard = WizardAdminDialog(parent)
        if wizard.exec() != QDialog.DialogCode.Accepted:
            return None
        usuarios = load_users()
        if not usuarios:
            return None

    dlg = LoginDialog(parent)
    if dlg.exec() == QDialog.DialogCode.Accepted:
        return dlg.usuario
    return None
