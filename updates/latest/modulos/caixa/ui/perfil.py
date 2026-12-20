"""
ui/perfil.py
Telas de perfil do usuário em PyQt6:
- EditarPerfilWidget  : editar próprio perfil (nome, email, senha, foto)
- Usuários (admin): tela única do Prisma no núcleo, plataforma/ui/usuarios.py
"""

from __future__ import annotations

import re
from pathlib import Path

from PyQt6.QtCore import Qt, QSize, pyqtSignal
from PyQt6.QtGui import QIcon, QPixmap
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QSizePolicy,
    QSpacerItem,
    QVBoxLayout,
    QWidget,
)

from core.auth import (
    update_user,
)
from theme import COLORS

import logging
log = logging.getLogger(__name__)

ROLES = ["auditor", "gestor", "admin"]


# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _campo(placeholder: str = "", senha: bool = False) -> QLineEdit:
    e = QLineEdit()
    e.setPlaceholderText(placeholder)
    if senha:
        e.setEchoMode(QLineEdit.EchoMode.Password)
    return e


def _btn(texto: str, perigo: bool = False) -> QPushButton:
    b = QPushButton(texto)
    b.setFixedHeight(38)
    if perigo:
        b.setObjectName("btn_perigo")
    return b


def _erro_label() -> QLabel:
    lbl = QLabel("")
    lbl.setStyleSheet(
        f"color: {COLORS['NEGATIVO']}; font-size: 9pt; background: transparent; border: none;"
    )
    lbl.setWordWrap(True)
    lbl.hide()
    return lbl


def _titulo(texto: str) -> QLabel:
    lbl = QLabel(texto)
    lbl.setAlignment(Qt.AlignmentFlag.AlignHCenter)
    lbl.setStyleSheet(
        f"color: {COLORS['ACENTO']}; font-size: 12pt; font-weight: bold;"
        " background: transparent; border: none; padding-bottom: 8px;"
    )
    return lbl


def _pintar_avatar(lbl: QLabel, foto: str | None, size: int, nome: str = "") -> None:
    """Foto redonda (formato único do Prisma) ou as iniciais."""
    from plataforma.foto import qpixmap_circular
    px = qpixmap_circular(foto, size)
    if px is not None:
        lbl.setText("")
        lbl.setPixmap(px)
        lbl.setStyleSheet(f"background: transparent; border: none; border-radius: {size // 2}px;")
    else:
        partes = [p for p in (nome or "").split() if p]
        ini = ((partes[0][0] + partes[-1][0]) if len(partes) > 1 else (partes[0][:2] if partes else "?")).upper()
        lbl.setPixmap(QPixmap())
        lbl.setText(ini)
        lbl.setStyleSheet(
            f"background: {COLORS['CIANO_DIM']}; color: {COLORS['ACENTO']}; border: none;"
            f" border-radius: {size // 2}px; font-size: {max(10, size // 4)}pt; font-weight: 600;")


def _avatar_widget(foto_path: str | None = None, size: int = 80, nome: str = "") -> QLabel:
    lbl = QLabel()
    lbl.setFixedSize(size, size)
    lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
    _pintar_avatar(lbl, foto_path, size, nome)
    return lbl


# ─────────────────────────────────────────────────────────────────────────────
# EDITAR PERFIL
# ─────────────────────────────────────────────────────────────────────────────

class EditarPerfilWidget(QWidget):
    """Permite ao usuário logado editar seu próprio perfil."""

    salvo   = pyqtSignal(dict)   # emite o usuário atualizado
    voltar  = pyqtSignal()

    def __init__(self, usuario: dict, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._usuario   = usuario
        from plataforma.foto import normalizar
        self._foto_path = normalizar(usuario.get("foto")) or ""     # data URI ("" = sem foto)
        self._is_admin  = usuario.get("role") == "admin"

        layout = QVBoxLayout(self)
        layout.setContentsMargins(60, 24, 60, 24)
        layout.setSpacing(12)
        layout.setAlignment(Qt.AlignmentFlag.AlignTop)

        layout.addWidget(_titulo("Editar Perfil"))

        # Avatar
        avatar_row = QHBoxLayout()
        avatar_row.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        self._avatar = _avatar_widget(self._foto_path, 80, usuario.get("nome") or usuario.get("username", ""))
        avatar_row.addWidget(self._avatar)
        layout.addLayout(avatar_row)

        # Formulário
        form = QFormLayout()
        form.setSpacing(10)

        self._e_nome  = _campo("Nome")
        self._e_nome.setText(usuario.get("nome") or "")
        self._e_user  = _campo("Username")
        self._e_user.setText(usuario.get("username") or "")
        self._e_email = _campo("E-mail")
        self._e_email.setText(usuario.get("email") or "")
        self._e_pwd   = _campo("Nova senha (deixe em branco para manter)", senha=True)
        self._e_atual = _campo("Senha atual (só para trocar a senha)", senha=True)

        form.addRow("Nome:",     self._e_nome)
        form.addRow("Username:", self._e_user)
        form.addRow("E-mail:",   self._e_email)
        form.addRow("Senha:",    self._e_pwd)
        form.addRow("Senha atual:", self._e_atual)

        # Role: admin pode alterar o próprio role; demais só visualizam
        if self._is_admin:
            self._cb_role = QComboBox()
            self._cb_role.addItems(ROLES)
            self._cb_role.setCurrentText(usuario.get("role", "auditor"))
            form.addRow("Perfil:", self._cb_role)
        else:
            lbl_role = QLabel(usuario.get("role", "auditor"))
            lbl_role.setStyleSheet("background: transparent; border: none;")
            form.addRow("Perfil:", lbl_role)

        layout.addLayout(form)

        # Foto
        foto_row = QHBoxLayout()
        btn_foto = _btn("Selecionar foto...")
        btn_foto.setFixedWidth(160)
        btn_foto.clicked.connect(self._selecionar_foto)
        foto_row.addWidget(btn_foto)
        btn_remover = _btn("Remover foto")
        btn_remover.setObjectName("btn_secundario")
        btn_remover.setFixedWidth(140)
        btn_remover.clicked.connect(self._remover_foto)
        foto_row.addWidget(btn_remover)
        foto_row.addStretch()
        layout.addLayout(foto_row)

        # Erro
        self._erro = _erro_label()
        layout.addWidget(self._erro)

        # Botões
        btns = QHBoxLayout()
        btn_salvar  = _btn("Salvar")
        btn_voltar  = _btn("Voltar", perigo=True)
        btn_salvar.clicked.connect(self._salvar)
        btn_voltar.clicked.connect(self.voltar)
        btns.addWidget(btn_salvar)
        btns.addWidget(btn_voltar)
        layout.addLayout(btns)

    def _selecionar_foto(self) -> None:
        from plataforma.foto import FILTRO_QT, processar
        path, _ = QFileDialog.getOpenFileName(self, "Selecionar foto", filter=FILTRO_QT)
        if not path:
            return
        try:
            self._foto_path = processar(path)        # a própria imagem vai para o banco (vale em todo PC)
        except Exception as e:
            log.exception("Foto inválida")
            self._mostrar_erro(f"Não foi possível usar essa imagem: {e}")
            return
        _pintar_avatar(self._avatar, self._foto_path, 80)

    def _remover_foto(self) -> None:
        self._foto_path = ""
        _pintar_avatar(self._avatar, None, 80, self._e_nome.text())

    def _salvar(self) -> None:
        self._erro.hide()
        nome      = self._e_nome.text().strip()
        username  = self._e_user.text().strip()
        email     = self._e_email.text().strip()
        senha     = self._e_pwd.text()
        role      = self._cb_role.currentText() if self._is_admin else None

        if not username:
            self._mostrar_erro("Informe o username.")
            return
        if not re.match(r"[^@]+@[^@]+\.[^@]+", email):
            self._mostrar_erro("E-mail inválido.")
            return
        if senha and len(senha) < 6:
            self._mostrar_erro("A senha deve ter pelo menos 6 caracteres.")
            return
        if senha and not self._e_atual.text():
            self._mostrar_erro("Para trocar a senha, informe também a senha atual.")
            return

        try:
            u = update_user(
                orig_username=self._usuario.get("username"),
                new_username=username,
                email=email,
                role=role,
                nome=nome,
                nova_senha=senha or None,
                senha_atual=self._e_atual.text() or None,    # conferida no banco
                foto=self._foto_path,                    # "" remove a foto
            )
            QMessageBox.information(self, "Sucesso", "Perfil atualizado com sucesso.")
            self.salvo.emit(u)
        except Exception as e:
            log.exception("Erro em %s", __name__)
            self._mostrar_erro(str(e))

    def _mostrar_erro(self, msg: str) -> None:
        self._erro.setText(msg)
        self._erro.show()
