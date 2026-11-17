"""
ui/perfil.py
Telas de perfil do usuário em PyQt6:
- EditarPerfilWidget  : editar próprio perfil (nome, email, senha, foto)
- GerenciarUsuariosWidget : listagem + CRUD de usuários (admin)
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
    create_user,
    find_user,
    load_users,
    save_users,
    set_password,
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

        form.addRow("Nome:",     self._e_nome)
        form.addRow("Username:", self._e_user)
        form.addRow("E-mail:",   self._e_email)
        form.addRow("Senha:",    self._e_pwd)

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

        try:
            u = update_user(
                orig_username=self._usuario.get("username"),
                new_username=username,
                email=email,
                role=role,
                nome=nome,
                nova_senha=senha or None,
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


# ─────────────────────────────────────────────────────────────────────────────
# GERENCIAR USUÁRIOS (ADMIN)
# ─────────────────────────────────────────────────────────────────────────────

class GerenciarUsuariosWidget(QWidget):
    """Listagem + CRUD de usuários — restrito a administradores."""

    voltar = pyqtSignal()

    def __init__(self, usuario_logado: dict, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._usuario_logado = usuario_logado

        layout = QVBoxLayout(self)
        layout.setContentsMargins(24, 16, 24, 16)
        layout.setSpacing(10)

        layout.addWidget(_titulo("Gerenciar Usuários"))

        # Lista
        self._lista = QListWidget()
        self._lista.setAlternatingRowColors(True)
        self._lista.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        layout.addWidget(self._lista)

        # Botões de ação
        btns = QHBoxLayout()
        btns.setSpacing(8)
        for texto, slot in [
            ("Novo",           self._criar),
            ("Editar",         self._editar),
            ("Trocar Senha",   self._trocar_senha),
            ("Ativar/Desativar", self._ativar_desativar),
        ]:
            b = _btn(texto)
            b.clicked.connect(slot)
            btns.addWidget(b)
        layout.addLayout(btns)

        btn_voltar = _btn("Voltar", perigo=True)
        btn_voltar.clicked.connect(self.voltar)
        layout.addWidget(btn_voltar)

        self._refresh()

    # ── Dados ────────────────────────────────────────────────────────────────

    def _refresh(self, selecionar: str | None = None) -> None:
        sel = selecionar or (self._sel_user() or {}).get("username")   # mantém o usuário selecionado
        self._lista.clear()
        for u in load_users():
            status = "ativo" if u.get("ativo", True) else "inativo"
            item = QListWidgetItem(
                f"{u.get('username')}  —  {u.get('nome')}  [{u.get('role')}]  ({status})"
            )
            item.setData(Qt.ItemDataRole.UserRole, u)
            self._lista.addItem(item)
            if sel and u.get("username") == sel:
                self._lista.setCurrentItem(item)

    def _sel_user(self) -> dict | None:
        item = self._lista.currentItem()
        if item:
            return item.data(Qt.ItemDataRole.UserRole)
        return None

    # ── Ações ─────────────────────────────────────────────────────────────────

    def _criar(self) -> None:
        dlg = _FormUsuarioDialog("Novo Usuário", parent=self)
        if dlg.exec():
            d = dlg.dados()
            try:
                create_user(
                    username=d["username"], senha=d["senha"], email=d["email"] or None,
                    role=d["role"], nome=d["nome"] or None,
                )
                self._refresh(selecionar=d["username"].lower())
            except Exception as e:
                log.exception("Erro em %s", __name__)
                QMessageBox.critical(self, "Erro", str(e))

    def _editar(self) -> None:
        u = self._sel_user()
        if not u:
            QMessageBox.warning(self, "Atenção", "Selecione um usuário para editar.")
            return
        dlg = _FormUsuarioDialog("Editar Usuário", usuario=u, parent=self)
        if dlg.exec():
            d = dlg.dados()
            try:
                update_user(
                    orig_username=u["username"], new_username=d["username"], email=d["email"],
                    role=d["role"], nome=d["nome"], nova_senha=d["nova_senha"],
                )
                self._refresh(selecionar=d["username"].lower())
            except Exception as e:
                log.exception("Erro em %s", __name__)
                QMessageBox.critical(self, "Erro", str(e))

    def _trocar_senha(self) -> None:
        u = self._sel_user()
        if not u:
            return
        dlg = _TrocarSenhaDialog(u["username"], parent=self)
        if dlg.exec():
            try:
                set_password(u["username"], dlg.nova_senha)
                QMessageBox.information(self, "Sucesso", "Senha alterada.")
            except Exception as e:
                log.exception("Erro em %s", __name__)
                QMessageBox.critical(self, "Erro", str(e))

    def _ativar_desativar(self) -> None:
        u = self._sel_user()
        if not u:
            return
        if u.get("username") == (self._usuario_logado or {}).get("username") and u.get("ativo", True):
            QMessageBox.warning(self, "Atenção", "Você não pode desativar o próprio usuário.")
            return
        u["ativo"] = not u.get("ativo", True)
        try:
            save_users([u])                  # grava só este usuário (recarregar antes descartava a mudança)
        except Exception as e:
            log.exception("Erro em %s", __name__)
            QMessageBox.critical(self, "Erro", str(e))
        self._refresh()


# ─────────────────────────────────────────────────────────────────────────────
# DIÁLOGOS AUXILIARES
# ─────────────────────────────────────────────────────────────────────────────

class _FormUsuarioDialog:
    """Formulário genérico para criar/editar usuário (usado como QDialog inline)."""

    def __init__(
        self,
        titulo: str,
        usuario: dict | None = None,
        parent: QWidget | None = None,
    ) -> None:
        from PyQt6.QtWidgets import QDialog
        # Usamos QDialog diretamente aqui
        self._dlg = _DialogoForm(titulo, usuario, parent)

    def exec(self) -> bool:
        from PyQt6.QtWidgets import QDialog
        return self._dlg.exec() == QDialog.DialogCode.Accepted

    def dados(self) -> dict:
        return self._dlg.dados()


class _DialogoForm:
    """Formulário de usuário: embrulha um QDialog. (Não herda de QWidget: antes herdava sem chamar
    __init__, e por isso o botão OK nunca executava a validação.)"""

    def __init__(self, titulo: str, usuario: dict | None, parent):
        from PyQt6.QtWidgets import QDialog
        self._q = QDialog(parent)
        self._q.setWindowTitle(titulo)
        self._q.setFixedSize(400, 340)
        self._usuario = usuario or {}

        layout = QVBoxLayout(self._q)
        layout.setSpacing(10)
        layout.setContentsMargins(24, 16, 24, 16)

        form = QFormLayout()
        self._e_user  = _campo("Username")
        self._e_user.setText(self._usuario.get("username", ""))
        self._e_nome  = _campo("Nome")
        self._e_nome.setText(self._usuario.get("nome", ""))
        self._e_email = _campo("E-mail")
        self._e_email.setText(self._usuario.get("email", "") or "")
        self._e_pwd   = _campo("Senha (mín. 6 chars)", senha=True)
        self._cb_role = QComboBox()
        self._cb_role.addItems(ROLES)
        self._cb_role.setCurrentText(self._usuario.get("role", "auditor"))

        form.addRow("Username:", self._e_user)
        form.addRow("Nome:",     self._e_nome)
        form.addRow("E-mail:",   self._e_email)
        form.addRow("Senha:",    self._e_pwd)
        form.addRow("Perfil:",   self._cb_role)
        layout.addLayout(form)

        self._erro = _erro_label()
        layout.addWidget(self._erro)

        btns = QHBoxLayout()
        btn_ok     = _btn("OK")
        btn_fechar = _btn("Cancelar", perigo=True)
        btn_ok.clicked.connect(self._validar)
        btn_fechar.clicked.connect(self._q.reject)
        btns.addWidget(btn_ok)
        btns.addWidget(btn_fechar)
        layout.addLayout(btns)

    def exec(self):
        return self._q.exec()

    def dados(self) -> dict:
        senha = self._e_pwd.text()
        return {
            "username":   self._e_user.text().strip(),
            "nome":       self._e_nome.text().strip(),
            "email":      self._e_email.text().strip(),
            "role":       self._cb_role.currentText(),
            "nova_senha": senha if senha else None,
            "senha":      senha,
        }

    def _validar(self) -> None:
        from PyQt6.QtWidgets import QDialog
        d = self.dados()
        if not d["username"] or not d["email"]:
            self._erro.setText("Username e e-mail são obrigatórios.")
            self._erro.show()
            return
        if not re.match(r"[^@]+@[^@]+\.[^@]+", d["email"]):
            self._erro.setText("E-mail inválido.")
            self._erro.show()
            return
        if not self._usuario and not d["senha"]:
            self._erro.setText("Informe uma senha (mínimo 6 caracteres).")
            self._erro.show()
            return
        if d["senha"] and len(d["senha"]) < 6:
            self._erro.setText("Senha deve ter pelo menos 6 caracteres.")
            self._erro.show()
            return
        self._q.accept()


class _TrocarSenhaDialog:
    def __init__(self, username: str, parent):
        from PyQt6.QtWidgets import QDialog, QDialogButtonBox
        self._dlg = QDialog(parent)
        self._dlg.setWindowTitle(f"Trocar senha — {username}")
        self._dlg.setFixedSize(320, 160)
        self.nova_senha = ""

        layout = QVBoxLayout(self._dlg)
        layout.setContentsMargins(20, 16, 20, 16)
        layout.setSpacing(10)

        form = QFormLayout()
        self._e_pwd = _campo("Nova senha", senha=True)
        form.addRow("Nova senha:", self._e_pwd)
        layout.addLayout(form)

        btns = QHBoxLayout()
        btn_ok  = _btn("Salvar")
        btn_can = _btn("Cancelar", perigo=True)
        btn_ok.clicked.connect(self._confirmar)
        btn_can.clicked.connect(self._dlg.reject)
        btns.addWidget(btn_ok)
        btns.addWidget(btn_can)
        layout.addLayout(btns)

    def exec(self):
        from PyQt6.QtWidgets import QDialog
        return self._dlg.exec() == QDialog.DialogCode.Accepted

    def _confirmar(self) -> None:
        self.nova_senha = self._e_pwd.text()
        if len(self.nova_senha) < 6:
            QMessageBox.warning(self._dlg, "Atenção", "Senha deve ter pelo menos 6 caracteres.")
            return
        self._dlg.accept()
