"""
ui_qt/perfil.py — perfil do usuário no módulo Contabilidade (PyQt6).

Mesmas regras do perfil antigo (core.auth.atualizar_perfil / alterar_senha): nome obrigatório,
e-mail único, senha atual para trocar a senha (mín. 6). A foto usa o formato único do Prisma
(plataforma/foto.py), então aparece também no Caixa e no seletor.
"""
from __future__ import annotations

import logging

from PyQt6.QtCore import Qt, pyqtSignal
from PyQt6.QtWidgets import (
    QDialog, QFileDialog, QFrame, QHBoxLayout, QLabel, QLineEdit, QMessageBox, QPushButton, QVBoxLayout, QWidget,
)

from core import auth
from plataforma import foto as foto_mod
from plataforma.ui.cards import CardTela
from plataforma.ui.moldura import papel_legivel

log = logging.getLogger(__name__)
SENHA_MIN = 6


def _avatar(foto: str | None, nome: str, tamanho: int) -> QLabel:
    lb = QLabel()
    lb.setFixedSize(tamanho, tamanho)
    lb.setAlignment(Qt.AlignmentFlag.AlignCenter)
    pintar_avatar(lb, foto, nome, tamanho)
    return lb


def pintar_avatar(lb: QLabel, foto: str | None, nome: str, tamanho: int) -> None:
    from plataforma.ui.componentes import iniciais
    from plataforma.ui.estilo import COLORS as C
    px = foto_mod.qpixmap_circular(foto, tamanho)
    if px is not None:
        lb.setText("")
        lb.setPixmap(px)
        lb.setStyleSheet("background: transparent; border: none;")
    else:
        from PyQt6.QtGui import QPixmap
        lb.setPixmap(QPixmap())
        lb.setText(iniciais(nome))
        lb.setStyleSheet(f"background: {C['CIANO_DIM']}; color: {C['ACENTO']}; border: none;"
                         f" border-radius: {tamanho // 2}px; font-size: {max(10, tamanho // 4)}pt; font-weight: 600;")


class _Dialogo(QDialog):
    def __init__(self, titulo: str, parent=None):
        super().__init__(parent)
        self.setWindowTitle(f"{titulo} — Prisma")
        self.setMinimumWidth(440)
        self._lay = QVBoxLayout(self)
        self._lay.setContentsMargins(28, 24, 28, 22)
        self._lay.setSpacing(10)
        t = QLabel(titulo)
        t.setObjectName("tela_titulo")
        self._lay.addWidget(t)
        self.erro = QLabel()
        self.erro.setObjectName("valor_negativo")
        self.erro.setWordWrap(True)
        self.erro.hide()

    def campo(self, rotulo: str, texto: str = "", senha: bool = False) -> QLineEdit:
        lb = QLabel(rotulo)
        lb.setObjectName("label_sec")
        self._lay.addWidget(lb)
        e = QLineEdit(texto)
        if senha:
            e.setEchoMode(QLineEdit.EchoMode.Password)
        e.setMinimumHeight(34)
        self._lay.addWidget(e)
        return e

    def rodape(self, texto_ok: str, ao_ok) -> None:
        self._lay.addWidget(self.erro)
        self._lay.addSpacing(8)
        linha = QHBoxLayout()
        linha.addStretch(1)
        cancelar = QPushButton("Cancelar")
        cancelar.setObjectName("btn_secundario")
        cancelar.clicked.connect(self.reject)
        ok = QPushButton(texto_ok)
        ok.setDefault(True)
        ok.clicked.connect(ao_ok)
        linha.addWidget(cancelar)
        linha.addWidget(ok)
        self._lay.addLayout(linha)

    def mostrar_erro(self, msg: str) -> None:
        self.erro.setText(msg)
        self.erro.show()


class DialogoPerfil(_Dialogo):
    """Nome, e-mail e foto do próprio usuário."""

    def __init__(self, usuario: dict, parent=None):
        super().__init__("Editar perfil", parent)
        self.usuario = usuario
        self.resultado: dict | None = None
        self._foto = foto_mod.normalizar(usuario.get("foto")) or None
        topo = QHBoxLayout()
        topo.setSpacing(16)
        self._av = _avatar(self._foto, usuario.get("nome", ""), 72)
        topo.addWidget(self._av)
        bts = QVBoxLayout()
        escolher = QPushButton("Escolher foto…")
        escolher.setObjectName("btn_secundario")
        escolher.clicked.connect(self._escolher)
        remover = QPushButton("Remover foto")
        remover.setObjectName("btn_flat")
        remover.clicked.connect(self._remover)
        bts.addWidget(escolher)
        bts.addWidget(remover)
        topo.addLayout(bts)
        topo.addStretch(1)
        self._lay.addLayout(topo)
        self._nome = self.campo("Nome", usuario.get("nome") or "")
        self._email = self.campo("E-mail", usuario.get("email") or "")
        self.rodape("Salvar", self._salvar)

    def _escolher(self) -> None:
        caminho, _ = QFileDialog.getOpenFileName(self, "Escolher foto de perfil", filter=foto_mod.FILTRO_QT)
        if not caminho:
            return
        try:
            self._foto = foto_mod.processar(caminho)
        except Exception as e:
            return self.mostrar_erro(f"Não foi possível usar essa imagem: {e}")
        pintar_avatar(self._av, self._foto, self._nome.text(), 72)

    def _remover(self) -> None:
        self._foto = None
        pintar_avatar(self._av, None, self._nome.text(), 72)

    def _salvar(self) -> None:
        try:
            self.resultado = auth.atualizar_perfil(self.usuario["username"], self._nome.text(),
                                                   self._email.text(), self._foto)
        except ValueError as e:
            return self.mostrar_erro(str(e))
        except Exception as e:
            log.exception("Falha ao salvar perfil")
            return self.mostrar_erro(f"Erro ao salvar: {e}")
        self.accept()


class DialogoSenha(_Dialogo):
    def __init__(self, usuario: dict, parent=None):
        super().__init__("Alterar senha", parent)
        self.usuario = usuario
        self._atual = self.campo("Senha atual", senha=True)
        self._nova = self.campo(f"Nova senha (mínimo {SENHA_MIN} caracteres)", senha=True)
        self._rep = self.campo("Confirmar nova senha", senha=True)
        self.rodape("Alterar senha", self._salvar)

    def _salvar(self) -> None:
        nova, rep = self._nova.text(), self._rep.text()
        if len(nova) < SENHA_MIN:
            return self.mostrar_erro(f"A nova senha deve ter pelo menos {SENHA_MIN} caracteres.")
        if nova != rep:
            return self.mostrar_erro("A confirmação não confere com a nova senha.")
        try:
            auth.alterar_senha(self.usuario["username"], self._atual.text(), nova)
        except ValueError as e:
            return self.mostrar_erro(str(e))
        except Exception as e:
            log.exception("Falha ao alterar senha")
            return self.mostrar_erro(f"Erro ao alterar a senha: {e}")
        QMessageBox.information(self, "Alterar senha", "Senha alterada.")
        self.accept()


class TelaPerfil(QWidget):
    voltar = pyqtSignal()
    perfil_salvo = pyqtSignal(dict)
    sair = pyqtSignal()

    def __init__(self, usuario: dict, parent=None):
        super().__init__(parent)
        self.usuario = usuario
        lay = QVBoxLayout(self)
        lay.setContentsMargins(40, 28, 40, 28)
        lay.setSpacing(0)
        t = QLabel("Perfil")
        t.setObjectName("tela_titulo")
        lay.addWidget(t)
        s = QLabel("Seus dados, sua senha e, para administradores, usuários e funções.")
        s.setObjectName("tela_sub")
        lay.addWidget(s)
        lay.addSpacing(20)

        cartao = QFrame()
        cartao.setObjectName("card")
        cartao.setMaximumWidth(760)
        cl = QHBoxLayout(cartao)
        cl.setContentsMargins(20, 18, 20, 18)
        cl.setSpacing(18)
        self._av = _avatar(usuario.get("foto"), usuario.get("nome", ""), 64)
        cl.addWidget(self._av)
        dados = QVBoxLayout()
        dados.setSpacing(2)
        self._nome = QLabel()
        self._nome.setObjectName("modulo_titulo")
        self._email = QLabel()
        self._email.setObjectName("modulo_desc")
        self._papel = QLabel()
        self._papel.setObjectName("badge")
        dados.addWidget(self._nome)
        dados.addWidget(self._email)
        dados.addSpacing(4)
        dados.addWidget(self._papel, 0, Qt.AlignmentFlag.AlignLeft)
        cl.addLayout(dados, 1)
        lay.addWidget(cartao)
        lay.addSpacing(18)

        acoes = QVBoxLayout()
        acoes.setSpacing(10)
        for glifo, titulo, desc, fn, admin in [
            ("", "Editar perfil", "Nome, e-mail e foto (vale para o Prisma todo)", self._editar, False),
            ("", "Alterar senha", "Troque a sua senha de acesso", self._senha, False),
        ]:
            if admin and not self._eh_admin():
                continue
            c = CardTela(glifo, titulo, desc)
            c.setMaximumWidth(760)
            c.clicked.connect(fn)
            acoes.addWidget(c)
        lay.addLayout(acoes)
        lay.addStretch(1)

        rodape = QHBoxLayout()
        bv = QPushButton("Voltar ao início")
        bv.setObjectName("btn_secundario")
        bv.clicked.connect(self.voltar)
        rodape.addWidget(bv)
        rodape.addStretch(1)
        bs = QPushButton("Sair do Prisma")
        bs.setObjectName("btn_perigo")
        bs.clicked.connect(self.sair)
        rodape.addWidget(bs)
        lay.addLayout(rodape)
        self._preencher()

    def _eh_admin(self) -> bool:
        return auth.normalizar_role(self.usuario.get("role")) == "admin"

    def _preencher(self) -> None:
        u = self.usuario
        self._nome.setText(u.get("nome") or u.get("username", ""))
        self._email.setText(u.get("email") or "sem e-mail cadastrado")
        papel = papel_legivel(u.get("role"))
        self._papel.setText(papel)
        self._papel.setVisible(bool(papel))
        pintar_avatar(self._av, u.get("foto"), u.get("nome", ""), 64)

    def _editar(self) -> None:
        d = DialogoPerfil(self.usuario, self)
        if d.exec() == QDialog.DialogCode.Accepted and d.resultado:
            self.usuario = {**self.usuario, **d.resultado}
            self._preencher()
            self.perfil_salvo.emit(self.usuario)

    def _senha(self) -> None:
        DialogoSenha(self.usuario, self).exec()
