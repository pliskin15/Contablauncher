"""
ui/workspace.py — Espaço de trabalho de uma guia.

Cada guia da janela principal tem o seu próprio Workspace: um QStackedWidget
com as telas criadas sob demanda (menu, módulos, perfil...). Assim duas guias
podem ter o mesmo módulo aberto ao mesmo tempo, cada uma com o seu estado.
"""
from __future__ import annotations

from typing import Callable

from PyQt6.QtCore import pyqtSignal
from PyQt6.QtWidgets import QStackedWidget, QVBoxLayout, QWidget

# Rotas que compartilham a mesma tela (mesma instância dentro da guia)
ALIAS_ROTAS = {
    "livro_fiscal_relatorios":     "livro_fiscal_view",
    "livro_fiscal_contabilidade":  "livro_fiscal_view",
    "conciliacao_cartoes":         "conciliacao",
    "conciliacao_pix_qrcode":      "conciliacao",
    "conciliacao_pix_maquineta":   "conciliacao",
}

# "Voltar" de telas que não voltam ao menu
VOLTAR_PARA = {
    "editar_perfil":      "perfil",
}


class Workspace(QWidget):
    titulo_mudou = pyqtSignal(str)

    def __init__(self, criar_tela: Callable[[str, "Workspace"], QWidget | None],
                 titulo_de: Callable[[str], str], parent=None):
        super().__init__(parent)
        self._criar_tela = criar_tela
        self._titulo_de  = titulo_de
        self._telas: dict[str, QWidget] = {}
        self.rota = "menu"

        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        self._stack = QStackedWidget()
        lay.addWidget(self._stack)
        self.mostrar("menu")

    def mostrar(self, rota: str) -> None:
        chave = ALIAS_ROTAS.get(rota, rota)
        tela = self._telas.get(chave)
        if tela is None:
            tela = self._criar_tela(chave, self)
            if tela is None:
                return
            self._telas[chave] = tela
            self._stack.addWidget(tela)
            if hasattr(tela, "navegar"):
                tela.navegar.connect(self.mostrar)
            if hasattr(tela, "voltar"):
                destino = VOLTAR_PARA.get(chave, "menu")
                tela.voltar.connect(lambda d=destino: self.mostrar(d))
        self._stack.setCurrentWidget(tela)
        if hasattr(tela, "abrir_rota"):          # telas com submenu próprio (ex.: Conciliação)
            tela.abrir_rota(rota)
        self.rota = rota
        self.titulo_mudou.emit(self._titulo_de(rota))
