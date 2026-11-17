"""
ui/conciliacao.py
Conciliações em PyQt6 — Cartões, PIX QR Code, PIX Maquineta (widget raiz com stack de telas).
"""
from __future__ import annotations


from PyQt6.QtCore import pyqtSignal
from PyQt6.QtWidgets import (
    QStackedWidget, QVBoxLayout, QWidget,
)

import logging
log = logging.getLogger(__name__)
from compartilhado.conciliacao.telas import ConciliacaoCartoesWidget, ConciliacaoPixMaquinetaWidget, ConciliacaoPixQRCodeWidget


# ─────────────────────────────────────────────────────────────────────────────
# WIDGET RAIZ — gerencia o stack de telas
# ─────────────────────────────────────────────────────────────────────────────
class ConciliacaoWidget(QWidget):
    voltar = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        self._stack = QStackedWidget()
        layout.addWidget(self._stack)

        from compartilhado.conciliacao.submenu import SubMenuConciliacao
        self._submenu  = SubMenuConciliacao()
        self._cartoes  = ConciliacaoCartoesWidget()
        self._pix_qr   = ConciliacaoPixQRCodeWidget()
        self._pix_maq  = ConciliacaoPixMaquinetaWidget()

        for w in [self._submenu, self._cartoes, self._pix_qr, self._pix_maq]:
            self._stack.addWidget(w)

        self._submenu.navegar.connect(self._nav)
        for w in [self._cartoes, self._pix_qr, self._pix_maq]:
            w.voltar.connect(lambda: self._stack.setCurrentIndex(0))

        self._stack.setCurrentIndex(0)

    def _nav(self, destino):
        mapa = {
            "conciliacao_cartoes":       1,
            "conciliacao_pix_qrcode":    2,
            "conciliacao_pix_maquineta": 3,
            "menu": -1,
        }
        idx = mapa.get(destino, 0)
        if idx == -1:
            self.voltar.emit()
        else:
            self._stack.setCurrentIndex(idx)

    def abrir_rota(self, rota: str) -> None:
        """Chamado pelo Workspace: abre direto o conciliador da rota (ou o submenu)."""
        if rota != "menu":
            self._nav(rota)
