"""
ui/memorando.py — Conferência de Caixa em PyQt6 (widget raiz)
"""
from __future__ import annotations
from PyQt6.QtCore import pyqtSignal
from PyQt6.QtWidgets import (
    QHBoxLayout, QLabel, QTabWidget, QVBoxLayout, QWidget,
)
from theme import COLORS

import logging
log = logging.getLogger(__name__)

C = COLORS
from ui.memorando_abas import AbaContabilidade, AbaDinheiroRemetido, AbaGoodCard, AbaMemoranado
from ui.memorando_comum import _btn_sec
from ui.memorando_recibos import AbaRecibos


# ─────────────────────────────────────────────────────────────────────────────
# WIDGET RAIZ
# ─────────────────────────────────────────────────────────────────────────────

class MemorandoWidget(QWidget):
    voltar = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        root = QVBoxLayout(self); root.setContentsMargins(0,0,0,0); root.setSpacing(0)

        # Header
        hdr = QWidget(); hdr.setFixedHeight(48)
        hdr.setStyleSheet(f"background:{C['SURFACE']};border-bottom:1px solid {C['BORDA']};")
        hl = QHBoxLayout(hdr); hl.setContentsMargins(16,0,12,0)
        lbl = QLabel("Conferência de Caixa")
        lbl.setStyleSheet(
            f"color:{C['TEXTO']};font-size:12pt;font-weight:700;background:transparent;border:none;")
        bv = _btn_sec("← Voltar", largura=90); bv.clicked.connect(self.voltar)
        hl.addWidget(lbl); hl.addStretch(); hl.addWidget(bv)
        root.addWidget(hdr)

        # Tabs
        self._tabs = QTabWidget(); self._tabs.setDocumentMode(True)
        self._aba_memo  = AbaMemoranado()
        self._aba_cont  = AbaContabilidade()
        self._aba_rem   = AbaDinheiroRemetido()
        self._aba_memo.memo_state_atualizado.connect(self._aba_cont.set_memo)
        self._tabs.addTab(self._aba_memo,  "🧾  Memorando")
        self._tabs.addTab(self._aba_cont,  "🔢  Contabilidade")
        self._tabs.addTab(self._aba_rem,   "💸  Dinheiro Remetido")
        self._tabs.addTab(AbaGoodCard(get_razao=lambda: self._aba_cont._e.text()), "💳  GoodCard")
        self._tabs.addTab(AbaRecibos(), "🧾  Recibos")
        root.addWidget(self._tabs)

        self._aba_memo.memo_state_atualizado.connect(lambda s: setattr(self,"memo_state",s))
        self.memo_state: dict = {}
