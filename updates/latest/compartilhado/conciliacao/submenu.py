"""
compartilhado/conciliacao/submenu.py — escolha da conciliação (Cartões, PIX QR Code, PIX Maquineta).

Mesmo desenho do Caixa e do Contabilidade (cards de plataforma/ui/cards.py). `navegar` emite a rota:
conciliacao_cartoes | conciliacao_pix_qrcode | conciliacao_pix_maquineta | menu (voltar).
"""
from __future__ import annotations

from PyQt6.QtCore import pyqtSignal
from PyQt6.QtWidgets import QLabel, QPushButton, QVBoxLayout, QWidget

from plataforma.ui.cards import CardTela

OPCOES = [
    ("", "Conciliador de Cartões", "Débito e crédito: vendas x movimento Getnet", "conciliacao_cartoes"),
    ("", "Conciliador PIX QR Code", "Vendas PIX QR Code x movimento PIX", "conciliacao_pix_qrcode"),
    ("", "Conciliador PIX Maquineta", "Cupons, notas e recibos x PIX da maquineta e Razão",
     "conciliacao_pix_maquineta"),
]


class SubMenuConciliacao(QWidget):
    navegar = pyqtSignal(str)

    def __init__(self, parent=None, texto_voltar: str = "Voltar ao início"):
        super().__init__(parent)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(40, 28, 40, 24)
        lay.setSpacing(10)
        t = QLabel("Conciliação")
        t.setObjectName("tela_titulo")
        lay.addWidget(t)
        s = QLabel("Escolha o que conciliar.")
        s.setObjectName("tela_sub")
        lay.addWidget(s)
        lay.addSpacing(10)
        self.cards: dict[str, CardTela] = {}
        for glifo, titulo, desc, destino in OPCOES:
            c = CardTela(glifo, titulo, desc)
            c.clicked.connect(lambda d=destino: self.navegar.emit(d))
            self.cards[destino] = c
            lay.addWidget(c)
        lay.addStretch(1)
        bv = QPushButton(texto_voltar)
        bv.setObjectName("btn_secundario")
        bv.setMinimumHeight(36)
        bv.clicked.connect(lambda: self.navegar.emit("menu"))
        lay.addWidget(bv)
