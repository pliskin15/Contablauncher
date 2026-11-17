"""
ui/analise_comum.py — cores, constantes e helpers visuais da Análise Mensal
"""
from __future__ import annotations

from PyQt6.QtCore import Qt
from PyQt6.QtGui import QWheelEvent
from PyQt6.QtWidgets import (
    QApplication, QFrame, QLabel, QPushButton, QScrollArea, QTableWidget, QVBoxLayout,
)

from theme import COLORS

C = COLORS

# matplotlib embedado
import matplotlib
matplotlib.use("QtAgg")
from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas

import logging
log = logging.getLogger(__name__)



BG    = "#0f1117"
FG    = "#dde3f0"
GRID  = "#2a3050"
AZUL  = "#4f7cff"
CIANO = "#00d4ff"

CORES_STACKED = ["#4f7cff","#ffb830","#00c97a","#ff4d6a"]

# (chave em agregar(), título, cor) — cards de prazo
CARDS_PRAZO = [
    ("sem_pend_dentro", "Finalizados — dentro do prazo",       "#00c97a"),
    ("com_pend_dentro", "Com pendência — dentro do prazo",     "#4f7cff"),
    ("com_pend_fora",   "Com pendência — fora do prazo",       "#ff4d6a"),
    ("sem_pend_fora",   "Finalizados — fora do prazo",         "#ffb830"),
]

CORES_NIVEL_PEND = {
    1: "#ff4d6a",   # crítico
    2: "#ffb830",   # moderado
    3: "#4f7cff",   # baixo
}

# ─────────────────────────────────────────────────────────────────────────────
# HELPERS VISUAIS
# ─────────────────────────────────────────────────────────────────────────────

def _btn(texto, cor=None, perigo=False, largura=None):
    b = QPushButton(texto); b.setFixedHeight(34)
    b.setCursor(Qt.CursorShape.PointingHandCursor)
    if perigo: b.setObjectName("btn_perigo")
    if largura: b.setFixedWidth(largura)
    if cor:
        b.setStyleSheet(
            f"QPushButton{{background:{cor};color:#fff;border:none;border-radius:6px;font-weight:600;padding:0 14px;}}"
            f"QPushButton:hover{{background:{cor}cc;}}")
    return b

def _label_sec(texto):
    l = QLabel(texto.upper())
    l.setStyleSheet(f"color:{C['CIANO']};font-size:7.5pt;font-weight:700;letter-spacing:2px;background:transparent;border:none;")
    return l

def _kpi_card(titulo, valor, cor=None) -> QFrame:
    f = QFrame()
    f.setStyleSheet(f"QFrame{{background:{C['SURFACE']};border:1px solid {C['BORDA']};border-radius:8px;}}")
    lay = QVBoxLayout(f); lay.setContentsMargins(14,10,14,10); lay.setSpacing(2)
    lt = QLabel(titulo); lt.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:8pt;background:transparent;border:none;")
    lv = QLabel(str(valor))
    lv.setStyleSheet(f"color:{cor or C['TEXTO']};font-size:14pt;font-weight:700;font-family:Consolas,monospace;background:transparent;border:none;")
    lay.addWidget(lt); lay.addWidget(lv)
    return f

def _aplicar_tema_fig(fig):
    fig.patch.set_facecolor(BG)
    for ax in fig.get_axes():
        ax.set_facecolor(BG)
        ax.title.set_color(FG)
        ax.xaxis.label.set_color(FG); ax.yaxis.label.set_color(FG)
        ax.tick_params(colors=FG)
        for spine in ax.spines.values(): spine.set_color(GRID)
        ax.grid(True, color=GRID, alpha=0.5, linewidth=0.6)
        leg = ax.get_legend()
        if leg:
            leg.get_frame().set_facecolor(BG); leg.get_frame().set_edgecolor(GRID)
            for txt in leg.get_texts(): txt.set_color(FG)
            if leg.get_title(): leg.get_title().set_color(FG)

def _pagina_rolavel(widget):
    """QScrollArea (a "página") que contém o widget, ou None."""
    p = widget.parentWidget()
    while p is not None:
        if isinstance(p, QScrollArea):
            return p
        p = p.parentWidget()
    return None


def _repassar_roda(widget, e) -> bool:
    """Entrega a roda do mouse à página (QScrollArea) que contém o widget. False se não houver."""
    pagina = _pagina_rolavel(widget)
    if pagina is None:
        return False
    copia = QWheelEvent(e.position(), e.globalPosition(), e.pixelDelta(), e.angleDelta(),
                        e.buttons(), e.modifiers(), e.phase(), e.inverted())
    QApplication.sendEvent(pagina.viewport(), copia)
    e.accept()
    return True


class CanvasRolavel(FigureCanvas):
    """Gráfico que NÃO engole a roda do mouse: o matplotlib trata o evento como "scroll" do
    gráfico e o aceita, e a página (QScrollArea) em volta nunca rola enquanto o mouse está
    sobre ele. Aqui a roda é entregue à página."""

    def wheelEvent(self, e):
        if not _repassar_roda(self, e):
            e.ignore()


def _canvas(fig) -> FigureCanvas:
    _aplicar_tema_fig(fig)
    fig.tight_layout()
    c = CanvasRolavel(fig)
    c.setStyleSheet("background:transparent;border:none;")
    return c


class _TabelaEncadeada(QTableWidget):
    """QTableWidget dentro de uma página rolável.

    - Sem rolagem própria (cabe inteira): a roda "passa a vez" para a página; sem isso a tabela
      engole o evento e a página trava enquanto o mouse está sobre ela.
    - Com rolagem própria: a roda fica NA tabela, inclusive quando ela chega ao topo ou ao fim.
      Por padrão o Qt repassaria o excedente ao pai e a página começaria a rolar no meio da
      leitura; aqui o evento é consumido. Para sair, basta tirar o mouse de cima da tabela."""

    def _pagina(self):
        return _pagina_rolavel(self)

    def wheelEvent(self, e):
        if self.verticalScrollBar().maximum() == 0 and _repassar_roda(self, e):
            return
        super().wheelEvent(e)
        e.accept()                       # consome mesmo no topo/fim (o Qt ignoraria e o pai rolaria)
