"""
ui/conciliacao_comum.py — paleta, delegate e helpers de widget das conciliações
"""
from __future__ import annotations


from PyQt6.QtCore import Qt, QRect
from PyQt6.QtGui import QColor, QBrush
from PyQt6.QtWidgets import (
    QFrame, QHBoxLayout, QHeaderView, QLabel, QLineEdit, QPushButton, QStyledItemDelegate,
    QTableWidget, QTableWidgetItem, QAbstractItemView,
)
from plataforma.ui.estilo import COLORS

import logging
log = logging.getLogger(__name__)



# ─────────────────────────────────────────────────────────────────────────────
# PALETA E STATUS
# ─────────────────────────────────────────────────────────────────────────────
def _mistura(frente: str, fundo: str, alfa: float) -> str:
    f = [int(frente.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(fundo.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    return "#" + "".join(f"{round(x * alfa + y * (1 - alfa)):02x}" for x, y in zip(f, b))


class _CoresStatus(dict):
    """Cores de cada status calculadas na hora, pelo tema atual (claro/escuro) do Prisma."""

    _CHAVES = {"conciliado": "POSITIVO", "parcial": "ALERTA", "pendente": "NEGATIVO", "ignorado": "TEXTO_DES",
               "outra_conta": "NEUTRO"}   # outra_conta: achado em outra conta (GOODCARD → 2157)

    def _calc(self, status):
        base = self._CHAVES.get(status)
        if base is None:
            return None
        cor, fundo = COLORS[base], COLORS["SURFACE"]
        return {"bg": _mistura(cor, fundo, 0.08), "bg_sel": _mistura(cor, fundo, 0.20),
                "fg": cor, "faixa": cor}

    def __getitem__(self, status):
        v = self._calc(status)
        if v is None:
            raise KeyError(status)
        return v

    def get(self, status, padrao=None):
        v = self._calc(status)
        return padrao if v is None else v

    def __contains__(self, status):
        return status in self._CHAVES


STATUS_CORES = _CoresStatus()
STATUS_LABEL = {
    "conciliado": "✓ Conciliado",
    "parcial":    "◐ Parcial",
    "pendente":   "✗ Pendente",
    "ignorado":   "⊘ Ignorado",
}
STATUS_ROLE      = Qt.ItemDataRole.UserRole + 1
ROW_INDEX_ROLE   = Qt.ItemDataRole.UserRole + 2   # índice original no DataFrame
PAR_ID_ROLE      = Qt.ItemDataRole.UserRole + 3   # par manual
TABELA_ROLE      = Qt.ItemDataRole.UserRole + 4   # "venda" ou "banco"


# ─────────────────────────────────────────────────────────────────────────────
# DELEGATE — pinta fundo + faixa lateral por status
# ─────────────────────────────────────────────────────────────────────────────
class StatusRowDelegate(QStyledItemDelegate):
    FAIXA_W = 3

    def paint(self, painter, option, index):
        status = index.data(STATUS_ROLE) or "pendente"
        cores  = STATUS_CORES.get(status, STATUS_CORES["pendente"])
        sel    = bool(option.state & self.QStyle_State_Selected())

        painter.save()
        bg = cores["bg_sel"] if sel else cores["bg"]
        painter.fillRect(option.rect, QColor(bg))
        if index.column() == 0:                      # faixa de status só no início da linha
            faixa = QRect(option.rect.left(), option.rect.top(),
                          self.FAIXA_W, option.rect.height())
            painter.fillRect(faixa, QColor(cores["faixa"]))
        painter.restore()

        super().paint(painter, option, index)

    @staticmethod
    def QStyle_State_Selected():
        from PyQt6.QtWidgets import QStyle
        return QStyle.StateFlag.State_Selected


# ─────────────────────────────────────────────────────────────────────────────
# HELPERS DE WIDGET
# ─────────────────────────────────────────────────────────────────────────────
def _btn(texto, perigo=False, largura=None, icon_txt=None):
    b = QPushButton(texto)
    b.setFixedHeight(36)
    if perigo:
        b.setObjectName("btn_perigo")
    if largura:
        b.setMinimumWidth(largura)
    b.setCursor(Qt.CursorShape.PointingHandCursor)
    return b


def _campo(placeholder=""):
    e = QLineEdit()
    e.setReadOnly(True)
    e.setPlaceholderText(placeholder)
    e.setFixedHeight(34)
    return e


def _separador():
    line = QFrame()
    line.setFrameShape(QFrame.Shape.HLine)
    return line


def _tabela(colunas, multisel=False):
    t = QTableWidget(0, len(colunas))
    t.setHorizontalHeaderLabels(colunas)
    t.setAlternatingRowColors(False)
    t.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
    if multisel:
        t.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
    else:
        t.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
    t.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
    t.verticalHeader().setVisible(False)
    t.horizontalHeader().setStretchLastSection(False)
    t.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
    t.horizontalHeader().setDefaultSectionSize(100)
    t.setShowGrid(False)
    t.setWordWrap(False)
    t.verticalHeader().setDefaultSectionSize(30)
    t.horizontalHeader().setDefaultAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
    delegate = StatusRowDelegate(t)
    t.setItemDelegate(delegate)
    t._status_delegate = delegate
    return t


def _ajustar_colunas(tabela, largura_max=240, largura_min=60):
    """Redimensiona as colunas ao conteúdo (com teto, para 'Descrição' não tomar a tela toda).
    A tabela ocupa a largura do painel: a última coluna estica para preencher; se as colunas
    passarem da largura disponível, a rolagem horizontal da própria tabela assume."""
    tabela.resizeColumnsToContents()
    for c in range(tabela.columnCount()):
        w = tabela.columnWidth(c) + 16
        tabela.setColumnWidth(c, max(largura_min, min(w, largura_max)))
    tabela.horizontalHeader().setStretchLastSection(True)


def _centralizado(widget):
    """Põe o widget num QHBoxLayout ocupando toda a largura (antes ficava compacto no centro)."""
    lay = QHBoxLayout()
    lay.setContentsMargins(0, 0, 0, 0)
    lay.addWidget(widget, 1)
    return lay


def _cell(txt, status=None, negrito=False, alinhamento=None):
    item = QTableWidgetItem(str(txt))
    align = alinhamento or Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft
    item.setTextAlignment(align)
    cores = STATUS_CORES.get(status)
    if cores:
        item.setData(STATUS_ROLE, status)
        if negrito:                                  # a coluna Status leva a cor; o resto, texto normal
            item.setForeground(QBrush(QColor(cores["fg"])))
            f = item.font()
            f.setBold(True)
            item.setFont(f)
    return item


def _fmt(v):
    try:
        return f"R$ {float(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return "R$ 0,00"


def _status_label(s):
    return STATUS_LABEL.get(s, s or "")


def _label_secao(txt):
    lbl = QLabel(txt)
    lbl.setObjectName("grupo_titulo")
    return lbl


def _badge(texto, tipo="neutro", _cor_bg=None):
    """Etiqueta de contagem. tipo: ok | ruim | neutro (cores do tema; os 2 últimos argumentos
    antigos — cores fixas — são aceitos e ignorados)."""
    lbl = QLabel(texto)
    if tipo not in ("ok", "ruim", "neutro"):
        tipo = "neutro"
    lbl.setObjectName(f"chip_{tipo}")
    lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
    return lbl
