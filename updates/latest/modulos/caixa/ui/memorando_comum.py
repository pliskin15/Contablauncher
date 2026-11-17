"""
ui/memorando_comum.py — helpers visuais da Conferência de Caixa
"""
from __future__ import annotations
from PyQt6.QtCore import Qt
from PyQt6.QtGui import QColor
from PyQt6.QtWidgets import (
    QFrame, QHeaderView, QLabel, QLineEdit, QPushButton,
    QTableWidget, QTableWidgetItem, QVBoxLayout,
)
from theme import COLORS

import logging
log = logging.getLogger(__name__)

C = COLORS



# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _fmt(v) -> str:
    try:
        return f"R$ {float(v):,.2f}".replace(",","X").replace(".","," ).replace("X",".")
    except Exception:
        return "R$ 0,00"

def _btn_exec(texto: str = "▶   Executar", largura: int = 130) -> QPushButton:
    b = QPushButton(texto)
    b.setFixedHeight(36)
    b.setFixedWidth(largura)
    b.setCursor(Qt.CursorShape.PointingHandCursor)
    # Usa setObjectName + stylesheet inline para máxima especificidade
    b.setObjectName("btn_exec_verde")
    b.setStyleSheet("""
        QPushButton#btn_exec_verde {
            background-color: #00c97a;
            color: #001a0d;
            font-weight: 700;
            border: none;
            border-radius: 7px;
            font-size: 10pt;
        }
        QPushButton#btn_exec_verde:hover {
            background-color: #00a862;
        }
        QPushButton#btn_exec_verde:disabled {
            background-color: #1e2333;
            color: #3a4460;
        }
    """)
    return b

def _btn_limpar() -> QPushButton:
    b = QPushButton("Limpar")
    b.setFixedHeight(36)
    b.setCursor(Qt.CursorShape.PointingHandCursor)
    b.setStyleSheet(f"""
        QPushButton {{
            background-color: transparent;
            color: {C['NEGATIVO']};
            border: 1px solid {C['NEGATIVO']};
            border-radius: 7px;
            padding: 0px 16px;
            font-size: 10pt;
        }}
        QPushButton:hover {{ background-color: {C['NEGATIVO_BG']}; }}
    """)
    return b

def _btn_sec(texto, largura=None) -> QPushButton:
    b = QPushButton(texto)
    b.setFixedHeight(36)
    b.setCursor(Qt.CursorShape.PointingHandCursor)
    b.setStyleSheet(f"""
        QPushButton {{
            background-color: {C['SURFACE2']};
            color: {C['TEXTO_SEC']};
            border: 1px solid {C['BORDA']};
            border-radius: 7px;
            padding: 0px 16px;
            font-size: 10pt;
        }}
        QPushButton:hover {{ background-color: {C['BORDA']}; color: {C['TEXTO']}; }}
    """)
    if largura: b.setFixedWidth(largura)
    return b

def _campo_ro() -> QLineEdit:
    e = QLineEdit(); e.setReadOnly(True); return e

def _secao(texto: str) -> QLabel:
    lbl = QLabel(texto.upper())
    lbl.setStyleSheet(
        f"color:{C['CIANO']};font-size:7.5pt;font-weight:700;"
        "letter-spacing:2px;background:transparent;border:none;padding:4px 0 2px 0;")
    return lbl

def _linha() -> QFrame:
    f = QFrame(); f.setFixedHeight(1)
    f.setStyleSheet(f"background:{C['BORDA']};border:none;")
    return f

def _tabela(colunas: list[str], modo: str = "primeiro_estica") -> QTableWidget:
    """
    modo='primeiro_estica' : col[0] estica, demais ajustam ao conteúdo
    modo='proporcional'    : todas as colunas dividem o espaço igualmente
    modo='fixo'            : todas ajustam ao conteúdo, sem stretch
    """
    t = QTableWidget(0, len(colunas))
    t.setHorizontalHeaderLabels(colunas)
    t.setAlternatingRowColors(True)
    t.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
    t.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
    t.verticalHeader().setVisible(False)
    t.setShowGrid(True)
    t.setStyleSheet("font-family:Consolas,monospace;font-size:9.5pt;")
    hdr = t.horizontalHeader()
    hdr.setStretchLastSection(False)
    if modo == "proporcional":
        for i in range(len(colunas)):
            hdr.setSectionResizeMode(i, QHeaderView.ResizeMode.Stretch)
    elif modo == "fixo":
        for i in range(len(colunas)):
            hdr.setSectionResizeMode(i, QHeaderView.ResizeMode.ResizeToContents)
    else:  # primeiro_estica
        for i in range(len(colunas)):
            if i == 0:
                hdr.setSectionResizeMode(i, QHeaderView.ResizeMode.Stretch)
            else:
                hdr.setSectionResizeMode(i, QHeaderView.ResizeMode.ResizeToContents)
    return t

def _qcor(c: str, alpha_min: int = 0x26) -> QColor:
    """Cor do tema -> QColor. O tema usa #RRGGBBAA, mas o Qt lê 8 dígitos como #AARRGGBB
    (o vermelho translúcido virava verde-oliva opaco). Também garante tinta mínima legível."""
    if isinstance(c, str) and len(c) == 9 and c.startswith("#"):
        r, g, b, a = (int(c[i:i+2], 16) for i in (1, 3, 5, 7))
        return QColor(r, g, b, max(a, alpha_min))
    return QColor(c)

def _css(c: str) -> str:
    q = _qcor(c)
    return f"rgba({q.red()},{q.green()},{q.blue()},{q.alpha()})"

def _cell(txt, dir=False, bg=None, fg=None, bold=False) -> QTableWidgetItem:
    item = QTableWidgetItem(str(txt))
    flag = Qt.AlignmentFlag.AlignVCenter
    flag |= Qt.AlignmentFlag.AlignRight if dir else Qt.AlignmentFlag.AlignLeft
    item.setTextAlignment(flag)
    if bg: item.setBackground(_qcor(bg))
    if fg: item.setForeground(QColor(fg))
    if bold:
        f = item.font(); f.setBold(True); item.setFont(f)
    return item

def _total_row(tbl, valores, label="TOTAL"):
    r = tbl.rowCount(); tbl.insertRow(r)
    tbl.setItem(r, 0, _cell(label, bold=True, fg=C["CIANO"]))
    for c, v in enumerate(valores, 1):
        tbl.setItem(r, c, _cell(_fmt(v), dir=True, bold=True, fg=C["CIANO"]))
    for c in range(tbl.columnCount()):
        item = tbl.item(r, c)
        if item: item.setBackground(QColor(C["SURFACE2"]))

def _card(titulo: str) -> tuple[QFrame, QVBoxLayout]:
    frame = QFrame()
    frame.setStyleSheet(f"""
        QFrame {{
            background:{C['SURFACE']};
            border:1px solid {C['BORDA']};
            border-radius:10px;
        }}
    """)
    lay = QVBoxLayout(frame)
    lay.setContentsMargins(14,10,14,14); lay.setSpacing(6)
    lay.addWidget(_secao(titulo))
    lay.addWidget(_linha())
    return frame, lay

def _cor_dif(dif: float) -> tuple[str,str]:
    if dif > 1.5:   return C["POSITIVO_BG"], C["POSITIVO"]
    if dif < -1.5:  return C["NEGATIVO_BG"], C["NEGATIVO"]
    return C["NEUTRO_BG"], C["NEUTRO"]

def _tbl_altura(tbl: QTableWidget) -> None:
    """Ajusta a altura da tabela para mostrar todas as linhas sem scroll interno."""
    n = tbl.rowCount()
    h = tbl.horizontalHeader().height()
    for i in range(n):
        h += tbl.rowHeight(i)
    h += 4
    tbl.setMinimumHeight(min(h, 600))
    tbl.setMaximumHeight(min(h, 600))
