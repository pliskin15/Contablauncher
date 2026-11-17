"""
ui_qt/comum.py — peças repetidas das telas novas do Contabilidade (PyQt6).

    Tarefa       — roda uma função em segundo plano (pronto / falhou)
    Indicador    — número grande com rótulo (KPI do Prisma); 'ruim' pinta de vermelho
    cabecalho    — título, subtítulo e o botão Voltar à direita
    brl          — 1234.5 → "R$ 1.234,50" (sem "R$ -0,00")
    abrir_no_windows — abre arquivo/pasta no programa padrão, avisando se falhar
"""
from __future__ import annotations

import logging
import os
from typing import Callable

from PyQt6.QtCore import Qt, QThread, pyqtSignal
from PyQt6.QtWidgets import QFrame, QHBoxLayout, QLabel, QMessageBox, QVBoxLayout, QWidget

from compartilhado.conciliacao.tela_comum import _btn

log = logging.getLogger(__name__)
DIREITA = Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter


class Tarefa(QThread):
    pronto = pyqtSignal(object)
    falhou = pyqtSignal(str)

    def __init__(self, fn: Callable[[], object], parent=None):
        super().__init__(parent)
        self._fn = fn

    def run(self) -> None:
        try:
            self.pronto.emit(self._fn())
        except Exception as e:                      # noqa: BLE001 — a mensagem vai para o usuário
            log.warning("Falha em segundo plano", exc_info=True)
            self.falhou.emit(str(e))


class Indicador(QFrame):
    def __init__(self, rotulo: str, dica: str = "", grande: bool = False, parent=None):
        super().__init__(parent)
        self.setObjectName("kpi")
        self.setToolTip(dica)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 10, 16, 10)
        lay.setSpacing(2)
        self.rotulo = QLabel(rotulo)
        self.rotulo.setObjectName("kpi_rotulo")
        self.valor = QLabel("—")
        self.valor.setObjectName("kpi_valor")
        if not grande:
            self.valor.setStyleSheet("font-size: 14pt;")
        lay.addWidget(self.rotulo)
        lay.addWidget(self.valor)

    def definir(self, texto, ruim: bool = False, rotulo: str | None = None) -> None:
        if rotulo:
            self.rotulo.setText(rotulo)
        self.valor.setText(str(texto))
        self.valor.setProperty("status", "ruim" if ruim else "ok")
        self.valor.style().unpolish(self.valor)
        self.valor.style().polish(self.valor)


def cabecalho(titulo: str, subtitulo: str, ao_voltar) -> QHBoxLayout:
    topo = QHBoxLayout()
    tt = QVBoxLayout()
    tt.setSpacing(2)
    t = QLabel(titulo)
    t.setObjectName("tela_titulo")
    s = QLabel(subtitulo)
    s.setObjectName("tela_sub")
    tt.addWidget(t)
    tt.addWidget(s)
    topo.addLayout(tt)
    topo.addStretch(1)
    b = _btn("Voltar", largura=90)
    b.setObjectName("btn_secundario")
    b.setToolTip("Voltar ao início")
    b.clicked.connect(ao_voltar)
    topo.addWidget(b, 0, Qt.AlignmentFlag.AlignTop)
    return topo


def rotulo(txt: str) -> QLabel:
    lb = QLabel(txt)
    lb.setObjectName("label_sec")
    return lb


def texto_mudo(txt: str = "", centro: bool = False) -> QLabel:
    lb = QLabel(txt)
    lb.setObjectName("tela_sub")
    lb.setWordWrap(True)
    if centro:
        lb.setAlignment(Qt.AlignmentFlag.AlignCenter)
    return lb


def brl(v) -> str:
    if v is None:
        return "—"
    try:
        v = round(float(v), 2) + 0.0
    except (TypeError, ValueError):
        return "—"
    if v != v:                                       # NaN (célula vazia no pandas)
        return "—"
    return "R$ " + f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def abrir_no_windows(parent: QWidget, caminho: str, titulo: str) -> None:
    try:
        os.startfile(caminho)                        # Windows
    except (AttributeError, OSError) as e:
        QMessageBox.warning(parent, titulo, f"Não foi possível abrir:\n{e}")
