"""
ui/pastas.py — Gerador de Pastas em PyQt6
"""
from __future__ import annotations
from PyQt6.QtCore import Qt, pyqtSignal
from PyQt6.QtWidgets import (
    QComboBox, QFileDialog, QFormLayout, QHBoxLayout, QLabel,
    QLineEdit, QMessageBox, QPushButton, QTextEdit, QVBoxLayout, QWidget,
)
from theme import COLORS

import logging
log = logging.getLogger(__name__)

def _btn(texto, perigo=False):
    b = QPushButton(texto); b.setFixedHeight(36); b.setCursor(Qt.CursorShape.PointingHandCursor)
    if perigo: b.setObjectName("btn_perigo")
    return b

def _titulo(texto):
    l = QLabel(texto)
    l.setStyleSheet(f"color:{COLORS['ACENTO']};font-size:13pt;font-weight:bold;background:transparent;border:none;")
    return l

class PastasWidget(QWidget):
    voltar = pyqtSignal()

    def __init__(self, usuario: dict | None = None, parent=None):
        super().__init__(parent)
        self._usuario = usuario or {}
        lay = QVBoxLayout(self); lay.setContentsMargins(40,20,40,20); lay.setSpacing(12)

        hdr = QHBoxLayout(); hdr.addWidget(_titulo("Gerador de Pastas")); hdr.addStretch()
        bv = _btn("← Voltar"); bv.setObjectName("btn_secundario"); bv.clicked.connect(self.voltar)
        hdr.addWidget(bv); lay.addLayout(hdr)

        form = QFormLayout(); form.setSpacing(10)

        # Mês
        self._cb_mes = QComboBox(); self._cb_mes.setMinimumWidth(200)
        self._cb_mes.currentTextChanged.connect(self._atualizar_perfis)
        form.addRow("Mês:", self._cb_mes)

        # Perfil
        self._cb_perfil = QComboBox(); self._cb_perfil.setMinimumWidth(200)
        form.addRow("Perfil:", self._cb_perfil)

        # Pasta base
        row_pasta = QHBoxLayout()
        self._e_pasta = QLineEdit(); self._e_pasta.setReadOnly(True); self._e_pasta.setPlaceholderText("Selecione a pasta base...")
        btn_pasta = _btn("Selecionar...",); btn_pasta.setFixedWidth(110)
        btn_pasta.clicked.connect(self._sel_pasta)
        row_pasta.addWidget(self._e_pasta); row_pasta.addWidget(btn_pasta)
        form.addRow("Pasta base:", row_pasta)

        lay.addLayout(form)

        # Botões
        br = QHBoxLayout()
        self._bex = _btn("Criar Pastas"); self._bex.clicked.connect(self._executar)
        br.addWidget(self._bex); br.addStretch(); lay.addLayout(br)

        # Log
        self._log = QTextEdit(); self._log.setReadOnly(True); self._log.setMaximumHeight(200)
        self._log.setStyleSheet(
            f"background:{COLORS['SURFACE2']};color:{COLORS['TEXTO']};"
            "font-family:Consolas,monospace;font-size:9pt;"
            f"border:1px solid {COLORS['BORDA']};border-radius:5px;")
        lay.addWidget(self._log)

        self._carregar_meses()

    def _carregar_meses(self):
        try:
            from core.controle_logic import carregar_perfis
            from core.livro_fiscal_logic import meses_disponiveis
            self._perfis = carregar_perfis(self._usuario)
            meses = meses_disponiveis(self._perfis)
            self._cb_mes.clear(); self._cb_mes.addItems(meses)
            if meses: self._cb_mes.setCurrentIndex(len(meses)-1)
        except Exception as e:
            self._log.setPlainText(f"Erro ao carregar meses: {e}")
            self._perfis = []

    def _atualizar_perfis(self):
        mes = self._cb_mes.currentText()
        try:
            from core.controle_logic import get_perfis_do_mes
            nomes = ["(Todos)"] + [p.get("nome","") for p in get_perfis_do_mes(self._perfis, mes)]
        except Exception:
            nomes = ["(Todos)"]
        self._cb_perfil.clear(); self._cb_perfil.addItems(nomes)

    def _sel_pasta(self):
        p = QFileDialog.getExistingDirectory(self,"Selecionar pasta base")
        if p: self._e_pasta.setText(p)

    def _executar(self):
        mes    = self._cb_mes.currentText().strip()
        pasta  = self._e_pasta.text().strip()
        perfil = self._cb_perfil.currentText().strip()

        if not mes:   QMessageBox.warning(self,"Aviso","Selecione o mês."); return
        if not pasta: QMessageBox.warning(self,"Aviso","Selecione a pasta base."); return

        perfil_final = None if perfil == "(Todos)" else perfil
        try:
            from core.livro_fiscal_logic import criar_pastas_por_perfil
            criadas = criar_pastas_por_perfil(mes, perfil_final, pasta, usuario=self._usuario)
            self._log.setPlainText(
                f"✅ {len(criadas)} pasta(s) criada(s):\n" +
                "\n".join(criadas[:50]) +
                ("\n..." if len(criadas) > 50 else "")
            )
        except Exception as e:
            log.exception("Erro em %s", __name__)
            QMessageBox.critical(self,"Erro",str(e))
