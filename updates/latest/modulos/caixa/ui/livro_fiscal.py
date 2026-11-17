"""
ui/livro_fiscal.py
Telas do Livro Fiscal em PyQt6:
- Análise Contábil (Razão Modelo I)
- Comparador Livro Fiscal × Contabilidade
"""
from __future__ import annotations
from PyQt6.QtCore import Qt, QThread, pyqtSignal
from PyQt6.QtWidgets import (
    QFileDialog, QHBoxLayout, QLabel, QLineEdit, QMessageBox,
    QProgressBar, QPushButton, QStackedWidget, QTextEdit, QVBoxLayout, QWidget,
)
from ui.workers_base import WorkerCancelavel
from theme import COLORS

from core.validacao import TIPOS_EXCEL, TIPOS_PDF, validar_entradas
import logging
log = logging.getLogger(__name__)

def _btn(texto, perigo=False, largura=None):
    b = QPushButton(texto); b.setFixedHeight(36); b.setCursor(Qt.CursorShape.PointingHandCursor)
    if perigo: b.setObjectName("btn_perigo")
    if largura: b.setFixedWidth(largura)
    return b

def _campo():
    e = QLineEdit(); e.setReadOnly(True); return e

def _saida():
    t = QTextEdit(); t.setReadOnly(True)
    t.setStyleSheet(
        f"background:{COLORS['SURFACE2']};color:{COLORS['TEXTO']};"
        "font-family:Consolas,monospace;font-size:10pt;"
        f"border:1px solid {COLORS['BORDA']};border-radius:5px;")
    return t

def _sel_pdf(parent, entry):
    p,_ = QFileDialog.getOpenFileName(parent,"PDF",filter="PDF (*.pdf)")
    if p: entry.setText(p)

def _sel_xlsx(parent, entry):
    p,_ = QFileDialog.getOpenFileName(parent,"Excel",filter="Excel (*.xlsx *.xls)")
    if p: entry.setText(p)

def _titulo(texto):
    l = QLabel(texto)
    l.setStyleSheet(f"color:{COLORS['ACENTO']};font-size:13pt;font-weight:bold;background:transparent;border:none;")
    return l

# ── Workers ────────────────────────────────────────────────────────────────

class ContabilWorker(QThread):
    concluido = pyqtSignal(str)
    erro      = pyqtSignal(str)
    def __init__(self, caminho): super().__init__(); self._c = caminho
    def run(self):
        try:
            from core.livro_fiscal_logic import analisar_contabil
            self.concluido.emit(analisar_contabil(self._c))
        except Exception as e:
            log.exception("Erro em %s", __name__)
            self.erro.emit(str(e))

class ComparadorWorker(WorkerCancelavel):
    concluido = pyqtSignal(str)
    def __init__(self, pdf, xlsx): super().__init__(); self._pdf=pdf; self._xlsx=xlsx
    def executar(self):
        from core.livro_fiscal_logic import comparar_livro_contabilidade
        self.concluido.emit(comparar_livro_contabilidade(self._pdf, self._xlsx))

# ── Aba Análise Contábil ───────────────────────────────────────────────────

class AbaContabilidade(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent); self._w = None
        lay = QVBoxLayout(self); lay.setContentsMargins(10,10,10,10); lay.setSpacing(8)
        row = QHBoxLayout(); self._e = _campo()
        btn = _btn("Selecionar...",largura=110); btn.clicked.connect(lambda: _sel_xlsx(self, self._e))
        row.addWidget(QLabel("Razão Modelo I:")); row.addWidget(self._e); row.addWidget(btn)
        lay.addLayout(row)
        br = QHBoxLayout()
        self._bex = _btn("Executar"); self._blp = _btn("Limpar",True)
        self._bex.clicked.connect(self._exec); br.addWidget(self._bex); br.addWidget(self._blp)
        self._pb = QProgressBar(); self._pb.setRange(0,0); self._pb.hide()
        br.addWidget(self._pb); br.addStretch(); lay.addLayout(br)
        self._saida = _saida(); lay.addWidget(self._saida)
        self._blp.clicked.connect(self._saida.clear)
    def _exec(self):
        c = self._e.text().strip()
        if not c: QMessageBox.warning(self,"Aviso","Selecione o arquivo Excel."); return
        msg = validar_entradas((c, "Razão Modelo I", TIPOS_EXCEL))
        if msg: QMessageBox.warning(self,"Arquivo inválido",msg); return
        self._bex.setEnabled(False); self._pb.show(); self._saida.clear()
        self._w = ContabilWorker(c)
        self._w.concluido.connect(self._ok); self._w.erro.connect(self._err); self._w.start()
    def _ok(self, txt):
        self._pb.hide(); self._bex.setEnabled(True); self._saida.setPlainText(txt)
    def _err(self, msg):
        self._pb.hide(); self._bex.setEnabled(True); QMessageBox.critical(self,"Erro",msg)

# ── Aba Comparador ─────────────────────────────────────────────────────────

class AbaComparador(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent); self._w = None
        lay = QVBoxLayout(self); lay.setContentsMargins(10,10,10,10); lay.setSpacing(8)
        for label, attr, pdf in [
            ("Livro Fiscal (PDF):","_e_pdf",True),
            ("Contabilidade (Excel):","_e_xl",False),
        ]:
            row = QHBoxLayout(); e = _campo(); setattr(self,attr,e)
            btn = _btn("Selecionar...",largura=110)
            if pdf: btn.clicked.connect(lambda _,en=e: _sel_pdf(self,en))
            else:   btn.clicked.connect(lambda _,en=e: _sel_xlsx(self,en))
            row.addWidget(QLabel(label)); row.addWidget(e); row.addWidget(btn)
            lay.addLayout(row)
        br = QHBoxLayout()
        self._bex = _btn("Executar"); self._blp = _btn("Limpar",True)
        self._bex.clicked.connect(self._exec); br.addWidget(self._bex); br.addWidget(self._blp)
        self._pb = QProgressBar(); self._pb.setRange(0,0); self._pb.hide()
        self._bcn = _btn("Cancelar",True); self._bcn.hide(); self._bcn.clicked.connect(self._cancelar)
        br.addWidget(self._bcn)
        br.addWidget(self._pb); br.addStretch(); lay.addLayout(br)
        self._saida = _saida(); lay.addWidget(self._saida)
        self._blp.clicked.connect(self._saida.clear)
    def _exec(self):
        pdf = self._e_pdf.text().strip(); xl = self._e_xl.text().strip()
        if not pdf or not xl: QMessageBox.warning(self,"Aviso","Selecione os dois arquivos."); return
        msg = validar_entradas((pdf, "Livro Fiscal", TIPOS_PDF), (xl, "Contabilidade", TIPOS_EXCEL))
        if msg: QMessageBox.warning(self,"Arquivo inválido",msg); return
        self._bex.setEnabled(False); self._pb.show(); self._bcn.setEnabled(True); self._bcn.show(); self._saida.clear()
        self._w = ComparadorWorker(pdf, xl)
        self._w.concluido.connect(self._ok); self._w.erro.connect(self._err)
        self._w.cancelado.connect(self._cancelado); self._w.start()
    def _cancelar(self):
        if self._w is not None and self._w.isRunning():
            self._bcn.setEnabled(False); self._w.cancelar()
    def _cancelado(self):
        self._pb.hide(); self._bcn.hide(); self._bex.setEnabled(True); self._saida.setPlainText("Comparação cancelada.")
    def _ok(self, txt):
        self._pb.hide(); self._bcn.hide(); self._bex.setEnabled(True); self._saida.setPlainText(txt)
    def _err(self, msg):
        self._pb.hide(); self._bcn.hide(); self._bex.setEnabled(True); QMessageBox.critical(self,"Erro",msg)

# ── Widget Raiz ────────────────────────────────────────────────────────────

class LivroFiscalWidget(QWidget):
    voltar = pyqtSignal()
    def __init__(self, parent=None):
        super().__init__(parent)
        from PyQt6.QtWidgets import QTabWidget
        lay = QVBoxLayout(self); lay.setContentsMargins(0,0,0,0); lay.setSpacing(0)
        hdr = QHBoxLayout(); hdr.setContentsMargins(12,8,12,4)
        hdr.addWidget(_titulo("Livro Fiscal")); hdr.addStretch()
        bv = _btn("← Voltar",largura=90); bv.setObjectName("btn_secundario"); bv.clicked.connect(self.voltar)
        hdr.addWidget(bv); lay.addLayout(hdr)
        tabs = QTabWidget(); tabs.setDocumentMode(True)
        tabs.addTab(AbaContabilidade(), "Análise Contábil")
        tabs.addTab(AbaComparador(),    "Livro × Contabilidade")
        lay.addWidget(tabs)
