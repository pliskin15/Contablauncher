"""
ui/analise.py — Análise Mensal em PyQt6 (worker + widget raiz)
Abas: Gestão (gestor/admin) | Evolução | Geral | Regionais | Lojas
"""
from __future__ import annotations

from PyQt6.QtCore import Qt, QThread, pyqtSignal
from PyQt6.QtWidgets import (
    QCheckBox, QComboBox, QHBoxLayout, QLabel, QLineEdit, QMessageBox,
    QPushButton, QTabWidget, QVBoxLayout, QWidget,
)

from config import MESES_PTBR
from core.controle_logic import inferir_vigencias
from theme import COLORS

C = COLORS

# matplotlib embedado
import matplotlib
matplotlib.use("QtAgg")

import logging
log = logging.getLogger(__name__)
from core.analise_logic import agregar, agregar_individual, calcular_gestao, evolucao_pontualidade
from ui.analise_abas import AbaGeral, AbaLojas, AbaRegionais
from ui.analise_evolucao import AbaEvolucao
from ui.analise_gestao import AbaGestao


# ─────────────────────────────────────────────────────────────────────────────
# WORKER
# ─────────────────────────────────────────────────────────────────────────────

class AnaliseWorker(QThread):
    concluido = pyqtSignal(dict, dict, dict, object, object, dict, dict, dict)
    erro      = pyqtSignal(str)

    def __init__(self, perfis, perfis_todos, usuario, mes, ano, gc):
        super().__init__()
        self._perfis = perfis; self._todos = perfis_todos; self._usuario = usuario
        self._mes = mes; self._ano = ano; self._gc = gc

    def run(self):
        try:
            # Geral = empresa inteira; Regionais/Lojas e Individual respeitam o perfil do usuário
            # trocas de auditor no mês: inferidas sempre sobre TODOS os perfis
            vig = inferir_vigencias(self._todos, f"{self._mes}/{self._ano}")
            g, _, _, pg, pn = agregar(self._todos, self._mes, self._ano, self._gc, vig_map=vig)
            _, r, l, _, _   = agregar(self._perfis, self._mes, self._ano, self._gc, vig_map=vig)
            ind = agregar_individual(self._perfis, self._mes, self._ano, self._usuario, self._gc, vig_map=vig)
            gestao = {}
            if (self._usuario or {}).get("role") in ("admin", "gestor"):
                gestao = calcular_gestao(self._todos, self._mes, self._ano, self._gc)
            evolucao = evolucao_pontualidade(self._todos, self._usuario, f"{self._mes}/{self._ano}", self._gc)
            self.concluido.emit(g, r, l, pg, pn, ind, gestao, evolucao)
        except Exception as e:
            log.exception("Erro em %s", __name__)
            self.erro.emit(str(e))

# ─────────────────────────────────────────────────────────────────────────────
# WIDGET RAIZ — ANÁLISE MENSAL
# ─────────────────────────────────────────────────────────────────────────────

class AnaliseWidget(QWidget):
    voltar = pyqtSignal()

    def __init__(self, usuario, parent=None):
        super().__init__(parent)
        self._usuario = usuario
        self._perfis  = []
        self._perfis_todos = []
        self._worker  = None
        self._gerencial = (usuario or {}).get("role") in ("admin", "gestor")

        root = QVBoxLayout(self); root.setContentsMargins(0,0,0,0); root.setSpacing(0)

        # Header
        hdr = QWidget(); hdr.setFixedHeight(48)
        hdr.setStyleSheet(f"background:{C['SURFACE']};border-bottom:1px solid {C['BORDA']};")
        hl = QHBoxLayout(hdr); hl.setContentsMargins(16,0,12,0)
        lbl = QLabel("Análise Gerencial" if self._gerencial else "Análise Mensal")
        lbl.setStyleSheet(f"color:{C['TEXTO']};font-size:12pt;font-weight:700;background:transparent;border:none;")
        bv = QPushButton("← Voltar"); bv.setFixedHeight(34); bv.setFixedWidth(90)
        bv.setObjectName("btn_secundario"); bv.clicked.connect(self.voltar)
        hl.addWidget(lbl); hl.addStretch(); hl.addWidget(bv)
        root.addWidget(hdr)

        # Controles
        ctrl_w = QWidget()
        ctrl_w.setStyleSheet(f"background:{C['SURFACE']};border-bottom:1px solid {C['BORDA']};")
        cl = QHBoxLayout(ctrl_w); cl.setContentsMargins(16,8,16,8); cl.setSpacing(12)

        cl.addWidget(QLabel("Mês/Ano:"))
        self._cb_mes = QComboBox(); self._cb_mes.setMinimumWidth(180)
        cl.addWidget(self._cb_mes)

        cl.addWidget(QLabel("Prazo (dias):"))
        self._e_prazo = QLineEdit("2"); self._e_prazo.setFixedWidth(50)
        cl.addWidget(self._e_prazo)

        self._chk_gc = QCheckBox("GoodCard vencidos")
        self._chk_gc.setChecked(True)
        cl.addWidget(self._chk_gc)

        self._btn_exec = QPushButton("▶  Analisar")
        self._btn_exec.setFixedHeight(34)
        self._btn_exec.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_exec.setStyleSheet(f"""
            QPushButton{{background:{C['POSITIVO']};color:#001a0d;font-weight:700;
            border:none;border-radius:6px;padding:0 16px;}}
            QPushButton:hover{{background:#00a862;}}
            QPushButton:disabled{{background:{C['SURFACE2']};color:{C['TEXTO_DES']};}}
        """)
        self._btn_exec.clicked.connect(self._executar)
        cl.addWidget(self._btn_exec)

        self._lbl_status = QLabel("")
        self._lbl_status.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
        cl.addWidget(self._lbl_status)
        cl.addStretch()
        root.addWidget(ctrl_w)

        # Abas
        self._tabs = QTabWidget(); self._tabs.setDocumentMode(True)
        self._aba_geral    = AbaGeral()
        self._aba_regionais = AbaRegionais()
        self._aba_lojas    = AbaLojas()
        self._aba_evolucao = AbaEvolucao()
        if self._gerencial:
            self._aba_gestao = AbaGestao()
            self._aba_gestao.auditor_selecionado.connect(self._ir_para_auditor)
            self._tabs.addTab(self._aba_gestao, "🎯  Gestão")
        else:
            self._aba_gestao = None
        self._tabs.addTab(self._aba_evolucao,  "📈  Evolução")
        self._tabs.addTab(self._aba_geral,     "📊  Geral")
        self._tabs.addTab(self._aba_regionais, "🗺️   Regionais")
        self._tabs.addTab(self._aba_lojas,     "🏪  Lojas")
        root.addWidget(self._tabs, 1)

        self._carregar_meses()

    def _carregar_meses(self):
        try:
            from core.controle_logic import carregar_perfis, carregar_perfis_todos
            if self._gerencial:                    # admin e gestor enxergam todos os auditores
                self._perfis = self._perfis_todos = carregar_perfis_todos() or carregar_perfis(self._usuario)
            else:
                self._perfis = carregar_perfis(self._usuario)
                self._perfis_todos = carregar_perfis_todos() or self._perfis
            meses = sorted(
                {p.get("mes","") for p in self._perfis if p.get("mes")},
                key=lambda s: (int(s.split("/")[1]), MESES_PTBR.index(s.split("/")[0])+1)
                if "/" in s else (0,0)
            )
            self._cb_mes.clear()
            self._cb_mes.addItems(meses)
            if meses: self._cb_mes.setCurrentIndex(len(meses)-1)
        except Exception as e:
            log.exception("Erro em %s", __name__)
            self._lbl_status.setText(f"Erro ao carregar meses: {e}")

    def _executar(self):
        mes_full = self._cb_mes.currentText().strip()
        if not mes_full or "/" not in mes_full:
            QMessageBox.warning(self,"Aviso","Selecione um Mês/Ano."); return
        try:
            mes_nome, ano_str = mes_full.split("/")
            ano = int(ano_str)
        except Exception:
            QMessageBox.warning(self,"Aviso","Formato inválido."); return

        self._btn_exec.setEnabled(False)
        self._lbl_status.setText("Calculando...")
        gc = self._chk_gc.isChecked()

        self._worker = AnaliseWorker(self._perfis, self._perfis_todos, self._usuario, mes_nome, ano, gc)
        self._worker.concluido.connect(self._on_ok)
        self._worker.erro.connect(self._on_err)
        self._worker.start()

    def _ir_para_auditor(self, nome: str) -> None:
        """Duplo clique no placar: abre a análise individual daquele auditor."""
        self._aba_geral.selecionar_perfil(nome)
        self._tabs.setCurrentWidget(self._aba_geral)

    def _on_ok(self, geral, regionais, lojas, pend_geral, pend_nivel, individual, gestao, evolucao):
        self._btn_exec.setEnabled(True)
        self._lbl_status.setText("✔ Concluído")
        if self._aba_gestao is not None:
            self._aba_gestao.atualizar(gestao, self._cb_mes.currentText())
        self._aba_evolucao.atualizar(evolucao)
        self._aba_geral.atualizar(geral, pend_geral, individual)
        self._aba_regionais.atualizar(regionais)
        self._aba_lojas.atualizar(lojas)

    def _on_err(self, msg):
        self._btn_exec.setEnabled(True)
        self._lbl_status.setText("✘ Erro")
        QMessageBox.critical(self,"Erro na análise",msg)
