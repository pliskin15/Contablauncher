"""
ui/troca_auditor.py — "Trocar auditor da loja" (uma ação só, por data de corte).

Regras: core/troca_auditor.py. A janela carrega os perfis de TODOS os auditores (gestor e Evandro só veem os
próprios no painel), mostra quem responde pela loja em cada mês afetado e como fica depois da troca, e só
deixa aplicar quando a troca é possível. Ao aplicar, grava de uma vez só os perfis alterados.
Quem pode abrir: administradores, gestores e Evandro (T.pode_trocar_auditor).
"""
from __future__ import annotations

import logging
from datetime import date

from PyQt6.QtCore import QDate, QThread, pyqtSignal
from PyQt6.QtWidgets import (QComboBox, QDateEdit, QDialog, QFormLayout, QFrame, QHBoxLayout, QLabel, QMessageBox,
                             QPushButton, QVBoxLayout)

from core import troca_auditor as T
from core.controle_logic import carregar_lojas, carregar_perfis_todos, salvar_perfis
from core.helpers import normalizar_loja_valor
from theme import COLORS as C

log = logging.getLogger(__name__)


class _Carregar(QThread):
    pronto = pyqtSignal(list, list)
    falhou = pyqtSignal(str)

    def run(self):
        try:
            self.pronto.emit(carregar_lojas(), carregar_perfis_todos())
        except Exception as e:                      # noqa: BLE001
            log.exception("Falha ao carregar perfis para a troca")
            self.falhou.emit(str(e))


def _texto(txt="", cor=None, negrito=False):
    lb = QLabel(txt)
    lb.setWordWrap(True)
    lb.setStyleSheet(f"color:{cor or C['TEXTO_SEC']};background:transparent;border:none;"
                     + ("font-weight:700;" if negrito else ""))
    return lb


class DialogTrocaAuditor(QDialog):
    def __init__(self, usuario: dict, loja_inicial: str = "", parent=None,
                 carregar: bool = True):
        super().__init__(parent)
        self._usuario = usuario
        self._lojas: list[dict] = []
        self._perfis: list[dict] = []
        self.mensagem = ""
        self._loja_inicial = loja_inicial
        self.setWindowTitle("Trocar auditor da loja")
        self.setMinimumWidth(560)
        self.setModal(True)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(22, 18, 22, 16)
        lay.setSpacing(10)
        tit = QLabel("Trocar auditor da loja")
        tit.setStyleSheet(f"color:{C['TEXTO']};font-size:13pt;font-weight:700;background:transparent;border:none;")
        lay.addWidget(tit)
        lay.addWidget(_texto("A partir da data de corte a loja passa para o novo auditor — no mês do corte e nos "
                             "meses seguintes. O auditor anterior só preenche até o dia anterior; o novo, só da data "
                             "de corte em diante. O que já foi lançado a partir do corte vai junto."))

        form = QFormLayout()
        form.setSpacing(8)
        self.cb_loja = QComboBox()
        self.cb_loja.setEditable(True)
        self.cb_loja.setMinimumWidth(220)
        self.dt_corte = QDateEdit(QDate.currentDate())
        self.dt_corte.setCalendarPopup(True)
        self.dt_corte.setDisplayFormat("dd/MM/yyyy")
        self.cb_novo = QComboBox()
        self.lbl_atual = _texto("Carregando perfis…")
        form.addRow("Loja:", self.cb_loja)
        form.addRow("Data de corte:", self.dt_corte)
        form.addRow("Antes da troca:", self.lbl_atual)
        form.addRow("Novo auditor:", self.cb_novo)
        lay.addLayout(form)

        caixa = QFrame()
        caixa.setStyleSheet(f"QFrame{{background:{C['SURFACE2']};border:1px solid {C['BORDA']};border-radius:6px;}}")
        cl = QVBoxLayout(caixa)
        cl.setContentsMargins(12, 10, 12, 10)
        cl.addWidget(_texto("Como fica depois da troca", C["CIANO"], True))
        self.lbl_previa = _texto("")
        cl.addWidget(self.lbl_previa)
        lay.addWidget(caixa)

        br = QHBoxLayout()
        br.addStretch(1)
        self.btn_cancelar = QPushButton("Cancelar")
        self.btn_cancelar.setObjectName("btn_secundario")
        self.btn_cancelar.clicked.connect(self.reject)
        self.btn_aplicar = QPushButton("Aplicar troca")
        self.btn_aplicar.setEnabled(False)
        self.btn_aplicar.clicked.connect(self.aplicar)
        for b in (self.btn_cancelar, self.btn_aplicar):
            b.setFixedHeight(34)
            br.addWidget(b)
        lay.addLayout(br)

        self.cb_loja.currentTextChanged.connect(self._atualizar)
        self.dt_corte.dateChanged.connect(self._atualizar)
        self.cb_novo.currentTextChanged.connect(self._atualizar_previa)
        if carregar:
            self._th = _Carregar(self)
            self._th.pronto.connect(self.definir_dados)
            self._th.falhou.connect(lambda m: (self.lbl_atual.setText(f"Não foi possível carregar os perfis: {m}")))
            self._th.start()

    # ------------------------------------------------------------------ dados
    def definir_dados(self, lojas: list[dict], perfis: list[dict]) -> None:
        self._lojas, self._perfis = lojas, perfis
        nomes = sorted({str(l.get("loja", "")) for l in lojas if l.get("loja")}
                       | {str(e.get("loja")) for p in perfis for e in (p.get("planilha") or []) if e.get("loja")},
                       key=lambda x: (normalizar_loja_valor(x).zfill(6), x))
        self.cb_loja.blockSignals(True)
        self.cb_loja.clear()
        self.cb_loja.addItems(nomes)
        if self._loja_inicial in nomes:
            self.cb_loja.setCurrentText(self._loja_inicial)
        self.cb_loja.blockSignals(False)
        self._atualizar()

    def _corte(self) -> date:
        q = self.dt_corte.date()
        return date(q.year(), q.month(), q.day())

    def _atualizar(self, *_):
        loja, corte = self.cb_loja.currentText().strip(), self._corte()
        mf = T.mes_full(corte)
        atuais = T.responsaveis_no_mes(self._perfis, mf, loja) if loja else []
        self.lbl_atual.setText("  ·  ".join(f"{d} (dias {i}–{f})" for d, i, f in atuais)
                               or f"ninguém tem a loja {loja} em {mf}")
        atual = T.responsavel_em(self._perfis, loja, corte) if loja else None
        donos = sorted({p.get("usuario_dono", "") for p in self._perfis
                        if p.get("mes") == mf and p.get("usuario_dono")} - {atual or ""})
        escolhido = self.cb_novo.currentText()
        self.cb_novo.blockSignals(True)
        self.cb_novo.clear()
        self.cb_novo.addItems(donos)
        if escolhido in donos:
            self.cb_novo.setCurrentText(escolhido)
        self.cb_novo.blockSignals(False)
        self._atualizar_previa()

    def _atualizar_previa(self, *_):
        loja, novo = self.cb_loja.currentText().strip(), self.cb_novo.currentText()
        if not self._perfis:
            return
        if not loja or not novo:
            self.lbl_previa.setText("Escolha a loja e o novo auditor (ele precisa ter perfil no mês do corte).")
            self.btn_aplicar.setEnabled(False)
            return
        linhas, erro = T.previa(self._perfis, self._lojas, self._usuario, loja, self._corte(), novo)
        if erro:
            self.lbl_previa.setStyleSheet(f"color:{C['NEGATIVO']};background:transparent;border:none;")
            self.lbl_previa.setText(erro.replace("A troca não foi feita (nada mudou):\n\n", ""))
        else:
            self.lbl_previa.setStyleSheet(f"color:{C['TEXTO']};background:transparent;border:none;")
            self.lbl_previa.setText("\n".join(linhas))
        self.btn_aplicar.setEnabled(erro is None and T.pode_trocar_auditor(self._usuario))

    # ------------------------------------------------------------------ aplicar
    def aplicar(self) -> None:
        loja, novo, corte = self.cb_loja.currentText().strip(), self.cb_novo.currentText(), self._corte()
        if QMessageBox.question(self, "Trocar auditor",
                                f"Passar a loja {loja} para {novo} a partir de {corte:%d/%m/%Y}?") \
                != QMessageBox.StandardButton.Yes:
            return
        try:
            self.mensagem, alterados = T.transferir_loja(self._perfis, self._lojas, self._usuario, loja, corte, novo)
        except ValueError as e:
            QMessageBox.warning(self, "Trocar auditor", str(e))
            return
        try:
            salvar_perfis(alterados, self._usuario)     # uma gravação só com todos os perfis alterados
        except Exception as e:                          # noqa: BLE001
            log.exception("Falha ao gravar a troca de auditor")
            QMessageBox.critical(self, "Trocar auditor", "A troca não foi gravada (nada mudou no banco).\n\n"
                                                         f"{e}")
            self.reject()
            return
        QMessageBox.information(self, "Trocar auditor", self.mensagem)
        self.accept()
