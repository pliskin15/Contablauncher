"""
ui_qt/dai.py — Consulta DAI (SEFAZ-AM · GDDI) em PyQt6, no padrão das telas do Prisma.

Regras: dai_regras.py (os mesmos endereços e o mesmo tratamento da tela antiga). Certificado A1 (.pfx) e
senha informados pelo usuário; duas consultas: o relatório detalhado das DAIs de um período e a selagem de
uma DAI. Mudanças de uso: período escolhido por mês/ano, colunas com nomes legíveis e valores formatados,
detalhe e selagem em tabela (com o JSON à mão), duplo clique leva a DAI direto para a selagem, Exportar Excel.
"""
from __future__ import annotations

from typing import Callable

from PyQt6.QtCore import QDate, QTimer, pyqtSignal
from PyQt6.QtWidgets import (
    QDateEdit, QDialog, QFileDialog, QGroupBox, QHBoxLayout, QLabel, QLineEdit, QMessageBox, QPlainTextEdit,
    QPushButton, QTabWidget, QVBoxLayout, QWidget,
)

import dai_regras as regras
from compartilhado.conciliacao.tela_base import SeletorArquivo
from compartilhado.conciliacao.tela_comum import ROW_INDEX_ROLE, _ajustar_colunas, _btn, _cell, _tabela
from ui_qt.comum import DIREITA, Tarefa, brl, cabecalho, rotulo, texto_mudo


def formatar(campo: str, v) -> str:
    """Valores (vl*) em R$, percentuais (pct*) com %, o resto como veio."""
    if v is None or v == "":
        return ""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if campo.startswith("vl") and campo != "vlTaxaDolar":
            return brl(v)
        if campo.startswith("pct"):
            return f"{v:.2f}".replace(".", ",") + " %"
        if campo == "vlTaxaDolar":
            return f"{v:.4f}".replace(".", ",")
    return str(v)


def _tabela_campos(pares) -> object:
    t = _tabela(["Campo", "Valor"])
    t.setRowCount(len(pares))
    for i, (k, v) in enumerate(pares):
        t.setItem(i, 0, _cell(regras.ROTULOS.get(k, k), "ignorado"))
        it = _cell(formatar(k.split(".")[-1], v), "ignorado")
        it.setToolTip(str(v))
        t.setItem(i, 1, it)
        t.item(i, 0).setToolTip(k)
    _ajustar_colunas(t, largura_max=360)
    return t


def dialogo_detalhe(item: dict, usar: Callable[[str], None], parent=None) -> QDialog:
    dlg = QDialog(parent)
    nr = str(item.get("txNrDaiFormatado", ""))
    dlg.setWindowTitle(f"DAI {nr} — Prisma")
    dlg.resize(620, 620)
    lay = QVBoxLayout(dlg)
    lay.setContentsMargins(24, 20, 24, 18)
    lay.setSpacing(8)
    t = QLabel(f"DAI {nr}")
    t.setObjectName("tela_titulo")
    lay.addWidget(t)
    abas = QTabWidget()
    abas.addTab(_tabela_campos(regras.achatar(item)), "Campos")
    js = QPlainTextEdit(regras.como_json(item))
    js.setReadOnly(True)
    abas.addTab(js, "JSON")
    lay.addWidget(abas, 1)
    rod = QHBoxLayout()
    rod.addStretch(1)
    fechar = QPushButton("Fechar")
    fechar.setObjectName("btn_secundario")
    fechar.clicked.connect(dlg.reject)
    sel = QPushButton("Consultar a selagem desta DAI")
    sel.setDefault(True)
    sel.clicked.connect(lambda: (usar(nr), dlg.accept()))
    rod.addWidget(fechar)
    rod.addWidget(sel)
    lay.addLayout(rod)
    return dlg


class TelaDAI(QWidget):
    voltar = pyqtSignal()

    def __init__(self, relatorio: Callable | None = None, selagem: Callable | None = None, parent=None):
        super().__init__(parent)
        self._relatorio = relatorio or regras.relatorio
        self._selagem = selagem or regras.selagem
        self._tarefa: Tarefa | None = None
        self.dais: list[dict] = []
        self._montar()

    # ── layout ──
    def _montar(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(10)
        raiz.addLayout(cabecalho("Consulta DAI", "Documentos de Importação na SEFAZ-AM (GDDI) — relatório do período e "
                                 "selagem", self.voltar.emit))
        cert = QGroupBox("Certificado digital (A1)")
        cl = QHBoxLayout(cert)
        cl.setContentsMargins(14, 16, 14, 12)
        self.arq_cert = SeletorArquivo("Certificado", "Certificado PKCS12 (*.pfx *.p12);;Todos (*.*)")
        self.arq_cert._campo.setPlaceholderText("Arquivo .pfx do contribuinte")
        self.arq_cert._campo.textChanged.connect(self._atualizar_botoes)
        cl.addWidget(self.arq_cert, 1)
        cl.addSpacing(10)
        cl.addWidget(rotulo("Senha"))
        self.senha = QLineEdit()
        self.senha.setEchoMode(QLineEdit.EchoMode.Password)
        self.senha.setFixedHeight(34)
        self.senha.setFixedWidth(180)
        self.senha.setPlaceholderText("Senha do certificado")
        cl.addWidget(self.senha)
        raiz.addWidget(cert)

        self.abas = QTabWidget()
        self.abas.addTab(self._aba_relatorio(), "Relatório do período")
        self.abas.addTab(self._aba_selagem(), "Selagem de uma DAI")
        raiz.addWidget(self.abas, 1)
        self._atualizar_botoes()

    def _aba_relatorio(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(0, 12, 0, 0)
        lay.setSpacing(8)
        q = QHBoxLayout()
        q.setSpacing(8)
        q.addWidget(rotulo("Inscrição estadual"))
        self.ie = QLineEdit()
        self.ie.setFixedHeight(34)
        self.ie.setFixedWidth(170)
        self.ie.textChanged.connect(self._atualizar_botoes)
        q.addWidget(self.ie)
        q.addSpacing(8)
        q.addWidget(rotulo("Período"))
        self.periodo = QDateEdit(QDate.currentDate().addMonths(-1))
        self.periodo.setDisplayFormat("MM/yyyy")
        self.periodo.setCalendarPopup(True)          # setas quebradas no tema; o calendário abre ao clicar
        self.periodo.setMinimumWidth(120)
        self.periodo.setFixedHeight(34)
        self.periodo.setToolTip("Mês de referência (enviado como AAAAMM)")
        q.addWidget(self.periodo)
        q.addStretch(1)
        self.btn_exportar = _btn("Exportar Excel", largura=130)
        self.btn_exportar.setObjectName("btn_secundario")
        self.btn_exportar.clicked.connect(self.exportar)
        self.btn_relatorio = _btn("Consultar relatório", largura=170)
        self.btn_relatorio.clicked.connect(self.consultar_relatorio)
        q.addWidget(self.btn_exportar)
        q.addWidget(self.btn_relatorio)
        lay.addLayout(q)
        f = QHBoxLayout()
        self.lbl_rel = texto_mudo("Informe a inscrição estadual e o período e clique em Consultar relatório.")
        f.addWidget(self.lbl_rel, 1)
        self.busca = QLineEdit()
        self.busca.setPlaceholderText("Buscar nº da DAI na lista…")
        self.busca.setClearButtonEnabled(True)
        self.busca.setFixedHeight(34)
        self.busca.setFixedWidth(260)
        self.busca.textChanged.connect(self._preencher)
        f.addWidget(self.busca)
        self.btn_det = _btn("Ver detalhes", largura=120)
        self.btn_det.setObjectName("btn_secundario")
        self.btn_det.clicked.connect(self.ver_detalhes)
        f.addWidget(self.btn_det)
        lay.addLayout(f)
        self.tabela = _tabela([regras.ROTULOS[c] for c in regras.COLUNAS_RELATORIO])
        for i, c in enumerate(regras.COLUNAS_RELATORIO):
            self.tabela.horizontalHeaderItem(i).setToolTip(c)
        self.tabela.itemDoubleClicked.connect(lambda it: self._usar_na_selagem(self._nr_da_linha(it.row())))
        self.tabela.itemSelectionChanged.connect(self._atualizar_botoes)
        self.tabela.setToolTip("Duplo clique: consultar a selagem desta DAI")
        lay.addWidget(self.tabela, 1)
        return w

    def _aba_selagem(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(0, 12, 0, 0)
        lay.setSpacing(8)
        q = QHBoxLayout()
        q.addWidget(rotulo("Nº da DAI"))
        self.nr_dai = QLineEdit()
        self.nr_dai.setPlaceholderText("00/0000000-0")
        self.nr_dai.setFixedHeight(34)
        self.nr_dai.setFixedWidth(220)
        self.nr_dai.textChanged.connect(self._atualizar_botoes)
        self.nr_dai.returnPressed.connect(self.consultar_selagem)
        q.addWidget(self.nr_dai)
        q.addStretch(1)
        self.btn_selagem = _btn("Consultar selagem", largura=160)
        self.btn_selagem.clicked.connect(self.consultar_selagem)
        q.addWidget(self.btn_selagem)
        lay.addLayout(q)
        self.lbl_sel = texto_mudo("Informe o número da DAI (ou dê duplo clique numa DAI do relatório).")
        lay.addWidget(self.lbl_sel)
        self.res_abas = QTabWidget()
        self.res_campos = _tabela(["Campo", "Valor"])
        self.res_json = QPlainTextEdit()
        self.res_json.setReadOnly(True)
        self.res_abas.addTab(self.res_campos, "Campos")
        self.res_abas.addTab(self.res_json, "Resposta completa")
        lay.addWidget(self.res_abas, 1)
        return w

    # ── estado ──
    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def _atualizar_botoes(self, *_):
        cert = bool(self.arq_cert.texto()) and not self.ocupado()
        self.btn_relatorio.setEnabled(cert and bool(self.ie.text().strip()))
        self.btn_relatorio.setToolTip("" if self.btn_relatorio.isEnabled() else "Selecione o certificado e informe a IE")
        self.btn_selagem.setEnabled(cert and bool(self.nr_dai.text().strip()))
        self.btn_exportar.setEnabled(bool(self.dais))
        self.btn_det.setEnabled(bool(self.dais))

    def periodo_aaaamm(self) -> str:
        return self.periodo.date().toString("yyyyMM")

    def _rodar(self, fn, pronto, falhou) -> None:
        t = Tarefa(fn, self)
        t.pronto.connect(pronto)
        t.falhou.connect(falhou)
        t.finished.connect(self._fim)
        self._tarefa = t
        t.start()
        self._atualizar_botoes()

    def _fim(self) -> None:
        self._tarefa = None
        self.btn_relatorio.setText("Consultar relatório")
        self.btn_selagem.setText("Consultar selagem")
        QTimer.singleShot(0, self._atualizar_botoes)

    # ── relatório ──
    def consultar_relatorio(self) -> None:
        if not self.btn_relatorio.isEnabled():
            return
        cert, senha, ie, per = self.arq_cert.texto(), self.senha.text(), self.ie.text().strip(), self.periodo_aaaamm()
        self.btn_relatorio.setText("Consultando…")
        self.lbl_rel.setText(f"Consultando as DAIs da IE {ie} em {self.periodo.text()}…")
        self.dais = []
        self._preencher()
        self._rodar(lambda: self._relatorio(cert, senha, ie, per), self._relatorio_ok, self._relatorio_erro)

    def _relatorio_ok(self, res) -> None:
        status, dais = res
        self.dais = list(dais)
        self._preencher()
        if not self.dais:
            self.lbl_rel.setText(f"Status HTTP {status} — nenhum documento encontrado para esse período.")
        else:
            total = sum(d.get("vlDai") or 0 for d in self.dais if isinstance(d.get("vlDai"), (int, float)))
            self.lbl_rel.setText(f"Status HTTP {status} — {len(self.dais)} DAI(s) · valor total {brl(total)}")

    def _relatorio_erro(self, msg: str) -> None:
        self.lbl_rel.setText("Erro na requisição.")
        QMessageBox.critical(self, "Consulta DAI", msg)

    def _preencher(self, *_):
        termo = self.busca.text().strip().lower()
        idx = [i for i, d in enumerate(self.dais) if not termo or termo in str(d.get("txNrDaiFormatado", "")).lower()]
        t = self.tabela
        t.setRowCount(len(idx))
        for lin, i in enumerate(idx):
            d = self.dais[i]
            for c, campo in enumerate(regras.COLUNAS_RELATORIO):
                v = formatar(campo, d.get(campo, ""))
                it = _cell(v, "ignorado", alinhamento=DIREITA if campo.startswith(("vl", "pct")) else None)
                if c == 0:
                    it.setData(ROW_INDEX_ROLE, i)
                t.setItem(lin, c, it)
        _ajustar_colunas(t, largura_max=200)
        self._atualizar_botoes()

    def _indice_selecionado(self) -> int | None:
        linhas = self.tabela.selectionModel().selectedRows() if self.tabela.selectionModel() else []
        if not linhas and self.tabela.rowCount() == 1:
            return self.tabela.item(0, 0).data(ROW_INDEX_ROLE)
        return self.tabela.item(linhas[0].row(), 0).data(ROW_INDEX_ROLE) if linhas else None

    def _nr_da_linha(self, linha: int) -> str:
        it = self.tabela.item(linha, 0)
        return str(self.dais[it.data(ROW_INDEX_ROLE)].get("txNrDaiFormatado", "")) if it else ""

    def ver_detalhes(self) -> None:
        i = self._indice_selecionado()
        if i is None:
            QMessageBox.information(self, "Consulta DAI", "Selecione uma DAI na lista (ou busque até sobrar uma).")
            return
        dialogo_detalhe(self.dais[i], self._usar_na_selagem, self).exec()

    def _usar_na_selagem(self, nr: str) -> None:
        if not nr:
            return
        self.nr_dai.setText(nr)
        self.abas.setCurrentIndex(1)
        if self.btn_selagem.isEnabled():
            self.consultar_selagem()

    def exportar(self) -> None:
        if not self.dais:
            return
        p, _ = QFileDialog.getSaveFileName(self, "Exportar DAIs", f"DAIs_{self.ie.text().strip()}_{self.periodo_aaaamm()}.xlsx",
                                           "Excel (*.xlsx)")
        if not p:
            return
        try:
            regras.exportar_excel(self.dais, p)
        except PermissionError:
            QMessageBox.critical(self, "Exportar", "Não foi possível gravar. O arquivo está aberto no Excel?")
            return
        self.lbl_rel.setText(f"Exportado: {p}")

    # ── selagem ──
    def consultar_selagem(self) -> None:
        if not self.btn_selagem.isEnabled():
            return
        cert, senha, nr = self.arq_cert.texto(), self.senha.text(), self.nr_dai.text().strip()
        self.btn_selagem.setText("Consultando…")
        self.lbl_sel.setText(f"Consultando a selagem da DAI {nr}…")
        self.res_campos.setRowCount(0)
        self.res_json.clear()
        self._rodar(lambda: self._selagem(cert, senha, nr), self._selagem_ok, self._selagem_erro)

    def _selagem_ok(self, res) -> None:
        status, corpo = res
        self.lbl_sel.setText(f"Status HTTP {status}")
        self.res_json.setPlainText(regras.como_json(corpo))
        if isinstance(corpo, (dict, list)):
            pares = regras.achatar(corpo)
            t = self.res_campos
            t.setRowCount(len(pares))
            for i, (k, v) in enumerate(pares):
                t.setItem(i, 0, _cell(regras.ROTULOS.get(k, k), "ignorado"))
                t.setItem(i, 1, _cell(formatar(k.split(".")[-1], v), "ignorado"))
            _ajustar_colunas(t, largura_max=420)
            self.res_abas.setCurrentIndex(0)
        else:
            self.res_campos.setRowCount(0)
            self.res_abas.setCurrentIndex(1)

    def _selagem_erro(self, msg: str) -> None:
        self.lbl_sel.setText("Erro na requisição.")
        self.res_json.setPlainText(f"Erro: {msg}")
        self.res_abas.setCurrentIndex(1)
        QMessageBox.critical(self, "Consulta DAI", msg)
