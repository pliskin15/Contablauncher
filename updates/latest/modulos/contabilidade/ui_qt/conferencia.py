"""
ui_qt/conferencia.py — Conferência Legado x Protheus em PyQt6, no padrão das telas do Prisma.

Regras: conferencia_regras.py (as mesmas da tela antiga): totais por filial e CFOP nos dois sistemas,
Diferença = Legado − Protheus, Excel com Resultado, Dados agrupados, Leitura e Pendências. A tela passa a
mostrar o resultado (indicadores e tabela por filial/CFOP) além de gerar o Excel.
"""
from __future__ import annotations

import os
from typing import Callable

from PyQt6.QtCore import QTimer, pyqtSignal
from PyQt6.QtWidgets import QComboBox, QFileDialog, QGroupBox, QHBoxLayout, QMessageBox, QVBoxLayout, QWidget

import conferencia_regras as regras
from compartilhado.conciliacao.tela_base import SeletorArquivo
from compartilhado.conciliacao.tela_comum import _ajustar_colunas, _btn, _cell, _label_secao, _tabela
from ui_qt.comum import DIREITA, Indicador, Tarefa, abrir_no_windows, brl, cabecalho, texto_mudo

EXCEL = "Excel (*.xlsx *.xls);;Todos (*.*)"
COR = {"OK": "conciliado", "Divergente": "pendente", "Ausente no Protheus": "parcial",
       "Ausente no Legado": "parcial", "Pendente: sem CFOP": "ignorado"}


class TelaConferencia(QWidget):
    voltar = pyqtSignal()

    def __init__(self, gerar: Callable | None = None, pedir_saida: Callable[[str], str] | None = None, parent=None,
                 embutida: bool = False):
        super().__init__(parent)
        self._gerar = gerar or regras.gerar
        self._pedir_saida = pedir_saida or self._dialogo_saida
        self._tarefa: Tarefa | None = None
        self._saida = ""
        self.dados: dict | None = None
        self._embutida = embutida                    # dentro da Central Fiscal: sem cabeçalho próprio
        self._montar()

    def _montar(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(0, 0, 0, 0) if self._embutida else raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(10)
        if not self._embutida:
            raiz.addLayout(cabecalho("Conferência Legado x Protheus",
                                     "Totais por filial e CFOP nos dois sistemas · Diferença = Legado − Protheus",
                                     self.voltar.emit))
        grp = QGroupBox("Relatórios originais (Excel)")
        gl = QVBoxLayout(grp)
        gl.setContentsMargins(14, 16, 14, 12)
        gl.setSpacing(6)
        self.arq_protheus = SeletorArquivo("Protheus", EXCEL)
        self.arq_protheus._campo.setPlaceholderText("Relatório Validação — Filial / Cod. Fiscal / Vlr.Total")
        self.arq_legado = SeletorArquivo("Legado", EXCEL)
        self.arq_legado._campo.setPlaceholderText("Abas por filial — CFOP / TOTAL")
        for a in (self.arq_protheus, self.arq_legado):
            a._campo.textChanged.connect(self._atualizar_botoes)
            gl.addWidget(a)
        ac = QHBoxLayout()
        self.lbl_status = texto_mudo("Selecione os dois relatórios e clique em Gerar.")
        ac.addWidget(self.lbl_status, 1)
        self.btn_pasta = _btn("Abrir pasta", largura=110)
        self.btn_abrir = _btn("Abrir planilha", largura=120)
        self.btn_pasta.clicked.connect(lambda: abrir_no_windows(self, os.path.dirname(self._saida), "Conferência"))
        self.btn_abrir.clicked.connect(lambda: abrir_no_windows(self, self._saida, "Conferência"))
        for b in (self.btn_pasta, self.btn_abrir):
            b.setObjectName("btn_secundario")
            b.hide()
            ac.addWidget(b)
        self.btn_gerar = _btn("Gerar", largura=120)
        self.btn_gerar.clicked.connect(self.gerar)
        ac.addWidget(self.btn_gerar)
        gl.addLayout(ac)
        raiz.addWidget(grp)

        self.painel = QWidget()
        pl = QVBoxLayout(self.painel)
        pl.setContentsMargins(0, 0, 0, 0)
        pl.setSpacing(10)
        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {"grupos": Indicador("Grupos filial × CFOP"), "ok": Indicador("Conferem"),
                    "div": Indicador("Divergentes"), "aus": Indicador("Ausentes num dos sistemas"),
                    "dif": Indicador("Diferença total", "Legado − Protheus")}
        for w in self.ind.values():
            kp.addWidget(w, 1)
        pl.addLayout(kp)
        fl = QHBoxLayout()
        fl.addWidget(_label_secao("Por filial e CFOP"))
        fl.addStretch(1)
        self.cb_situacao = QComboBox()
        self.cb_situacao.addItem("Todas as situações", None)
        self.cb_situacao.addItem("Só o que não confere", "pendencias")
        for s in regras.SITUACOES:
            self.cb_situacao.addItem(s, s)
        self.cb_filial = QComboBox()
        self.cb_filial.addItem("Todas as filiais", None)
        for cb in (self.cb_situacao, self.cb_filial):
            cb.currentIndexChanged.connect(self._preencher)
            fl.addWidget(cb)
        pl.addLayout(fl)
        self.tabela = _tabela(["Filial", "CFOP", "Legado", "Protheus", "Diferença", "Situação", "Filial (Protheus)"])
        pl.addWidget(self.tabela, 1)
        self.lbl_leitura = texto_mudo()
        pl.addWidget(self.lbl_leitura)
        raiz.addWidget(self.painel, 1)
        self.lbl_vazio = texto_mudo("O resultado aparece aqui, por filial e CFOP, depois de gerar a planilha.\n"
                                    "A conferência compara totais; não valida cada NF-e.", centro=True)
        raiz.addWidget(self.lbl_vazio, 1)
        self.painel.hide()
        self._atualizar_botoes()

    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def _atualizar_botoes(self, *_):
        pronto = bool(self.arq_protheus.texto() and self.arq_legado.texto())
        self.btn_gerar.setEnabled(pronto and not self.ocupado())
        self.btn_gerar.setToolTip("" if pronto else "Selecione os dois relatórios")
        tem = bool(self._saida and os.path.exists(self._saida))
        self.btn_abrir.setVisible(tem)
        self.btn_pasta.setVisible(tem)

    def _dialogo_saida(self, sugestao: str) -> str:
        p, _ = QFileDialog.getSaveFileName(self, "Salvar resultado", sugestao, "Excel (*.xlsx)")
        return p

    def gerar(self) -> None:
        if not self.btn_gerar.isEnabled():
            return
        pp, pl = self.arq_protheus.texto(), self.arq_legado.texto()
        saida = self._pedir_saida(os.path.join(os.path.dirname(pp), "Resultado_conferencia.xlsx"))
        if not saida:
            return
        self.btn_gerar.setText("Gerando…")
        self.lbl_status.setText("Lendo os relatórios e somando por filial e CFOP…")
        t = Tarefa(lambda: self._gerar(pp, pl, saida), self)
        t.pronto.connect(lambda d, saida=saida: self._pronto(d, saida))
        t.falhou.connect(self._falhou)
        t.finished.connect(self._fim)
        self._tarefa = t
        t.start()
        self._atualizar_botoes()

    def _fim(self) -> None:
        self.btn_gerar.setText("Gerar")
        self._tarefa = None
        QTimer.singleShot(0, self._atualizar_botoes)

    def _falhou(self, msg: str) -> None:
        self.lbl_status.setText("Erro na leitura.")
        if "Permission denied" in msg or "Errno 13" in msg:
            msg = "Não foi possível gravar a planilha. Ela está aberta no Excel?\n\n" + msg
        QMessageBox.critical(self, "Conferência", msg)

    def _pronto(self, dados: dict, saida: str) -> None:
        self.dados, self._saida = dados, saida
        rows = dados["rows"]
        n = {s: sum(r[5] == s for r in rows) for s in regras.SITUACOES}
        aus = n["Ausente no Protheus"] + n["Ausente no Legado"]
        dif = sum(r[4] for r in rows)
        self.ind["grupos"].definir(len(rows))
        self.ind["ok"].definir(n["OK"])
        self.ind["div"].definir(n["Divergente"], ruim=bool(n["Divergente"]))
        self.ind["aus"].definir(aus, ruim=bool(aus))
        self.ind["dif"].definir(brl(dif), ruim=abs(dif) >= 0.005)
        filiais = sorted({r[0] for r in rows}, key=int)
        self.cb_filial.blockSignals(True)
        self.cb_filial.clear()
        self.cb_filial.addItem("Todas as filiais", None)
        for f in filiais:
            self.cb_filial.addItem(f"Filial {f}", f)
        self.cb_filial.blockSignals(False)
        self.cb_situacao.blockSignals(True)
        self.cb_situacao.setCurrentIndex(1 if len(rows) - n["OK"] else 0)        # abre no que não confere
        self.cb_situacao.blockSignals(False)
        self._preencher()
        leit = "  ·  ".join(f"{a} / {b}: {c} registro(s)" for a, b, c in dados["log"])
        pend = len(dados.get("pendencias", []))
        self.lbl_leitura.setText(f"Lido: {leit}" + (f"  ·  {pend} linha(s) com CFOP em branco (aba Pendências)" if pend else ""))
        self.painel.show()
        self.lbl_vazio.hide()
        nao = len(rows) - n["OK"]
        self.lbl_status.setText(f"Planilha salva em {saida} — {nao} grupo(s) com divergência, ausência ou pendência.")

    def _preencher(self, *_):
        if not self.dados:
            return
        sit, fil = self.cb_situacao.currentData(), self.cb_filial.currentData()
        rows = [r for r in self.dados["rows"]
                if (fil is None or r[0] == fil)
                and (sit is None or (r[5] != "OK" if sit == "pendencias" else r[5] == sit))]
        t = self.tabela
        t.setRowCount(len(rows) + (1 if rows else 0))
        for i, (f, c, leg, pro, dif, st, nome) in enumerate(rows):
            vals = [f, c, brl(leg), brl(pro), brl(dif), st, nome]
            for col, v in enumerate(vals):
                t.setItem(i, col, _cell(v, COR.get(st, "pendente"), negrito=(col == 5),
                                        alinhamento=DIREITA if 2 <= col <= 4 else None))
        if rows:
            tot = [sum(r[k] for r in rows) for k in (2, 3, 4)]
            for col, v in enumerate(["Total", "", brl(tot[0]), brl(tot[1]), brl(tot[2]), "", ""]):
                t.setItem(len(rows), col, _cell(v, "ignorado", negrito=True, alinhamento=DIREITA if 2 <= col <= 4 else None))
        _ajustar_colunas(t, largura_max=260)
