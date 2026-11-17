"""
ui_qt/tef.py — TEF Autorização em PyQt6, no padrão das conciliações do Prisma.

Regras: conciliacao/tef_regras.py (as mesmas da tela antiga). Cruza a Autorização do relatório de
Transações com o AUTHO da aba Banco da conciliação de cartão e liga ao nº da nota/cupom/recibo (aba
Vendas). O relatório em Excel continua sendo gerado igual; a tela passa a mostrar o resultado — números,
pendências com o motivo provável e os valores divergentes — sem precisar abrir o arquivo.
"""
from __future__ import annotations

import logging
import os
from typing import Callable

from PyQt6.QtCore import Qt, QTimer, pyqtSignal
from PyQt6.QtWidgets import (
    QFileDialog, QGroupBox, QHBoxLayout, QLabel, QMessageBox, QTabWidget, QVBoxLayout,
    QWidget,
)

from compartilhado.conciliacao.tela_base import SeletorArquivo
from compartilhado.conciliacao.tela_comum import _ajustar_colunas, _btn, _cell, _tabela
from ui_qt.comum import Indicador, Tarefa
from conciliacao import tef_regras as regras

log = logging.getLogger(__name__)

FILTRO = "Excel (*.xlsx *.xlsm);;Todos (*.*)"
NOME_PADRAO = "cruzamento_autorizacao.xlsx"
DIREITA = Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter

# gravidade da pendência (mesma regra de cor da aba Nao_Relacionadas) → cor das conciliações do Prisma
COR_GRAVIDADE = {"atencao": "parcial", "pendente": "pendente", "informativa": "ignorado"}
ROTULO_GRAVIDADE = {"atencao": "Conferir", "pendente": "Sem correspondência", "informativa": "Informativa"}


def _brl(v) -> str:
    try:
        return "R$ " + f"{float(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except (TypeError, ValueError):
        return "—"


def _n(n: int) -> str:
    return f"{n:,}".replace(",", ".")


def _txt(v) -> str:
    return "" if v is None else str(v)


class TelaTef(QWidget):
    voltar = pyqtSignal()

    def __init__(self, gerar: Callable[[str, str, str], dict] | None = None,
                 pedir_saida: Callable[[str], str] | None = None, parent=None):
        super().__init__(parent)
        self._gerar = gerar or regras.gerar_relatorio
        self._pedir_saida = pedir_saida or self._dialogo_saida
        self._tarefa: Tarefa | None = None
        self._saida = ""
        self.resultado: dict | None = None
        self._montar()

    # ── layout ──
    def _montar(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(10)

        topo = QHBoxLayout()
        tt = QVBoxLayout()
        tt.setSpacing(2)
        t = QLabel("TEF Autorização")
        t.setObjectName("tela_titulo")
        s = QLabel("Autorização (Transações) × AUTHO (Banco), ligada ao nº da nota, cupom ou recibo")
        s.setObjectName("tela_sub")
        tt.addWidget(t)
        tt.addWidget(s)
        topo.addLayout(tt)
        topo.addStretch(1)
        b = _btn("Voltar", largura=90)
        b.setObjectName("btn_secundario")
        b.setToolTip("Voltar ao início")
        b.clicked.connect(self.voltar)
        topo.addWidget(b, 0, Qt.AlignmentFlag.AlignTop)
        raiz.addLayout(topo)

        grp = QGroupBox("Arquivos")
        gl = QVBoxLayout(grp)
        gl.setContentsMargins(14, 16, 14, 12)
        gl.setSpacing(6)
        self.arq_transacoes = SeletorArquivo("Transações", FILTRO)
        self.arq_transacoes._campo.setPlaceholderText("Relatório de Transações do TEF (cabeçalho na linha 6)")
        self.arq_conciliacao = SeletorArquivo("Conciliação", FILTRO)
        self.arq_conciliacao._campo.setPlaceholderText("Conciliação de cartão, com as abas Banco e Vendas")
        for a in (self.arq_transacoes, self.arq_conciliacao):
            a._campo.textChanged.connect(self._atualizar_botoes)
            gl.addWidget(a)
        acoes = QHBoxLayout()
        self.lbl_status = QLabel("Escolha os dois arquivos e clique em Gerar relatório.")
        self.lbl_status.setObjectName("tela_sub")
        self.lbl_status.setWordWrap(True)
        acoes.addWidget(self.lbl_status, 1)
        self.btn_pasta = _btn("Abrir pasta", largura=110)
        self.btn_pasta.setObjectName("btn_secundario")
        self.btn_pasta.clicked.connect(lambda: self._abrir(os.path.dirname(self._saida)))
        self.btn_abrir = _btn("Abrir relatório", largura=130)
        self.btn_abrir.setObjectName("btn_secundario")
        self.btn_abrir.clicked.connect(lambda: self._abrir(self._saida))
        self.btn_gerar = _btn("Gerar relatório", largura=150)
        self.btn_gerar.clicked.connect(self._gerar_relatorio)
        for w in (self.btn_pasta, self.btn_abrir, self.btn_gerar):
            acoes.addWidget(w)
        gl.addLayout(acoes)
        raiz.addWidget(grp)

        # resultado
        self.painel = QWidget()
        pl = QVBoxLayout(self.painel)
        pl.setContentsMargins(0, 0, 0, 0)
        pl.setSpacing(10)
        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {
            "relacionadas": Indicador("Relacionadas", "Autorização encontrada nas duas bases", grande=True),
            "divergentes": Indicador("Valores divergentes", "Relacionadas com valor diferente entre as bases", grande=True),
            "so_transacoes": Indicador("Só em Transações", "Venda no PDV sem a autorização no Banco", grande=True),
            "so_banco": Indicador("Só no Banco", "Autorização no Banco sem venda no relatório de Transações", grande=True),
            "sem_autorizacao": Indicador("Sem autorização", "Linhas de Transações sem número de autorização", grande=True),
        }
        for w in self.ind.values():
            kp.addWidget(w, 1)
        pl.addLayout(kp)

        self.abas = QTabWidget()
        self.tab_pend = self._nova_tabela(["Situação", "Origem", "Autorização", "Nº nota/cupom/recibo", "Data",
                                           "Terminal / PDV", "Valor", "Motivo provável"])
        self.tab_div = self._nova_tabela(["Autorização", "Nº nota/cupom/recibo", "Data", "Terminal",
                                          "Valor Transações", "Valor Banco", "Diferença"])
        self.tab_rel = self._nova_tabela(["Autorização", "Nº nota/cupom/recibo", "Data (Transações)",
                                          "Terminal", "Cartão", "Valor Transações", "Valor Banco", "Confere"])
        self.tab_sem = self._nova_tabela(["Data", "PDV", "Cartão", "Tipo", "Valor", "Estado", "Linha"])
        self._abas_titulo = [(self.tab_pend, "Pendências"), (self.tab_div, "Divergências"),
                             (self.tab_rel, "Relacionadas"), (self.tab_sem, "Sem autorização")]
        for tab, titulo in self._abas_titulo:
            self.abas.addTab(tab, titulo)
        pl.addWidget(self.abas, 1)
        raiz.addWidget(self.painel, 1)

        self.lbl_vazio = QLabel("O resultado aparece aqui depois de gerar o relatório: pendências com o motivo\n"
                                "provável, valores divergentes e todas as autorizações relacionadas.")
        self.lbl_vazio.setObjectName("tela_sub")
        self.lbl_vazio.setAlignment(Qt.AlignmentFlag.AlignCenter)
        raiz.addWidget(self.lbl_vazio, 1)

        self.painel.hide()
        self._atualizar_botoes()

    @staticmethod
    def _nova_tabela(colunas):
        t = _tabela(colunas)
        t.setSortingEnabled(False)
        return t

    # ── ações ──
    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def _atualizar_botoes(self, *_):
        prontos = bool(self.arq_transacoes.texto() and self.arq_conciliacao.texto())
        self.btn_gerar.setEnabled(prontos and not self.ocupado())
        self.btn_gerar.setToolTip("" if prontos else "Escolha o relatório de Transações e a conciliação")
        tem = bool(self._saida and os.path.exists(self._saida))
        self.btn_abrir.setVisible(tem)
        self.btn_pasta.setVisible(tem)

    def _dialogo_saida(self, sugestao: str) -> str:
        p, _ = QFileDialog.getSaveFileName(self, "Salvar relatório como", sugestao, "Excel (*.xlsx)")
        return p

    def _gerar_relatorio(self) -> None:
        if not self.btn_gerar.isEnabled():
            return
        pt, pc = self.arq_transacoes.texto(), self.arq_conciliacao.texto()
        saida = self._pedir_saida(os.path.join(os.path.dirname(pt), NOME_PADRAO))
        if not saida:
            return
        self.btn_gerar.setText("Gerando…")
        self.lbl_status.setText("Lendo os arquivos e cruzando as autorizações…")
        t = Tarefa(lambda: self._gerar(pt, pc, saida), self)
        t.pronto.connect(lambda res, saida=saida: self._pronto(res, saida))
        t.falhou.connect(self._falhou)
        t.finished.connect(self._fim)
        self._tarefa = t
        t.start()
        self._atualizar_botoes()

    def _fim(self) -> None:
        self.btn_gerar.setText("Gerar relatório")
        self._tarefa = None
        QTimer.singleShot(0, self._atualizar_botoes)

    def _falhou(self, msg: str) -> None:
        self.lbl_status.setText("Erro ao gerar o relatório.")
        if "Permission denied" in msg or "Errno 13" in msg:
            msg = "O arquivo de saída está aberto no Excel? Feche-o e tente de novo.\n\n" + msg
        QMessageBox.critical(self, "TEF Autorização", f"Não foi possível gerar o relatório:\n\n{msg}")

    def _pronto(self, res: dict, saida: str) -> None:
        self._saida = saida
        self.resultado = res
        self.lbl_status.setText(f"Relatório salvo em {saida}")
        self.mostrar(res)

    def _abrir(self, caminho: str) -> None:
        try:
            os.startfile(caminho)                    # Windows
        except (AttributeError, OSError) as e:
            QMessageBox.warning(self, "TEF Autorização", f"Não foi possível abrir:\n{e}")

    # ── resultado ──
    def mostrar(self, res: dict) -> None:
        self.ind["relacionadas"].definir(_n(res["relacionadas"]))
        self.ind["divergentes"].definir(_n(res["divergentes"]), ruim=bool(res["divergentes"]))
        self.ind["so_transacoes"].definir(_n(res["so_transacoes"]), ruim=bool(res["so_transacoes"]))
        self.ind["so_banco"].definir(_n(res["so_banco"]))
        self.ind["sem_autorizacao"].definir(_n(res["sem_autorizacao"]))

        pend = res.get("nao_relacionadas_linhas", [])
        rel = res.get("relacionadas_linhas", [])
        div = [ln for ln in rel if ln["confere"] != "OK"]
        sem = res.get("sem_autorizacao_linhas", [])

        linhas = []
        for ln in pend:
            g = regras.gravidade_pendencia(ln)
            linhas.append((COR_GRAVIDADE[g], [ROTULO_GRAVIDADE[g], ln["origem"], ln["auth"], ln["doc"],
                                              f"{_txt(ln['data'])} {_txt(ln['hora'])}".strip(), _txt(ln["terminal"]),
                                              _brl(ln["valor"]), ln["motivo"]]))
        self._preencher(self.tab_pend, linhas, negrito=0, direita={6}, dica=7)
        self._preencher(self.tab_div, [("pendente", [ln["auth"], ln["doc"], _txt(ln["data_tr"]),
                                                     _txt(ln["terminal"]), _brl(ln["valor_tr"]),
                                                     _brl(ln["valor_bk"]), _brl(ln["diferenca"])]) for ln in div],
                        negrito=6, direita={4, 5, 6})
        self._preencher(self.tab_rel, [("conciliado" if ln["confere"] == "OK" else "pendente",
                                        [ln["auth"], ln["doc"], _txt(ln["data_tr"]), _txt(ln["terminal"]),
                                         _txt(ln["cartao"]), _brl(ln["valor_tr"]), _brl(ln["valor_bk"]),
                                         "OK" if ln["confere"] == "OK" else "Diverge"]) for ln in rel],
                        negrito=7, direita={5, 6})
        self._preencher(self.tab_sem, [("ignorado", [_txt(t["data"]), _txt(t["pdv"]), _txt(t["cartao"]),
                                                     _txt(t["tipo"]), _brl(t["valor_n"]), _txt(t["estado"]),
                                                     _txt(t["linha"])]) for t in sem], direita={4})
        for (tab, titulo), n in zip(self._abas_titulo, (len(pend), len(div), len(rel), len(sem))):
            self.abas.setTabText(self.abas.indexOf(tab), f"{titulo} ({n})")
        # abre onde há o que olhar
        self.abas.setCurrentWidget(self.tab_pend if pend else (self.tab_div if div else self.tab_rel))
        self.painel.show()
        self.lbl_vazio.hide()

    @staticmethod
    def _preencher(tab, linhas, negrito=None, direita=(), dica=None) -> None:
        tab.setRowCount(len(linhas))
        for r, (status, valores) in enumerate(linhas):
            for c, v in enumerate(valores):
                it = _cell(_txt(v), status, negrito=(c == negrito),
                           alinhamento=DIREITA if c in direita else None)
                if c == dica:
                    it.setToolTip(_txt(v))
                tab.setItem(r, c, it)
        _ajustar_colunas(tab, largura_max=280)
