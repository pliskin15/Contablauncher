"""
ui_qt/energia.py — Conciliação de Energia em PyQt6, no padrão das conciliações do Prisma.

Regras: energia_regras.py (as mesmas da tela antiga). Por filial: X (débitos do Razão) − Y (TOTAL FILIAL
do relatório de NF em PDF) − Z (débitos da conta partida xx-1365); OK quando a sobra é menor que R$ 0,02.
A leitura (Excel + PDF) roda em segundo plano.
"""
from __future__ import annotations

import logging
import os
from typing import Callable

from PyQt6.QtCore import Qt, QTimer, pyqtSignal
from PyQt6.QtWidgets import (
    QComboBox, QFileDialog, QGroupBox, QHBoxLayout, QLabel, QLineEdit, QMessageBox, QVBoxLayout, QWidget,
)

import energia_regras as regras
from compartilhado.conciliacao.tela_base import SeletorArquivo
from compartilhado.conciliacao.tela_comum import _ajustar_colunas, _badge, _btn, _cell, _label_secao, _tabela
from ui_qt.comum import Indicador, Tarefa

log = logging.getLogger(__name__)

DIREITA = Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter
COR_TAG = {"ok": "conciliado", "diverg": "pendente", "sem_pdf": "parcial", "sem_raz": "ignorado"}
ROTULO_TAG = {"ok": "OK", "diverg": "Divergência", "sem_pdf": "Sem PDF", "sem_raz": "Sem Razão"}
CHIP_TAG = {"ok": "ok", "diverg": "ruim"}
CHIP_TXT = {"ok": "OK", "diverg": "divergente(s)", "sem_pdf": "sem PDF", "sem_raz": "sem Razão"}
COLUNAS = ["Filial", "X — Razão", "Y — PDF", "Z — Cta 1365", "X − Y − Z", "Status"]
CHAVES = ["filial", "x_razao", "y_pdf", "z_1365", "resultado", "tag"]


def _brl(v) -> str:
    v = round(float(v), 2) + 0.0                 # sem "R$ -0,00" (sobra de centavos de arredondamento)
    return "R$ " + f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


class TelaEnergia(QWidget):
    voltar = pyqtSignal()

    def __init__(self, conciliar: Callable[[str, str], dict] | None = None, parent=None):
        super().__init__(parent)
        self._conciliar_fn = conciliar or regras.conciliar_arquivos
        self._tarefa: Tarefa | None = None
        self.rows: list[dict] = []
        self._ordem = (None, False)              # (coluna, decrescente)
        self._montar()

    # ── layout ──
    def _montar(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(10)

        topo = QHBoxLayout()
        tt = QVBoxLayout()
        tt.setSpacing(2)
        t = QLabel("Conciliação de Energia")
        t.setObjectName("tela_titulo")
        s = QLabel("Razão × Relatório de NF (PDF) por filial:  X (Razão) − Y (PDF) − Z (conta 1365) = 0")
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
        self.arq_razao = SeletorArquivo("Razão", "Excel (*.xlsx *.xls);;Todos (*.*)")
        self.arq_razao._campo.setPlaceholderText("Razão Modelo I da conta de energia (uma aba por filial)")
        self.arq_pdf = SeletorArquivo("Relatório de NF", "PDF (*.pdf);;Todos (*.*)")
        self.arq_pdf._campo.setPlaceholderText("Relatório de notas fiscais de energia em PDF (TOTAL FILIAL)")
        for a in (self.arq_razao, self.arq_pdf):
            a._campo.textChanged.connect(self._atualizar_botoes)
            gl.addWidget(a)
        ac = QHBoxLayout()
        self.lbl_status = QLabel("Selecione os dois arquivos e clique em Conciliar.")
        self.lbl_status.setObjectName("tela_sub")
        self.lbl_status.setWordWrap(True)
        ac.addWidget(self.lbl_status, 1)
        self.btn_exportar = _btn("Exportar Excel", largura=130)
        self.btn_exportar.setObjectName("btn_secundario")
        self.btn_exportar.clicked.connect(self._exportar)
        self.btn_conciliar = _btn("Conciliar", largura=130)
        self.btn_conciliar.clicked.connect(self._conciliar)
        ac.addWidget(self.btn_exportar)
        ac.addWidget(self.btn_conciliar)
        gl.addLayout(ac)
        raiz.addWidget(grp)

        self.painel = QWidget()
        pl = QVBoxLayout(self.painel)
        pl.setContentsMargins(0, 0, 0, 0)
        pl.setSpacing(10)
        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {
            "x": Indicador("Total X — Razão", "Soma dos débitos do Razão"),
            "y": Indicador("Total Y — PDF", "Soma do TOTAL FILIAL do relatório de NF"),
            "z": Indicador("Total Z — Cta 1365", "Débitos com conta partida xx-1365"),
            "res": Indicador("Resultado X − Y − Z", "Zerado quando tudo confere"),
            "ok": Indicador("Filiais OK"),
        }
        for w in self.ind.values():
            kp.addWidget(w, 1)
        pl.addLayout(kp)

        fl = QHBoxLayout()
        fl.setSpacing(6)
        fl.addWidget(_label_secao("Filiais"))
        fl.addSpacing(6)
        self.chips = {tag: _badge("", CHIP_TAG.get(tag, "neutro")) for tag in ROTULO_TAG}
        for c in self.chips.values():
            fl.addWidget(c)
        fl.addStretch(1)
        self.cb_status = QComboBox()
        self.cb_status.addItem("Todos os status", None)
        for tag, rot in ROTULO_TAG.items():
            self.cb_status.addItem(rot, tag)
        self.cb_status.currentIndexChanged.connect(self._preencher)
        fl.addWidget(self.cb_status)
        self.busca = QLineEdit()
        self.busca.setPlaceholderText("Buscar filial…")
        self.busca.setClearButtonEnabled(True)
        self.busca.setFixedHeight(34)
        self.busca.setFixedWidth(180)
        self.busca.textChanged.connect(self._preencher)
        fl.addWidget(self.busca)
        pl.addLayout(fl)

        self.tabela = _tabela(COLUNAS)
        self.tabela.horizontalHeader().setSectionsClickable(True)
        self.tabela.horizontalHeader().sectionClicked.connect(self._ordenar)
        self.tabela.horizontalHeader().setToolTip("Clique no título da coluna para ordenar")
        pl.addWidget(self.tabela, 1)
        self.lbl_nada = QLabel("Nenhuma filial com esse filtro.")
        self.lbl_nada.setObjectName("tela_sub")
        self.lbl_nada.setAlignment(Qt.AlignmentFlag.AlignCenter)
        pl.addWidget(self.lbl_nada)
        raiz.addWidget(self.painel, 1)

        self.lbl_vazio = QLabel("Escolha o Razão e o relatório de NF em PDF e clique em Conciliar.\n"
                                "O resultado aparece aqui, filial por filial.")
        self.lbl_vazio.setObjectName("tela_sub")
        self.lbl_vazio.setAlignment(Qt.AlignmentFlag.AlignCenter)
        raiz.addWidget(self.lbl_vazio, 1)
        self.painel.hide()
        self._atualizar_botoes()

    # ── ações ──
    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def _atualizar_botoes(self, *_):
        prontos = bool(self.arq_razao.texto() and self.arq_pdf.texto())
        self.btn_conciliar.setEnabled(prontos and not self.ocupado())
        self.btn_conciliar.setToolTip("" if prontos else "Escolha o Razão e o relatório de NF em PDF")
        self.btn_exportar.setEnabled(bool(self.rows) and not self.ocupado())

    def _conciliar(self) -> None:
        if not self.btn_conciliar.isEnabled():
            return
        pr, pp = self.arq_razao.texto(), self.arq_pdf.texto()
        self.btn_conciliar.setText("Conciliando…")
        self.lbl_status.setText("Lendo o Razão e o PDF…")
        t = Tarefa(lambda: self._conciliar_fn(pr, pp), self)
        t.pronto.connect(self.mostrar)
        t.falhou.connect(self._falhou)
        t.finished.connect(self._fim)
        self._tarefa = t
        t.start()
        self._atualizar_botoes()

    def _fim(self) -> None:
        self.btn_conciliar.setText("Conciliar")
        self._tarefa = None
        QTimer.singleShot(0, self._atualizar_botoes)

    def _falhou(self, msg: str) -> None:
        self.lbl_status.setText("Erro no processamento.")
        QMessageBox.critical(self, "Conciliação de Energia", msg)

    def mostrar(self, res: dict) -> None:
        self.rows = res["rows"]
        r = res["resumo"]
        self.ind["x"].definir(_brl(r["x"]))
        self.ind["y"].definir(_brl(r["y"]))
        self.ind["z"].definir(_brl(r["z"]))
        self.ind["res"].definir(_brl(r["resultado"]), ruim=abs(r["resultado"]) >= regras.TOL_TOTAL)
        self.ind["ok"].definir(f"{r['ok']} / {r['filiais']}", ruim=r["ok"] < r["filiais"])
        cont = {"ok": r["ok"], "diverg": r["diverg"], "sem_pdf": r["sem_pdf"], "sem_raz": r["sem_raz"]}
        for tag, chip in self.chips.items():
            chip.setText(f"{cont[tag]} {CHIP_TXT[tag]}")
            chip.setVisible(cont[tag] > 0 or tag in ("ok", "diverg"))
        self._ordem = (None, False)
        self._preencher()
        self.painel.show()
        self.lbl_vazio.hide()
        self.lbl_status.setText(f"Conciliação concluída — {r['filiais']} filiais processadas.")
        self._atualizar_botoes()

    def _ordenar(self, col: int) -> None:
        atual, desc = self._ordem
        self._ordem = (col, not desc if atual == col else False)
        self._preencher()

    def _visiveis(self) -> list[dict]:
        tag = self.cb_status.currentData()
        termo = self.busca.text().strip().lower()
        rows = [r for r in self.rows if (not tag or r["tag"] == tag) and (not termo or termo in str(r["filial"]).lower())]
        col, desc = self._ordem
        if col is not None:
            chave = CHAVES[col]
            rows.sort(key=(lambda r: ROTULO_TAG[r["tag"]]) if chave == "tag" else (lambda r: r[chave]), reverse=desc)
        return rows

    def _preencher(self, *_):
        rows = self._visiveis()
        t = self.tabela
        t.setRowCount(len(rows))
        for i, r in enumerate(rows):
            st = COR_TAG[r["tag"]]
            vals = [str(r["filial"]), _brl(r["x_razao"]), _brl(r["y_pdf"]), _brl(r["z_1365"]),
                    _brl(r["resultado"]), ROTULO_TAG[r["tag"]]]
            for c, v in enumerate(vals):
                t.setItem(i, c, _cell(v, st, negrito=(c == 5), alinhamento=DIREITA if 1 <= c <= 4 else None))
        _ajustar_colunas(t, largura_max=200, largura_min=110)
        col, desc = self._ordem
        h = t.horizontalHeader()
        h.setSortIndicatorShown(col is not None)
        if col is not None:
            h.setSortIndicator(col, Qt.SortOrder.DescendingOrder if desc else Qt.SortOrder.AscendingOrder)
        self.lbl_nada.setVisible(bool(self.rows) and not rows)

    def _exportar(self) -> None:
        if not self.rows:
            return
        sug = os.path.join(os.path.dirname(self.arq_razao.texto()), "conciliacao_energia.xlsx")
        p, _ = QFileDialog.getSaveFileName(self, "Salvar relatório", sug, "Excel (*.xlsx)")
        if not p:
            return
        try:
            regras.exportar_excel(self.rows, p)
        except PermissionError:
            QMessageBox.critical(self, "Exportar Excel", "Não foi possível gravar o arquivo.\n"
                                 "Se ele estiver aberto no Excel, feche-o e tente novamente.")
            return
        except Exception as e:                       # noqa: BLE001
            QMessageBox.critical(self, "Erro ao exportar", str(e))
            return
        self.lbl_status.setText(f"Relatório salvo em {p}")
        if QMessageBox.question(self, "Exportar Excel", "Relatório salvo.\nDeseja abrir o arquivo?") \
                == QMessageBox.StandardButton.Yes:
            try:
                os.startfile(p)                      # Windows
            except (AttributeError, OSError) as e:
                QMessageBox.warning(self, "Exportar Excel", f"Não foi possível abrir:\n{e}")
