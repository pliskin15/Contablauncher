"""
ui_qt/ticketlog.py — Relatório Ticket Log em PyQt6, no padrão das conciliações do Prisma.

Regras: ticketlog.py (as mesmas da tela antiga): leitura das abas numéricas da Ticket Log e do
Razão Modelo I (crédito das contrapartidas xxxx-12/11/9), filtros de valor/status/período (preparar)
e a conciliação dia a dia (conciliar). A leitura roda em segundo plano; os filtros refazem a
conciliação na hora.
"""
from __future__ import annotations

import logging
import os
from datetime import date
from typing import Callable

import pandas as pd
from PyQt6.QtCore import Qt, QTimer, pyqtSignal
from PyQt6.QtWidgets import (
    QComboBox, QDialog, QFileDialog, QGroupBox, QHBoxLayout, QLabel, QMessageBox, QPushButton,
    QSplitter, QVBoxLayout, QWidget,
)

import ticketlog as regras
from compartilhado.conciliacao.tela_base import SeletorArquivo
from compartilhado.conciliacao.tela_comum import ROW_INDEX_ROLE, _ajustar_colunas, _btn, _cell, _label_secao, _tabela
from ui_qt.comum import Indicador, Tarefa

log = logging.getLogger(__name__)

FILTRO = "Excel (*.xlsx *.xlsm *.xls);;Todos (*.*)"
DIREITA = Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter
MESES = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]
MOSTRAR = ("Divergentes", "Todos", "OK")

# status do dia (regras.conciliar) → cor das conciliações do Prisma (mesma lógica de cor da tela antiga)
COR_STATUS = {"OK": "conciliado", "Falta no Razão": "pendente", "Só na Ticket": "pendente",
              "Razão a maior": "parcial", "Só no Razão": "parcial"}


def _brl(v) -> str:
    try:
        return regras._brl(float(v))
    except (TypeError, ValueError):
        return ""


def _txt(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    return str(v)


def ler_arquivos(p_ticket: str, p_razao: str) -> dict:
    ticket, avisos = regras.parse_ticket(p_ticket)
    razao = regras.parse_razao(p_razao)
    return {"ticket": ticket, "razao": razao, "avisos": avisos}


def dialogo_dia(d: date, ticket: pd.DataFrame, razao: pd.DataFrame, t_pend: pd.DataFrame,
                r_pend: pd.DataFrame, rotulo: str, parent=None) -> QDialog:
    """Todos os lançamentos do dia: Ticket em cima, Razão embaixo; sem par = destacado."""
    tk_d = ticket[ticket["data"] == d].sort_values(["aba", "linha"])
    rz_d = razao[razao["data"] == d].sort_values("linha")
    sem_t = {(r["aba"], r["linha"]) for r in t_pend.to_dict("records") if r["data"] == d}
    sem_r = {(r["filial"], r["linha"]) for r in r_pend.to_dict("records") if r["data"] == d}

    dlg = QDialog(parent)
    dlg.setWindowTitle(f"Lançamentos de {regras._dmy(d)} — Prisma")
    dlg.resize(1180, 680)
    lay = QVBoxLayout(dlg)
    lay.setContentsMargins(24, 20, 24, 18)
    lay.setSpacing(8)
    t = QLabel(f"Lançamentos de {regras._dmy(d)}")
    t.setObjectName("tela_titulo")
    lay.addWidget(t)
    tt, tr = float(tk_d["valor"].sum()), float(rz_d["valor"].sum())
    s = QLabel(f"Ticket ({rotulo}): {_brl(tt)}   ·   Razão: {_brl(tr)}   ·   Diferença: {_brl(tt - tr)}\n"
               "Linhas em vermelho: sem lançamento de mesmo valor do outro lado, no mesmo dia.")
    s.setObjectName("tela_sub")
    lay.addWidget(s)

    lay.addWidget(_label_secao(f"Relatório Ticket Log — {len(tk_d)} linha(s)"))
    ta = _tabela(["Aba", "Linha", "Lote", "Status", "Cliente", "Nota fiscal", "Valor bruto", rotulo])
    ta.setRowCount(len(tk_d))
    for i, r in enumerate(tk_d.to_dict("records")):
        st = "pendente" if (r["aba"], r["linha"]) in sem_t else "conciliado"
        vals = [r["aba"], r["linha"], r.get("lote"), r.get("status"), r.get("cliente"), r.get("nota"),
                _brl(r["bruto"]) if pd.notna(r.get("bruto")) else "", _brl(r["valor"])]
        for c, v in enumerate(vals):
            ta.setItem(i, c, _cell(_txt(v), st, negrito=(c == 7 and st == "pendente"),
                                   alinhamento=DIREITA if c >= 6 else None))
    _ajustar_colunas(ta, largura_max=320)
    lay.addWidget(ta, 1)

    lay.addWidget(_label_secao(f"Razão (crédito, contrapartida {regras._ROT_CP}) — {len(rz_d)} lançamento(s)"))
    tb = _tabela(["Filial", "Linha", "Doc.", "Conta partida", "Histórico", "Crédito"])
    tb.setRowCount(len(rz_d))
    for i, r in enumerate(rz_d.to_dict("records")):
        st = "pendente" if (r["filial"], r["linha"]) in sem_r else "conciliado"
        vals = [r["filial"], r["linha"], r["doc"], r["conta_partida"], r["historico"], _brl(r["valor"])]
        for c, v in enumerate(vals):
            it = _cell(_txt(v), st, negrito=(c == 5 and st == "pendente"), alinhamento=DIREITA if c == 5 else None)
            if c == 4:
                it.setToolTip(_txt(v))
            tb.setItem(i, c, it)
    _ajustar_colunas(tb, largura_max=520)
    lay.addWidget(tb, 1)

    rod = QHBoxLayout()
    rod.addStretch(1)
    fechar = QPushButton("Fechar")
    fechar.setDefault(True)
    fechar.clicked.connect(dlg.accept)
    rod.addWidget(fechar)
    lay.addLayout(rod)
    return dlg


class TelaTicketLog(QWidget):
    voltar = pyqtSignal()

    def __init__(self, ler: Callable[[str, str], dict] | None = None, parent=None):
        super().__init__(parent)
        self._ler = ler or ler_arquivos
        self._tarefa: Tarefa | None = None
        self._full: dict | None = None            # ticket/razao completos (da leitura)
        self.estado: dict = {}                    # dias, t_pend, r_pend, ticket, razao, rotulo
        self._montar()

    # ── layout ──
    def _montar(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(10)

        topo = QHBoxLayout()
        tt = QVBoxLayout()
        tt.setSpacing(2)
        t = QLabel("Relatório Ticket Log")
        t.setObjectName("tela_titulo")
        s = QLabel("Ticket Log (CNPJ GOODCARD) × Razão, dia a dia — o que está na Ticket e não foi achado no Razão")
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
        self.arq_ticket = SeletorArquivo("Ticket Log", FILTRO)
        self.arq_ticket._campo.setPlaceholderText("Relatório da Ticket Log (CNPJ GOODCARD) — abas com nome numérico")
        self.arq_razao = SeletorArquivo("Razão", FILTRO)
        self.arq_razao._campo.setPlaceholderText(f"Razão Modelo I — crédito das contrapartidas {regras._ROT_CP}")
        for a in (self.arq_ticket, self.arq_razao):
            a._campo.textChanged.connect(self._atualizar_botoes)
            gl.addWidget(a)
        op = QHBoxLayout()
        op.setSpacing(8)
        op.addSpacing(124)
        op.addWidget(self._rotulo("Valor da Ticket"))
        self.cb_valor = QComboBox()
        self.cb_valor.addItems(regras.VALORES)
        op.addWidget(self.cb_valor)
        op.addSpacing(8)
        op.addWidget(self._rotulo("Status do pagamento"))
        self.cb_status = QComboBox()
        self.cb_status.addItems(regras.STATUS_PAGAMENTO)
        op.addWidget(self.cb_status)
        op.addStretch(1)
        self.btn_exportar = _btn("Exportar Excel", largura=130)
        self.btn_exportar.setObjectName("btn_secundario")
        self.btn_exportar.clicked.connect(self._exportar)
        self.btn_conciliar = _btn("Conciliar", largura=130)
        self.btn_conciliar.clicked.connect(self._conciliar)
        op.addWidget(self.btn_exportar)
        op.addWidget(self.btn_conciliar)
        gl.addLayout(op)
        self.lbl_avisos = QLabel()
        self.lbl_avisos.setObjectName("tela_sub")
        self.lbl_avisos.setWordWrap(True)
        self.lbl_avisos.hide()
        gl.addWidget(self.lbl_avisos)
        raiz.addWidget(grp)
        self.cb_valor.currentIndexChanged.connect(self.recalcular)
        self.cb_status.currentIndexChanged.connect(self.recalcular)

        # resultado
        self.painel = QWidget()
        pl = QVBoxLayout(self.painel)
        pl.setContentsMargins(0, 0, 0, 0)
        pl.setSpacing(10)
        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {k: Indicador(r) for k, r in [
            ("ticket", "Total Ticket Log"), ("razao", f"Total Razão ({regras._ROT_CP})"), ("dif", "Diferença"),
            ("dias", "Dias divergentes"), ("sem", "Ticket sem Razão")]}
        for w in self.ind.values():
            kp.addWidget(w, 1)
        pl.addLayout(kp)

        fl = QHBoxLayout()
        fl.setSpacing(8)
        fl.addWidget(_label_secao("Dia a dia"))
        fl.addStretch(1)
        fl.addWidget(self._rotulo("Mostrar"))
        self.cb_mostrar = QComboBox()
        self.cb_mostrar.addItems(MOSTRAR)
        self.cb_mostrar.currentIndexChanged.connect(self._preencher_dias)
        fl.addWidget(self.cb_mostrar)
        fl.addWidget(self._rotulo("Ano"))
        self.cb_ano = QComboBox()
        self.cb_ano.addItem("Todos", None)
        fl.addWidget(self.cb_ano)
        fl.addWidget(self._rotulo("Mês"))
        self.cb_mes = QComboBox()
        self.cb_mes.addItem("Todos", None)
        for i, m in enumerate(MESES, start=1):
            self.cb_mes.addItem(f"{i:02d} · {m}", i)
        fl.addWidget(self.cb_mes)
        self.cb_ano.currentIndexChanged.connect(self.recalcular)
        self.cb_mes.currentIndexChanged.connect(self.recalcular)
        pl.addLayout(fl)

        div = QSplitter(Qt.Orientation.Vertical)
        div.setChildrenCollapsible(False)
        self.tab_dias = _tabela(["Data", "Ticket Log", f"Razão ({regras._ROT_CP})", "Diferença", "Status",
                                 "Qtd Ticket", "Qtd Razão"])
        self.tab_dias.itemSelectionChanged.connect(self._mostrar_detalhe)
        self.tab_dias.itemDoubleClicked.connect(lambda *_: self.abrir_dia())
        self.tab_dias.setToolTip("Duplo clique: todos os lançamentos do dia")
        div.addWidget(self.tab_dias)

        baixo = QWidget()
        bl = QVBoxLayout(baixo)
        bl.setContentsMargins(0, 6, 0, 0)
        bl.setSpacing(6)
        dl = QHBoxLayout()
        self.lbl_det = QLabel("Selecione um dia para ver as linhas sem par.")
        self.lbl_det.setObjectName("grupo_titulo")
        dl.addWidget(self.lbl_det, 1)
        self.btn_dia = _btn("Ver lançamentos do dia", largura=180)
        self.btn_dia.setObjectName("btn_secundario")
        self.btn_dia.clicked.connect(self.abrir_dia)
        dl.addWidget(self.btn_dia)
        bl.addLayout(dl)
        self.tab_det = _tabela(["Origem", "Valor", "Aba / Linha", "Histórico / Doc."])
        bl.addWidget(self.tab_det, 1)
        div.addWidget(baixo)
        div.setSizes([360, 220])
        pl.addWidget(div, 1)
        raiz.addWidget(self.painel, 1)

        self.lbl_vazio = QLabel("Escolha o relatório da Ticket Log e o Razão e clique em Conciliar.\n"
                                "O resultado aparece aqui, dia a dia, com as linhas que ficaram sem par.")
        self.lbl_vazio.setObjectName("tela_sub")
        self.lbl_vazio.setAlignment(Qt.AlignmentFlag.AlignCenter)
        raiz.addWidget(self.lbl_vazio, 1)

        self.lbl_status = QLabel("Selecione os dois arquivos e clique em Conciliar.")
        self.lbl_status.setObjectName("tela_sub")
        raiz.addWidget(self.lbl_status)

        self.painel.hide()
        self._atualizar_botoes()

    @staticmethod
    def _rotulo(txt: str) -> QLabel:
        lb = QLabel(txt)
        lb.setObjectName("label_sec")
        return lb

    # ── leitura ──
    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def _atualizar_botoes(self, *_):
        prontos = bool(self.arq_ticket.texto() and self.arq_razao.texto())
        self.btn_conciliar.setEnabled(prontos and not self.ocupado())
        self.btn_conciliar.setToolTip("" if prontos else "Escolha o relatório da Ticket Log e o Razão")
        self.btn_exportar.setEnabled(bool(self.estado.get("dias")) and not self.ocupado())
        sel = self._dia_selecionado() is not None
        self.btn_dia.setEnabled(sel)

    def _conciliar(self) -> None:
        if not self.btn_conciliar.isEnabled():
            return
        pt, pr = self.arq_ticket.texto(), self.arq_razao.texto()
        self.btn_conciliar.setText("Lendo…")
        self.lbl_status.setText("Lendo os arquivos…")
        t = Tarefa(lambda: self._ler(pt, pr), self)
        t.pronto.connect(self._lido)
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
        QMessageBox.critical(self, "Relatório Ticket Log", msg)

    def _lido(self, res: dict) -> None:
        self._full = res
        anos = regras.anos_disponiveis(res["ticket"], res["razao"])
        for cb in (self.cb_ano, self.cb_mes):
            cb.blockSignals(True)
        self.cb_ano.clear()
        self.cb_ano.addItem("Todos", None)
        for a in anos:
            self.cb_ano.addItem(str(a), a)
        self.cb_mes.setCurrentIndex(0)
        for cb in (self.cb_ano, self.cb_mes):
            cb.blockSignals(False)
        av = res.get("avisos") or []
        self.lbl_avisos.setText("Avisos da leitura: " + "  ·  ".join(av[:15]) if av else "")
        self.lbl_avisos.setVisible(bool(av))
        self.recalcular()

    # ── conciliação (refeita a cada filtro) ──
    def recalcular(self, *_):
        if self._full is None:
            return
        ano, mes = self.cb_ano.currentData(), self.cb_mes.currentData()
        ticket, razao, rot, aviso = regras.preparar(self._full["ticket"], self._full["razao"],
                                                    self.cb_valor.currentText(), self.cb_status.currentText(),
                                                    ano, mes)
        if aviso:
            self.cb_valor.blockSignals(True)
            self.cb_valor.setCurrentText(rot)
            self.cb_valor.blockSignals(False)
            QMessageBox.information(self, "Relatório Ticket Log", aviso)
        dias, t_pend, r_pend = regras.conciliar(ticket, razao)
        self.estado = {"dias": dias, "t_pend": t_pend, "r_pend": r_pend, "ticket": ticket, "razao": razao,
                       "rotulo": rot}

        tt, tr = float(ticket["valor"].sum()), float(razao["valor"].sum())
        n_div = sum(1 for x in dias if x["status"] != "OK")
        self.ind["ticket"].definir(_brl(tt), rotulo=f"Total Ticket Log ({rot})")
        self.ind["razao"].definir(_brl(tr))
        self.ind["dif"].definir(_brl(tt - tr), ruim=abs(tt - tr) > regras.TOL)
        self.ind["dias"].definir(f"{n_div} / {len(dias)}", ruim=bool(n_div))
        self.ind["sem"].definir(f"{len(t_pend)} · {_brl(float(t_pend['valor'].sum()))}", ruim=bool(len(t_pend)))
        curto = rot.replace("Valor ", "").replace("de ", "")
        self.tab_dias.horizontalHeaderItem(1).setText(f"Ticket Log ({curto})")
        self._preencher_dias()
        self.painel.show()
        self.lbl_vazio.hide()
        per = " ".join(p for p in (self.cb_mes.currentText() if mes else "", str(ano) if ano else "") if p) \
            or "todo o período"
        n_av = len(self._full.get("avisos") or [])
        self.lbl_status.setText(f"{per}: {len(dias)} dia(s), {len(ticket)} linha(s) da Ticket, "
                                f"{len(razao)} lançamento(s) do Razão." + (f"  {n_av} aviso(s) na leitura." if n_av else ""))
        self._atualizar_botoes()

    def _dias_visiveis(self) -> list[int]:
        f = self.cb_mostrar.currentText()
        return [i for i, x in enumerate(self.estado.get("dias", []))
                if f == "Todos" or (f == "OK") == (x["status"] == "OK")]

    def _preencher_dias(self, *_):
        dias = self.estado.get("dias", [])
        idx = self._dias_visiveis()
        t = self.tab_dias
        t.setRowCount(len(idx))
        for lin, i in enumerate(idx):
            x = dias[i]
            st = COR_STATUS.get(x["status"], "parcial")
            vals = [regras._dmy(x["data"]), _brl(x["ticket"]), _brl(x["razao"]), _brl(x["dif"]), x["status"],
                    x["qtd_ticket"], x["qtd_razao"]]
            for c, v in enumerate(vals):
                it = _cell(_txt(v), st, negrito=(c == 4), alinhamento=DIREITA if c in (1, 2, 3, 5, 6) else None)
                if c == 0:
                    it.setData(ROW_INDEX_ROLE, i)
                t.setItem(lin, c, it)
        _ajustar_colunas(t, largura_max=220)
        if idx:
            t.selectRow(0)
        else:
            self._mostrar_detalhe()

    def _dia_selecionado(self) -> date | None:
        linhas = self.tab_dias.selectionModel().selectedRows() if self.tab_dias.selectionModel() else []
        if not linhas:
            return None
        it = self.tab_dias.item(linhas[0].row(), 0)
        i = None if it is None else it.data(ROW_INDEX_ROLE)
        return None if i is None else self.estado["dias"][i]["data"]

    def _mostrar_detalhe(self) -> None:
        d = self._dia_selecionado()
        self._atualizar_botoes()
        td = self.tab_det
        if d is None or self.estado.get("t_pend") is None:
            td.setRowCount(0)
            self.lbl_det.setText("Selecione um dia para ver as linhas sem par." if self.estado.get("dias")
                                 else "Nenhum dia com esse filtro.")
            return
        tp = self.estado["t_pend"][self.estado["t_pend"]["data"] == d]
        rp = self.estado["r_pend"][self.estado["r_pend"]["data"] == d]
        self.lbl_det.setText(f"{regras._dmy(d)} — {len(tp)} linha(s) da Ticket sem par no Razão · "
                             f"{len(rp)} lançamento(s) do Razão sem par na Ticket")
        linhas = [("pendente", ["Ticket sem Razão", _brl(r["valor"]), f"{r['aba']} / {r['linha']}", ""])
                  for r in tp.to_dict("records")]
        linhas += [("parcial", ["Razão sem Ticket", _brl(r["valor"]), f"{r['filial']} / {r['linha']}",
                                f"{_txt(r['doc'])}  {_txt(r['historico'])}".strip()]) for r in rp.to_dict("records")]
        td.setRowCount(len(linhas))
        for i, (st, vals) in enumerate(linhas):
            for c, v in enumerate(vals):
                it = _cell(v, st, negrito=(c == 0), alinhamento=DIREITA if c == 1 else None)
                if c == 3:
                    it.setToolTip(v)
                td.setItem(i, c, it)
        _ajustar_colunas(td, largura_max=260)

    def abrir_dia(self) -> None:
        d = self._dia_selecionado()
        if d is None:
            return
        e = self.estado
        dialogo_dia(d, e["ticket"], e["razao"], e["t_pend"], e["r_pend"], e["rotulo"], self).exec()

    # ── exportação ──
    def _exportar(self) -> None:
        e = self.estado
        if not e.get("dias"):
            return
        sug = os.path.join(os.path.dirname(self.arq_ticket.texto()), "relatorio_ticketlog.xlsx")
        p, _ = QFileDialog.getSaveFileName(self, "Salvar relatório", sug, "Excel (*.xlsx)")
        if not p:
            return
        try:
            regras.exportar_excel(e["dias"], e["t_pend"], e["r_pend"], e["ticket"], e["razao"], p, e["rotulo"])
        except PermissionError:
            QMessageBox.critical(self, "Exportar Excel", "Não foi possível gravar o arquivo.\n"
                                 "Se ele estiver aberto no Excel, feche-o e tente novamente.")
            return
        except Exception as ex:                      # noqa: BLE001
            QMessageBox.critical(self, "Erro ao exportar", str(ex))
            return
        self.lbl_status.setText(f"Relatório salvo em {p}")
        if QMessageBox.question(self, "Exportar Excel", "Relatório salvo.\nDeseja abrir o arquivo?") \
                == QMessageBox.StandardButton.Yes:
            try:
                os.startfile(p)                      # Windows
            except (AttributeError, OSError) as ex:
                QMessageBox.warning(self, "Exportar Excel", f"Não foi possível abrir:\n{ex}")
