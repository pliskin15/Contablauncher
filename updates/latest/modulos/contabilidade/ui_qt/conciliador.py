"""
ui_qt/conciliador.py — Conciliador de Contas e Livro Entrada em PyQt6, no padrão das conciliações do Prisma.

Duas ferramentas, como no painel antigo (agora em guias internas):
    Contas 989 / 1677   — regras em conciliador/regras_contas.py (motor, perfis, confronto, Excel)
    Livro de Entrada    — regras em conciliador/regras_livro.py (PDF do livro × razão da conta 446)

Os perfis salvos continuam os mesmos (~/.conciliador_989/perfis): o que foi salvo na tela antiga abre
aqui e vice-versa.
"""
from __future__ import annotations

import os
from datetime import date
from typing import Callable

from PyQt6.QtCore import Qt, QTimer, pyqtSignal
from PyQt6.QtWidgets import (
    QAbstractItemView, QButtonGroup, QCheckBox, QComboBox, QDialog, QFileDialog, QFrame, QGroupBox, QHBoxLayout, QInputDialog,
    QLabel, QLineEdit, QListWidget, QListWidgetItem, QMessageBox, QPushButton, QScrollArea, QSplitter,
    QTabWidget, QToolButton, QVBoxLayout, QWidget,
)

from compartilhado.conciliacao.tela_base import SeletorArquivo
from compartilhado.conciliacao.tela_comum import ROW_INDEX_ROLE, _ajustar_colunas, _btn, _cell, _label_secao, _tabela
from conciliador import regras_contas as rc
from conciliador import regras_livro as rl
from ui_qt.comum import DIREITA, Indicador, Tarefa, brl, cabecalho, rotulo, texto_mudo

CONFRONTO = "CONFRONTO"
METODO = {"AUTO_1x1": "Automático 1 × 1", "AUTO_Nx1": "Automático 1 × N", "AUTO_MxN": "Automático M × N",
          "MANUAL": "Manual", "CONFRONTO_989": "Confronto com a 989", "CONFRONTO_1677": "Confronto com a 1677"}


def _txt(v) -> str:
    if v is None:
        return ""
    s = str(v).strip()
    return "" if s.lower() in ("nan", "none", "nat") else s


def _num(v) -> str:
    return f"{v:,}".replace(",", ".")


# ─────────────────────────────────────────────────────────────────────────────
# Diálogo de perfis (abrir / excluir / escolher para o confronto)
# ─────────────────────────────────────────────────────────────────────────────
class DialogoPerfis(QDialog):
    def __init__(self, conta: str, titulo: str, permite_excluir: bool = True, parent=None):
        super().__init__(parent)
        self.conta = conta
        self.escolhido: dict | None = None
        self.setWindowTitle(f"{titulo} — Prisma")
        self.resize(640, 420)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(24, 20, 24, 18)
        lay.setSpacing(8)
        t = QLabel(titulo)
        t.setObjectName("tela_titulo")
        lay.addWidget(t)
        lay.addWidget(texto_mudo(f"Perfis salvos da conta {conta}. Duplo clique para abrir."))
        self.lista = QListWidget()
        self.lista.itemDoubleClicked.connect(lambda *_: self._ok())
        lay.addWidget(self.lista, 1)
        rod = QHBoxLayout()
        self.btn_excluir = QPushButton("Excluir")
        self.btn_excluir.setObjectName("btn_perigo")
        self.btn_excluir.clicked.connect(self._excluir)
        self.btn_excluir.setVisible(permite_excluir)
        rod.addWidget(self.btn_excluir)
        rod.addStretch(1)
        cancelar = QPushButton("Cancelar")
        cancelar.setObjectName("btn_secundario")
        cancelar.clicked.connect(self.reject)
        self.btn_ok = QPushButton("Abrir" if permite_excluir else "Selecionar")
        self.btn_ok.setDefault(True)
        self.btn_ok.clicked.connect(self._ok)
        rod.addWidget(cancelar)
        rod.addWidget(self.btn_ok)
        lay.addLayout(rod)
        self._preencher()

    def _preencher(self) -> None:
        self.lista.clear()
        self._entradas = rc.perfis_da_conta(self.conta)
        for e in self._entradas:
            it = QListWidgetItem(f"{e.get('nome_empresa', '?')}\n"
                                 f"origem: {e.get('arquivo_origem') or '—'}  ·  salvo em "
                                 f"{e.get('data_ultima_gravacao', '—')}  ·  {e.get('n_deb', 0)} déb. / "
                                 f"{e.get('n_cred', 0)} créd. / {e.get('n_grupos', 0)} grupos")
            self.lista.addItem(it)
        if self._entradas:
            self.lista.setCurrentRow(0)
        self.btn_ok.setEnabled(bool(self._entradas))
        self.btn_excluir.setEnabled(bool(self._entradas))

    def _ok(self) -> None:
        i = self.lista.currentRow()
        if 0 <= i < len(self._entradas):
            self.escolhido = self._entradas[i]
            self.accept()

    def _excluir(self) -> None:
        i = self.lista.currentRow()
        if not 0 <= i < len(self._entradas):
            return
        e = self._entradas[i]
        if QMessageBox.question(self, "Excluir perfil",
                                f"Excluir permanentemente o perfil “{e.get('nome_empresa')}” (conta {self.conta})?\n"
                                "Essa ação não pode ser desfeita.") != QMessageBox.StandardButton.Yes:
            return
        try:
            rc.excluir_perfil(e, self.conta)
        except OSError as ex:
            QMessageBox.critical(self, "Excluir perfil", str(ex))
        self._preencher()


def escolher_perfil(conta: str, titulo: str, permite_excluir: bool, parent) -> dict | None:
    if not rc.perfis_da_conta(conta):
        QMessageBox.information(parent, "Perfis", f"Nenhum perfil salvo para a conta {conta} ainda."
                                + ("" if permite_excluir else f"\nSalve o progresso da conta {conta} antes de confrontar."))
        return None
    dlg = DialogoPerfis(conta, titulo, permite_excluir, parent)
    return dlg.escolhido if dlg.exec() else None


# ─────────────────────────────────────────────────────────────────────────────
# Painel de lançamentos (Débitos ou Créditos)
# ─────────────────────────────────────────────────────────────────────────────
class PainelLancamentos(QFrame):
    """Filtros (dia, todos os dias, status, faixa de valor) + tabela. Clicar numa linha pendente marca/
    desmarca para a conciliação manual; em qualquer linha, mostra o detalhe."""
    mudou = pyqtSignal()
    clicado = pyqtSignal(str)          # _ID

    def __init__(self, tipo: str, titulo: str, parent=None):
        super().__init__(parent)
        self.tipo = tipo                 # 'deb' | 'cred'
        self.setObjectName("card")
        self.df = None
        self.sel: list[str] = []
        self._datas: list[date] = []
        self._ids: list[str] = []
        lay = QVBoxLayout(self)
        lay.setContentsMargins(12, 10, 12, 10)
        lay.setSpacing(6)
        topo = QHBoxLayout()
        topo.addWidget(_label_secao(titulo))
        topo.addStretch(1)
        self.lbl_cont = texto_mudo()
        self.lbl_cont.setWordWrap(False)
        topo.addWidget(self.lbl_cont)
        lay.addLayout(topo)

        f1 = QHBoxLayout()
        f1.setSpacing(4)
        self.btn_ant = self._seta("", "Dia anterior", -1)
        self.cb_dia = QComboBox()
        self.cb_dia.setMinimumWidth(150)
        self.cb_dia.currentIndexChanged.connect(self._mudou)
        self.btn_prox = self._seta("", "Próximo dia", 1)
        f1.addWidget(self.btn_ant)
        f1.addWidget(self.cb_dia)
        f1.addWidget(self.btn_prox)
        self.chk_todos = QCheckBox("Todos os dias")
        self.chk_todos.toggled.connect(self._mudou)
        f1.addSpacing(6)
        f1.addWidget(self.chk_todos)
        f1.addStretch(1)
        lay.addLayout(f1)

        f2 = QHBoxLayout()
        f2.setSpacing(6)
        self.cb_status = QComboBox()
        self.cb_status.addItems(["Todos", "Pendente", "Conciliado"])
        self.cb_status.setMinimumWidth(110)
        self.cb_status.currentIndexChanged.connect(self._mudou)
        f2.addWidget(self.cb_status)
        f2.addWidget(rotulo("Valor"))
        self.ed_min = QLineEdit()
        self.ed_max = QLineEdit()
        for ed, ph in ((self.ed_min, "mín."), (self.ed_max, "máx.")):
            ed.setPlaceholderText(ph)
            ed.setFixedWidth(80)
            ed.setFixedHeight(32)
            ed.editingFinished.connect(self._mudou)
        f2.addWidget(self.ed_min)
        f2.addWidget(QLabel("–"))
        f2.addWidget(self.ed_max)
        limpar = QToolButton()
        limpar.setText("")
        limpar.setObjectName("icone_tela")
        limpar.setToolTip("Limpar filtros")
        limpar.setFixedSize(32, 32)
        limpar.clicked.connect(self.limpar_filtros)
        f2.addWidget(limpar)
        f2.addStretch(1)
        lay.addLayout(f2)

        self.lbl_sel = QLabel()
        self.lbl_sel.setObjectName("grupo_titulo")
        lay.addWidget(self.lbl_sel)
        col_hist = "Histórico" if tipo == "deb" else "Histórico / cliente"
        col_lj = "Loja" if tipo == "deb" else "LJ"
        self.tabela = _tabela(["Data", "Valor", "Situação", "Doc", col_lj, col_hist])
        self.tabela.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        self.tabela.cellClicked.connect(self._clique)
        self.tabela.setToolTip("Clique para marcar/desmarcar uma linha pendente e ver o detalhe")
        lay.addWidget(self.tabela, 1)

    def _seta(self, glifo, dica, passo) -> QToolButton:
        b = QToolButton()
        b.setText(glifo)
        b.setObjectName("icone_tela")
        b.setToolTip(dica)
        b.setFixedSize(32, 32)
        b.clicked.connect(lambda: self._andar(passo))
        return b

    # ── dados ──
    def definir(self, df, dia: date | None, sel: list[str]) -> None:
        self.df = df
        self.sel = sel
        self._datas = sorted(df["DATA"].dt.date.unique()) if df is not None and len(df) else []
        self.cb_dia.blockSignals(True)
        self.cb_dia.clear()
        for d in self._datas:
            self.cb_dia.addItem(d.strftime("%d/%m/%Y"), d)
        if self._datas:
            self.cb_dia.setCurrentIndex(self._datas.index(dia) if dia in self._datas else 0)
        self.cb_dia.blockSignals(False)
        self.atualizar()

    def dia(self) -> date | None:
        return self.cb_dia.currentData()

    def limpar_filtros(self) -> None:
        for w in (self.cb_status, self.ed_min, self.ed_max, self.chk_todos):
            w.blockSignals(True)
        self.cb_status.setCurrentIndex(0)
        self.ed_min.clear()
        self.ed_max.clear()
        self.chk_todos.setChecked(False)
        for w in (self.cb_status, self.ed_min, self.ed_max, self.chk_todos):
            w.blockSignals(False)
        self._mudou()

    def _andar(self, passo: int) -> None:
        i = self.cb_dia.currentIndex() + passo
        if 0 <= i < self.cb_dia.count():
            self.cb_dia.setCurrentIndex(i)

    def _mudou(self, *_):
        self.atualizar()
        self.mudou.emit()

    def atualizar(self) -> None:
        t = self.tabela
        self.cb_dia.setEnabled(not self.chk_todos.isChecked() and bool(self._datas))
        i = self.cb_dia.currentIndex()
        self.btn_ant.setEnabled(not self.chk_todos.isChecked() and i > 0)
        self.btn_prox.setEnabled(not self.chk_todos.isChecked() and 0 <= i < self.cb_dia.count() - 1)
        if self.df is None:
            t.setRowCount(0)
            self.lbl_cont.setText("")
            self.lbl_sel.setText("")
            return
        sub = rc.filtrar(self.df, None if self.chk_todos.isChecked() else self.dia(), self.cb_status.currentText(),
                         rc.parse_valor(self.ed_min.text()), rc.parse_valor(self.ed_max.text()))
        self._ids = list(sub["_ID"])
        col_lj = "LJ_DEB" if self.tipo == "deb" else "LJ_NUM"
        t.setRowCount(len(sub))
        for r, row in enumerate(sub.to_dict("records")):
            conc = row["_STATUS"] == "CONCILIADO"
            marcado = row["_ID"] in self.sel
            st = "conciliado" if conc else ("outra_conta" if marcado else "pendente")
            sit = f"Conciliado · {row['_GRUPO']}" if conc else ("Selecionado" if marcado else "Pendente")
            hist = _txt(row.get("HISTORICO"))
            if "_CONTA_ORIGEM" in row and _txt(row.get("_CONTA_ORIGEM")):
                hist = f"[{row['_CONTA_ORIGEM']}] {hist}"
            vals = [row["DATA"].strftime("%d/%m/%Y"), brl(row["VALOR_ORIG"]), sit, _txt(row.get("DOC_RNO")),
                    _txt(row.get(col_lj)), hist]
            for c, v in enumerate(vals):
                it = _cell(v, st, negrito=(c == 2), alinhamento=DIREITA if c == 1 else None)
                if c == 0:
                    it.setData(ROW_INDEX_ROLE, row["_ID"])
                if c == 5:
                    it.setToolTip(v)
                t.setItem(r, c, it)
        _ajustar_colunas(t, largura_max=190)
        pend = int((sub["_STATUS"] == "PENDENTE").sum())
        self.lbl_cont.setText(f"{len(sub)} · {pend} pendente(s)")
        self.lbl_cont.setToolTip(f"{len(sub)} registro(s) no filtro, {pend} pendente(s)")
        n = len(self.sel)
        self.lbl_sel.setText(f"{n} selecionado(s) · {brl(rc.soma_ids(self.df, self.sel))}" if n else "")

    def _clique(self, linha: int, _col: int) -> None:
        if 0 <= linha < len(self._ids):
            self.clicado.emit(self._ids[linha])


# ─────────────────────────────────────────────────────────────────────────────
# Painel de detalhe do grupo
# ─────────────────────────────────────────────────────────────────────────────
class PainelDetalhe(QFrame):
    desfazer = pyqtSignal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("card")
        self.setMinimumWidth(290)
        self.setMaximumWidth(380)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 12, 14, 12)
        lay.setSpacing(6)
        lay.addWidget(_label_secao("Detalhe da conciliação"))
        self.area = QScrollArea()
        self.area.setWidgetResizable(True)
        self.area.setFrameShape(QFrame.Shape.NoFrame)
        lay.addWidget(self.area, 1)
        self.btn_desfazer = _btn("Desfazer conciliação", perigo=True)
        self.btn_desfazer.clicked.connect(lambda: self.desfazer.emit(self._gid))
        lay.addWidget(self.btn_desfazer)
        self._gid = ""
        self.limpar()

    def _corpo(self) -> QVBoxLayout:
        w = QWidget()
        v = QVBoxLayout(w)
        v.setContentsMargins(0, 0, 4, 0)
        v.setSpacing(4)
        self.area.setWidget(w)
        return v

    def limpar(self) -> None:
        v = self._corpo()
        v.addWidget(texto_mudo("Clique numa linha para ver o grupo de conciliação dela.\n\n"
                               "Linhas pendentes: o clique marca para a conciliação manual.", centro=True))
        v.addStretch(1)
        self.btn_desfazer.hide()
        self._gid = ""

    @staticmethod
    def _campo(v, rot, val) -> None:
        h = QHBoxLayout()
        a = QLabel(rot)
        a.setObjectName("label_sec")
        a.setFixedWidth(70)
        b = QLabel(val or "—")
        b.setWordWrap(True)
        b.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        h.addWidget(a, 0, Qt.AlignmentFlag.AlignTop)
        h.addWidget(b, 1)
        v.addLayout(h)

    def mostrar(self, sessao: rc.Sessao, iid: str, tipo: str) -> None:
        df = sessao.deb if tipo == "deb" else sessao.cred
        rec = df[df["_ID"] == iid]
        if rec.empty:
            return self.limpar()
        rec = rec.iloc[0]
        v = self._corpo()
        grp = sessao.grupo(rec["_GRUPO"]) if rec["_STATUS"] == "CONCILIADO" and rec["_GRUPO"] else None
        if not grp:
            st = QLabel("Pendente")
            st.setObjectName("chip_ruim")
            h = QHBoxLayout()
            h.addWidget(st)
            h.addStretch(1)
            v.addLayout(h)
            self._campo(v, "Data", rec["DATA"].strftime("%d/%m/%Y"))
            self._campo(v, "Doc", _txt(rec.get("DOC_RNO")))
            self._campo(v, "Histórico", _txt(rec.get("HISTORICO")))
            self._campo(v, "Valor", brl(rec["VALOR_ORIG"]))
            v.addWidget(texto_mudo("Sem conciliação."))
            v.addStretch(1)
            self.btn_desfazer.hide()
            return
        self._gid = grp["gid"]
        h = QHBoxLayout()
        chip = QLabel(grp["gid"])
        chip.setObjectName("chip_ok")
        h.addWidget(chip)
        h.addWidget(texto_mudo(METODO.get(grp["metodo"], grp["metodo"].replace("_", " "))))
        h.addStretch(1)
        v.addLayout(h)
        for lado, ids, base in (("Débito(s)", grp["deb"], sessao.deb), ("Crédito(s)", grp["cred"], sessao.cred)):
            linhas = base[base["_ID"].isin(ids)]
            v.addSpacing(6)
            v.addWidget(_label_secao(f"{lado} — {brl(linhas['VALOR_ORIG'].sum()) if len(linhas) else '—'}"))
            if linhas.empty:
                v.addWidget(texto_mudo(grp.get("nota", "Nenhum nesta conta.")))
            col_lj = "LJ_DEB" if base is sessao.deb else "LJ_NUM"
            for r in linhas.to_dict("records"):
                card = QFrame()
                card.setObjectName("kpi")
                cl = QVBoxLayout(card)
                cl.setContentsMargins(10, 6, 10, 6)
                cl.setSpacing(2)
                topo = QHBoxLayout()
                topo.addWidget(QLabel(r["DATA"].strftime("%d/%m/%Y")))
                topo.addStretch(1)
                val = QLabel(brl(r["VALOR_ORIG"]))
                val.setObjectName("grupo_titulo")
                topo.addWidget(val)
                cl.addLayout(topo)
                info = " · ".join(x for x in (_txt(r.get("DOC_RNO")),
                                              f"LJ {_txt(r.get(col_lj))}" if _txt(r.get(col_lj)) else "") if x)
                if info:
                    cl.addWidget(texto_mudo(info))
                hist = QLabel(_txt(r.get("HISTORICO")))
                hist.setWordWrap(True)
                cl.addWidget(hist)
                v.addWidget(card)
        v.addStretch(1)
        self.btn_desfazer.show()


# ─────────────────────────────────────────────────────────────────────────────
# Guia 1 — Contas 989 / 1677 (e o confronto)
# ─────────────────────────────────────────────────────────────────────────────
class PainelContas(QWidget):
    def __init__(self, pedir_nome: Callable[[str, str], str | None] | None = None, parent=None):
        super().__init__(parent)
        self._pedir_nome = pedir_nome or self._dialogo_nome
        self.sessoes: dict[str, rc.Sessao] = {c: rc.Sessao(c) for c in rc.CONTAS}
        self._estado: dict[str, dict] = {c: {"sel_deb": [], "sel_cred": [], "dia_deb": None, "dia_cred": None}
                                         for c in rc.CONTAS}
        self.conta = rc.CONTAS[0]
        self._tarefa: Tarefa | None = None
        self._montar()
        self._trocar(self.conta)

    @property
    def sessao(self) -> rc.Sessao:
        return self.sessoes[self.conta]

    @property
    def estado(self) -> dict:
        return self._estado[self.conta]

    # ── layout ──
    def _montar(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(0, 12, 0, 0)
        raiz.setSpacing(10)

        barra = QHBoxLayout()
        barra.setSpacing(6)
        self.grupo_contas = QButtonGroup(self)
        self.btns_conta: dict[str, QPushButton] = {}
        for c in rc.CONTAS + [CONFRONTO]:
            b = QPushButton(f"Conta {c}" if c != CONFRONTO else "Confronto 989 × 1677")
            b.setCheckable(True)
            b.setObjectName("btn_secundario")
            b.setFixedHeight(34)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(lambda _=False, c=c: self._clicou_conta(c))
            self.grupo_contas.addButton(b)
            self.btns_conta[c] = b
            barra.addWidget(b)
        self.btns_conta[CONFRONTO].setToolTip("Junta as pendências de dois perfis salvos (989 e 1677); o que for "
                                              "conciliado aqui reflete nas duas contas")
        barra.addSpacing(8)
        self.lbl_perfil = texto_mudo()
        barra.addWidget(self.lbl_perfil, 1)
        self.btn_arquivo = _btn("Abrir arquivo", largura=120)
        self.btn_perfil = _btn("Abrir perfil", largura=110)
        self.btn_salvar = _btn("Salvar progresso", largura=140)
        self.btn_exportar = _btn("Exportar Excel", largura=120)
        self.btn_auto = _btn("Conciliar automático", largura=170)
        self.btn_auto.setToolTip(f"1 × 1, 1 × N e M × N, até ± {brl(rc.MARGEM_ERRO)} e 2 dias de diferença")
        for b, fn in ((self.btn_arquivo, self.abrir_arquivo), (self.btn_perfil, self.abrir_perfil),
                      (self.btn_salvar, self.salvar), (self.btn_exportar, self.exportar),
                      (self.btn_auto, self.conciliar_auto)):
            if b is not self.btn_auto:
                b.setObjectName("btn_secundario")
            b.clicked.connect(fn)
            barra.addWidget(b)
        raiz.addLayout(barra)

        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {"deb": Indicador("Débitos (vendas)"), "cred": Indicador("Créditos (pagamentos)"),
                    "pend": Indicador("Pendentes"), "valor": Indicador("Valor conciliado"),
                    "taxa": Indicador("Taxa de conciliação")}
        for w in self.ind.values():
            kp.addWidget(w, 1)
        raiz.addLayout(kp)

        corpo = QSplitter(Qt.Orientation.Horizontal)
        corpo.setChildrenCollapsible(False)
        self.p_deb = PainelLancamentos("deb", "Débitos (vendas)")
        self.p_cred = PainelLancamentos("cred", "Créditos (pagamentos)")
        self.detalhe = PainelDetalhe()
        for p in (self.p_deb, self.p_cred):
            p.mudou.connect(self._painel_mudou)
            corpo.addWidget(p)
        self.p_deb.clicado.connect(lambda iid: self._clique(iid, "deb"))
        self.p_cred.clicado.connect(lambda iid: self._clique(iid, "cred"))
        self.detalhe.desfazer.connect(self.desfazer)
        corpo.addWidget(self.detalhe)
        corpo.setStretchFactor(0, 1)
        corpo.setStretchFactor(1, 1)
        raiz.addWidget(corpo, 1)

        sb = QFrame()
        sb.setObjectName("card")
        sl = QHBoxLayout(sb)
        sl.setContentsMargins(14, 8, 14, 8)
        self.lbl_selecao = QLabel()
        self.lbl_selecao.setObjectName("grupo_titulo")
        sl.addWidget(self.lbl_selecao, 1)
        self.btn_limpar_sel = _btn("Limpar seleção", largura=130)
        self.btn_limpar_sel.setObjectName("btn_secundario")
        self.btn_limpar_sel.clicked.connect(self.limpar_selecao)
        self.btn_conc_sel = _btn("Conciliar seleção", largura=150)
        self.btn_conc_sel.clicked.connect(self.conciliar_selecao)
        sl.addWidget(self.btn_limpar_sel)
        sl.addWidget(self.btn_conc_sel)
        raiz.addWidget(sb)
        self.lbl_status = texto_mudo("Abra o razão da conta (Excel) ou um perfil salvo.")
        raiz.addWidget(self.lbl_status)

    # ── conta ativa ──
    def _clicou_conta(self, c: str) -> None:
        if c == CONFRONTO:
            self.abrir_confronto()
        else:
            self._trocar(c)

    def _trocar(self, c: str) -> None:
        if self.conta in self._estado:
            self.estado["dia_deb"], self.estado["dia_cred"] = self.p_deb.dia(), self.p_cred.dia()
        self.conta = c
        self.btns_conta[c].setChecked(True)
        self.btns_conta[CONFRONTO].setEnabled(True)
        self.detalhe.limpar()
        self._recarregar_paineis()
        conf = c == CONFRONTO
        self.btn_arquivo.setEnabled(not conf)
        self.btn_perfil.setEnabled(not conf)
        self.btn_salvar.setToolTip("Atualiza os perfis da 989 e da 1677" if conf else "Grava o progresso no perfil da empresa")
        s = self.sessao
        self.lbl_status.setText(f"Conta {c}" + (f" — perfil “{s.perfil_atual}”" if s.perfil_atual else "")
                                if s.carregada else f"Conta {c} — nenhum dado carregado ainda.")

    def _recarregar_paineis(self) -> None:
        s, e = self.sessao, self.estado
        self.p_deb.definir(s.deb, e["dia_deb"], e["sel_deb"])
        self.p_cred.definir(s.cred, e["dia_cred"], e["sel_cred"])
        self._atualizar_topo()

    def _atualizar_topo(self) -> None:
        s = self.sessao
        if s.perfil_atual:
            self.lbl_perfil.setText(f"Perfil: {s.perfil_atual}")
        else:
            self.lbl_perfil.setText("Perfil: — (não salvo)" if s.carregada else "")
        tem = s.carregada and not self.ocupado()
        for b in (self.btn_salvar, self.btn_exportar, self.btn_auto):
            b.setEnabled(tem)
        if s.carregada:
            r = s.resumo()
            self.ind["deb"].definir(f"{_num(r['conc_deb'])} / {_num(r['total_deb'])}", rotulo="Débitos conciliados")
            self.ind["cred"].definir(f"{_num(r['conc_cred'])} / {_num(r['total_cred'])}", rotulo="Créditos conciliados")
            self.ind["pend"].definir(f"{_num(r['pend_deb'])} D · {_num(r['pend_cred'])} C",
                                     ruim=bool(r["pend_deb"] or r["pend_cred"]))
            self.ind["valor"].definir(brl(r["valor_conc"]))
            self.ind["taxa"].definir(f"D {r['taxa_deb']:.1f}% · C {r['taxa_cred']:.1f}%")
        else:
            for w in self.ind.values():
                w.definir("—")
        self._atualizar_selecao()

    def _atualizar_selecao(self) -> None:
        s, e = self.sessao, self.estado
        nd, nc = len(e["sel_deb"]), len(e["sel_cred"])
        if not s.carregada or not (nd or nc):
            self.lbl_selecao.setText("Seleção manual: clique nas linhas pendentes de débito e de crédito.")
            self.btn_conc_sel.setEnabled(False)
            self.btn_limpar_sel.setEnabled(False)
            return
        vd, vc = rc.soma_ids(s.deb, e["sel_deb"]), rc.soma_ids(s.cred, e["sel_cred"])
        fecha = rc.selecao_fecha(s.deb, s.cred, e["sel_deb"], e["sel_cred"])
        txt = f"{nd} débito(s) {brl(vd)}  ×  {nc} crédito(s) {brl(vc)}  ·  diferença {brl(vd - vc)}"
        if fecha:
            txt += "  ·  pronto para conciliar"
        elif nd and nc:
            txt += f"  ·  passa de ± {brl(rc.MARGEM_ERRO)}"
        self.lbl_selecao.setText(txt)
        self.btn_conc_sel.setEnabled(fecha and not self.ocupado())
        self.btn_limpar_sel.setEnabled(True)

    def _painel_mudou(self) -> None:
        self.estado["dia_deb"], self.estado["dia_cred"] = self.p_deb.dia(), self.p_cred.dia()

    def _clique(self, iid: str, tipo: str) -> None:
        s = self.sessao
        df = s.deb if tipo == "deb" else s.cred
        self.detalhe.mostrar(s, iid, tipo)
        rec = df[df["_ID"] == iid]
        if rec.empty:
            return
        if rec.iloc[0]["_STATUS"] == "CONCILIADO":
            self.lbl_status.setText(f"Grupo {rec.iloc[0]['_GRUPO']} — veja o detalhe à direita.")
            return
        sel = self.estado["sel_deb" if tipo == "deb" else "sel_cred"]
        sel.remove(iid) if iid in sel else sel.append(iid)
        (self.p_deb if tipo == "deb" else self.p_cred).atualizar()
        self._atualizar_selecao()

    # ── segundo plano ──
    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def _rodar(self, fn, pronto, msg: str) -> None:
        self.lbl_status.setText(msg)
        t = Tarefa(fn, self)
        t.pronto.connect(pronto)
        t.falhou.connect(self._falhou)
        t.finished.connect(self._fim)
        self._tarefa = t
        for b in (self.btn_arquivo, self.btn_perfil, self.btn_salvar, self.btn_exportar, self.btn_auto):
            b.setEnabled(False)
        t.start()

    def _fim(self) -> None:
        self._tarefa = None
        conf = self.conta == CONFRONTO
        self.btn_arquivo.setEnabled(not conf)
        self.btn_perfil.setEnabled(not conf)
        QTimer.singleShot(0, self._atualizar_topo)

    def _falhou(self, msg: str) -> None:
        self.lbl_status.setText(f"Erro: {msg}")
        QMessageBox.critical(self, "Conciliador de Contas", msg)

    # ── ações ──
    def _dialogo_nome(self, titulo: str, sugestao: str) -> str | None:
        nome, ok = QInputDialog.getText(self, titulo, "Nome da empresa para este perfil\n"
                                        "(usado para salvar e continuar o progresso depois):", text=sugestao)
        return nome if ok else None

    def abrir_arquivo(self) -> None:
        if self.conta == CONFRONTO or self.ocupado():
            return
        p, _ = QFileDialog.getOpenFileName(self, f"Razão da conta {self.conta}", "", "Excel (*.xlsx *.xls);;Todos (*.*)")
        if p:
            self.importar(p)

    def importar(self, path: str) -> None:
        nome = self._pedir_nome("Perfil da empresa", os.path.splitext(os.path.basename(path))[0])
        if nome is None:
            return
        conta = self.conta
        nova = rc.Sessao(conta)

        def pronto(_):
            self.sessoes[conta] = nova
            self._estado[conta] = {"sel_deb": [], "sel_cred": [], "dia_deb": None, "dia_cred": None}
            if conta == self.conta:
                self.detalhe.limpar()
                self._recarregar_paineis()
            dd, dc = nova.datas()
            todas = sorted(set(dd) | set(dc))
            self.lbl_status.setText(f"Conta {conta} — {_num(len(nova.deb))} débitos · {_num(len(nova.cred))} créditos"
                                    + (f" · período {todas[0]:%d/%m/%Y} a {todas[-1]:%d/%m/%Y}" if todas else ""))

        self._rodar(lambda: nova.importar(path, nome), pronto, f"Carregando {os.path.basename(path)}…")

    def abrir_perfil(self) -> None:
        if self.conta == CONFRONTO or self.ocupado():
            return
        entry = escolher_perfil(self.conta, f"Abrir perfil — conta {self.conta}", True, self)
        if entry:
            self.carregar_perfil(entry)

    def carregar_perfil(self, entry: dict) -> None:
        nova = rc.Sessao(self.conta)
        try:
            nova.carregar(entry)
        except Exception as e:                       # noqa: BLE001
            QMessageBox.critical(self, "Erro ao carregar perfil", str(e))
            return
        self.sessoes[self.conta] = nova
        self._estado[self.conta] = {"sel_deb": [], "sel_cred": [], "dia_deb": None, "dia_cred": None}
        self.detalhe.limpar()
        self._recarregar_paineis()
        self.lbl_status.setText(f"Perfil “{nova.perfil_atual}” (conta {self.conta}) carregado — "
                                f"{_num(len(nova.deb))} débitos · {_num(len(nova.cred))} créditos · "
                                f"{len(nova.grupos)} grupos conciliados")

    def abrir_confronto(self) -> None:
        if self.ocupado():
            self.btns_conta[self.conta].setChecked(True)
            return
        atual = self.sessoes.get(CONFRONTO)
        if atual is not None and atual.grupos and self.conta == CONFRONTO:
            if QMessageBox.question(self, "Confronto em andamento",
                                    "Há conciliações do confronto atual ainda não salvas.\n"
                                    "Deseja descartá-las e selecionar novos perfis?") != QMessageBox.StandardButton.Yes:
                return
        e989 = escolher_perfil("989", "Confronto — perfil da conta 989", False, self)
        e1677 = escolher_perfil("1677", "Confronto — perfil da conta 1677", False, self) if e989 else None
        if not (e989 and e1677):
            self.btns_conta[self.conta].setChecked(True)
            return
        try:
            cf = rc.Confronto(e989, e1677)
        except Exception as e:                       # noqa: BLE001
            QMessageBox.critical(self, "Erro ao carregar perfis", str(e))
            self.btns_conta[self.conta].setChecked(True)
            return
        self.sessoes[CONFRONTO] = cf
        self._estado[CONFRONTO] = {"sel_deb": [], "sel_cred": [], "dia_deb": None, "dia_cred": None}
        self._trocar(CONFRONTO)
        self.lbl_status.setText(f"Confronto carregado — {_num(len(cf.deb))} débito(s) e {_num(len(cf.cred))} "
                                "crédito(s) pendentes nas duas contas. O que for conciliado aqui reflete nelas "
                                "(salve para gravar nos perfis).")

    def salvar(self) -> None:
        s = self.sessao
        if not s.carregada:
            return
        if not s.perfil_atual and self.conta != CONFRONTO:
            nome = self._pedir_nome("Salvar progresso", "")
            if not nome or not nome.strip():
                return
            s.definir_perfil(nome)
        try:
            hora = s.salvar()
        except Exception as e:                       # noqa: BLE001
            QMessageBox.critical(self, "Erro ao salvar", str(e))
            return
        self._atualizar_topo()
        if self.conta == CONFRONTO:
            self.lbl_status.setText(f"Confronto salvo — perfis “{s.fontes['989']['nome']}” (989) e "
                                    f"“{s.fontes['1677']['nome']}” (1677) atualizados às {hora}.")
        else:
            self.lbl_status.setText(f"Progresso salvo — conta {self.conta}, perfil “{s.perfil_atual}”, às {hora}.")

    def exportar(self) -> None:
        s = self.sessao
        if not s.carregada:
            return
        nome = f"conciliacao_{'confronto' if self.conta == CONFRONTO else self.conta}.xlsx"
        p, _ = QFileDialog.getSaveFileName(self, "Salvar relatório", nome, "Excel (*.xlsx)")
        if not p:
            return
        try:
            s.exportar(p)
        except PermissionError:
            QMessageBox.critical(self, "Exportar Excel", "Não foi possível gravar. O arquivo está aberto no Excel?")
            return
        except Exception as e:                       # noqa: BLE001
            QMessageBox.critical(self, "Erro ao exportar", str(e))
            return
        self.lbl_status.setText(f"Exportado: {p}")

    def conciliar_auto(self) -> None:
        s = self.sessao
        if not s.carregada or self.ocupado():
            return
        conta = self.conta

        def pronto(novos):
            self._estado[conta]["sel_deb"].clear()
            self._estado[conta]["sel_cred"].clear()
            if conta == self.conta:
                self._recarregar_paineis()
            self.lbl_status.setText(f"Conciliação automática: {len(novos)} grupo(s) criado(s).")

        self._rodar(s.conciliar_tudo, pronto, "Executando a conciliação automática…")

    def conciliar_selecao(self) -> None:
        s, e = self.sessao, self.estado
        try:
            g = s.conciliar_selecao(e["sel_deb"], e["sel_cred"])
        except ValueError as ex:
            QMessageBox.warning(self, "Conciliar seleção", str(ex))
            return
        valor = rc.soma_ids(s.deb, g["deb"])
        e["sel_deb"].clear()
        e["sel_cred"].clear()
        self.p_deb.atualizar()
        self.p_cred.atualizar()
        self._atualizar_topo()
        self.lbl_status.setText(f"Grupo manual {g['gid']} — {brl(valor)}")

    def limpar_selecao(self) -> None:
        self.estado["sel_deb"].clear()
        self.estado["sel_cred"].clear()
        self.p_deb.atualizar()
        self.p_cred.atualizar()
        self._atualizar_selecao()

    def desfazer(self, gid: str, confirmar: bool = True) -> None:
        s = self.sessao
        grp = s.grupo(gid)
        if not grp:
            return
        if confirmar and QMessageBox.question(
                self, "Desfazer conciliação",
                f"Desfazer o grupo {gid}?\n\nMétodo: {METODO.get(grp['metodo'], grp['metodo'])}\n"
                f"{len(grp['deb'])} débito(s) × {len(grp['cred'])} crédito(s)\n\n"
                "Todos os registros voltam para pendente.") != QMessageBox.StandardButton.Yes:
            return
        s.desfazer(gid)
        self.detalhe.limpar()
        self.p_deb.atualizar()
        self.p_cred.atualizar()
        self._atualizar_topo()
        self.lbl_status.setText(f"Grupo {gid} desfeito — {len(grp['deb'])} débito(s) e {len(grp['cred'])} "
                                "crédito(s) voltaram para pendente.")


# ─────────────────────────────────────────────────────────────────────────────
# Guia 2 — Livro Fiscal de Entrada × Contabilidade (conta 446)
# ─────────────────────────────────────────────────────────────────────────────
class PainelLivro(QWidget):
    def __init__(self, analisar: Callable[[str, str], dict] | None = None, parent=None):
        super().__init__(parent)
        self._analisar = analisar or rl.analisar_arquivos
        self._tarefa: Tarefa | None = None
        self.res: dict | None = None
        self._montar()

    def _montar(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(0, 12, 0, 0)
        raiz.setSpacing(10)
        grp = QGroupBox("Arquivos")
        gl = QVBoxLayout(grp)
        gl.setContentsMargins(14, 16, 14, 12)
        gl.setSpacing(6)
        self.arq_pdf = SeletorArquivo("Livro (PDF)", "PDF (*.pdf);;Todos (*.*)")
        self.arq_pdf._campo.setPlaceholderText("Livro Fiscal de Entradas em PDF")
        self.arq_excel = SeletorArquivo("Contabilidade", "Excel (*.xlsx *.xls);;Todos (*.*)")
        self.arq_excel._campo.setPlaceholderText(f"Razão com a conta {rl.CONTA_CONTAB} (opcional)")
        for a in (self.arq_pdf, self.arq_excel):
            a._campo.textChanged.connect(self._atualizar_botoes)
            gl.addWidget(a)
        ac = QHBoxLayout()
        cf = texto_mudo("CFOPs: " + "  ".join(sorted(rl.CFOPS_ALVO)))
        cf.setToolTip("CFOPs considerados no livro")
        ac.addWidget(cf, 1)
        self.btn_exec = _btn("Executar análise", largura=150)
        self.btn_exec.clicked.connect(self.executar)
        ac.addWidget(self.btn_exec)
        gl.addLayout(ac)
        raiz.addWidget(grp)

        self.painel = QWidget()
        pl = QVBoxLayout(self.painel)
        pl.setContentsMargins(0, 0, 0, 0)
        pl.setSpacing(10)
        self.lbl_aviso = QLabel()
        self.lbl_aviso.setObjectName("valor_negativo")
        self.lbl_aviso.setWordWrap(True)
        self.lbl_aviso.hide()
        pl.addWidget(self.lbl_aviso)
        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {"livro": Indicador("Livro (período)"),
                    "contab": Indicador(f"Contabilidade {rl.CONTA_CONTAB} (período)"),
                    "dif": Indicador("Diferença"), "dias": Indicador("Dias com divergência")}
        for w in self.ind.values():
            kp.addWidget(w, 1)
        pl.addLayout(kp)

        corpo = QSplitter(Qt.Orientation.Horizontal)
        corpo.setChildrenCollapsible(False)
        esq = QWidget()
        el = QVBoxLayout(esq)
        el.setContentsMargins(0, 0, 0, 0)
        el.setSpacing(6)
        fl = QHBoxLayout()
        fl.addWidget(_label_secao("Dia a dia"))
        fl.addStretch(1)
        self.cb_mostrar = QComboBox()
        self.cb_mostrar.addItems(["Todos os dias", "Só divergências"])
        self.cb_mostrar.currentIndexChanged.connect(self._preencher_dias)
        fl.addWidget(self.cb_mostrar)
        el.addLayout(fl)
        self.tab_dias = _tabela(["Dia", "Livro", f"Contab. {rl.CONTA_CONTAB}", "Diferença", "Situação"])
        self.tab_dias.itemSelectionChanged.connect(self._mostrar_dia)
        el.addWidget(self.tab_dias, 1)
        corpo.addWidget(esq)

        self.abas = QTabWidget()
        dia = QWidget()
        dl = QVBoxLayout(dia)
        dl.setContentsMargins(0, 8, 0, 0)
        dl.setSpacing(6)
        self.lbl_dia = QLabel("Selecione um dia.")
        self.lbl_dia.setObjectName("grupo_titulo")
        self.lbl_dia.setWordWrap(True)
        dl.addWidget(self.lbl_dia)
        self.tab_cfop_dia = _tabela(["CFOP", "Valor"])
        self.tab_cfop_dia.setMaximumHeight(170)
        dl.addWidget(self.tab_cfop_dia)
        self.lbl_div = QLabel()
        self.lbl_div.setObjectName("grupo_titulo")
        self.lbl_div.setWordWrap(True)
        dl.addWidget(self.lbl_div)
        self.tab_div = _tabela(["", "", "", "", ""])
        dl.addWidget(self.tab_div, 1)
        self.abas.addTab(dia, "Dia selecionado")
        self.tab_cfop_periodo = _tabela(["CFOP", "Valor no período"])
        self.abas.addTab(self.tab_cfop_periodo, "CFOPs do período")
        corpo.addWidget(self.abas)
        corpo.setSizes([520, 620])
        pl.addWidget(corpo, 1)
        raiz.addWidget(self.painel, 1)

        self.lbl_vazio = texto_mudo("Confere, dia a dia, o valor contábil do Livro Fiscal de Entradas (PDF) com os "
                                    f"débitos da conta {rl.CONTA_CONTAB} na contabilidade.\nNos dias com diferença, "
                                    "mostra os lançamentos que ficaram sem par.", centro=True)
        raiz.addWidget(self.lbl_vazio, 1)
        self.lbl_status = texto_mudo("Selecione o PDF do livro e clique em Executar análise.")
        raiz.addWidget(self.lbl_status)
        self.painel.hide()
        self._atualizar_botoes()

    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def _atualizar_botoes(self, *_):
        self.btn_exec.setEnabled(bool(self.arq_pdf.texto()) and not self.ocupado())
        self.btn_exec.setToolTip("" if self.arq_pdf.texto() else "Selecione o PDF do livro fiscal")

    def executar(self) -> None:
        if not self.btn_exec.isEnabled():
            return
        pdf, xl = self.arq_pdf.texto(), self.arq_excel.texto()
        self.btn_exec.setText("Analisando…")
        self.lbl_status.setText("Lendo os arquivos…")
        t = Tarefa(lambda: self._analisar(pdf, xl), self)
        t.pronto.connect(self.mostrar)
        t.falhou.connect(self._falhou)
        t.finished.connect(self._fim)
        self._tarefa = t
        t.start()
        self._atualizar_botoes()

    def _fim(self) -> None:
        self.btn_exec.setText("Executar análise")
        self._tarefa = None
        QTimer.singleShot(0, self._atualizar_botoes)

    def _falhou(self, msg: str) -> None:
        self.lbl_status.setText("Erro na análise.")
        QMessageBox.critical(self, "Livro de Entradas", msg)

    def mostrar(self, res: dict) -> None:
        self.res = res
        if not res["dias"]:
            self.painel.hide()
            self.lbl_vazio.show()
            self.lbl_vazio.setText("Nenhum dado encontrado. Verifique os arquivos.")
            self.lbl_status.setText("Nenhum dado encontrado.")
            return
        aviso = (f"O Excel foi lido, mas nenhum lançamento da conta {rl.CONTA_CONTAB} foi encontrado. "
                 f"Confira se é o razão certo e se a conta {rl.CONTA_CONTAB} está presente.") if res.get("sem_446") else ""
        self.lbl_aviso.setText(aviso)
        self.lbl_aviso.setVisible(bool(aviso))
        ndiv = len(res["divergencias"])
        self.ind["livro"].definir(brl(res["total_livro"]))
        self.ind["contab"].definir(brl(res["total_contab"]))
        self.ind["dif"].definir(brl(res["total_dif"]), ruim=abs(res["total_dif"]) >= 0.01)
        self.ind["dias"].definir(f"{ndiv} / {len(res['dias'])}", ruim=bool(ndiv))
        self._div_por_dia = {d["dia"]: d for d in res["divergencias"]}
        t = self.tab_cfop_periodo
        t.setRowCount(len(res["cfops"]))
        for i, (cfop, val) in enumerate(res["cfops"].items()):
            t.setItem(i, 0, _cell(cfop, "ignorado"))
            t.setItem(i, 1, _cell(brl(val), "ignorado", alinhamento=DIREITA))
        _ajustar_colunas(t)
        if ndiv and self.cb_mostrar.currentIndex() == 0:
            self.cb_mostrar.setCurrentIndex(1)               # abre nas divergências
        else:
            self._preencher_dias()
        self.painel.show()
        self.lbl_vazio.hide()
        self.lbl_status.setText("Nenhuma divergência encontrada." if not ndiv else
                                f"{ndiv} dia(s) com divergência de {len(res['dias'])}.")

    def _preencher_dias(self, *_):
        if not self.res:
            return
        so_div = self.cb_mostrar.currentIndex() == 1
        dias = [d for d in self.res["dias"] if not (so_div and d["ok"])]
        t = self.tab_dias
        t.setRowCount(len(dias))
        for i, d in enumerate(dias):
            st = "conciliado" if d["ok"] else "pendente"
            vals = [d["dia"], brl(d["livro"]), brl(d["contab"]), brl(0.0 if d["ok"] else d["dif"]),
                    "OK" if d["ok"] else "Divergência"]
            for c, v in enumerate(vals):
                it = _cell(v, st, negrito=(c == 4), alinhamento=DIREITA if c in (1, 2, 3) else None)
                if c == 0:
                    it.setData(ROW_INDEX_ROLE, d["dia"])
                t.setItem(i, c, it)
        _ajustar_colunas(t)
        if dias:
            t.selectRow(0)
        else:
            self._mostrar_dia()

    def _mostrar_dia(self) -> None:
        rows = self.tab_dias.selectionModel().selectedRows() if self.tab_dias.selectionModel() else []
        it = self.tab_dias.item(rows[0].row(), 0) if rows else None
        dia = it.data(ROW_INDEX_ROLE) if it else None
        d = next((x for x in (self.res or {}).get("dias", []) if x["dia"] == dia), None)
        if d is None:
            self.lbl_dia.setText("Selecione um dia.")
            self.tab_cfop_dia.setRowCount(0)
            self.tab_div.setRowCount(0)
            self.lbl_div.setText("")
            return
        self.lbl_dia.setText(f"{d['dia']} — livro {brl(d['livro'])} · contabilidade {brl(d['contab'])}")
        t = self.tab_cfop_dia
        t.setRowCount(len(d["cfops"]))
        for i, (cfop, val) in enumerate(sorted(d["cfops"].items())):
            t.setItem(i, 0, _cell(cfop, "ignorado"))
            t.setItem(i, 1, _cell(brl(val), "ignorado", alinhamento=DIREITA))
        _ajustar_colunas(t)
        div = self._div_por_dia.get(dia)
        td = self.tab_div
        if not div:
            self.lbl_div.setText("Dia conferido: livro e contabilidade batem.")
            td.setRowCount(0)
            td.hide()
            return
        td.show()
        if div["lado"] == "livro":
            self.lbl_div.setText(f"Livro maior (+{brl(abs(div['dif']))}) — notas do livro sem correspondência "
                                 "na contabilidade" + (" (nenhuma isolada: todas as do dia)" if div["todos"] else ""))
            cab = ["Espécie", "Série", "Número", "CFOP", "Valor", "Emitente"]
            linhas = [[r["esp"], r["ser"], r["numero"], r["cfop"], brl(r["valor"]), r["emitente"]]
                      for r in div["lancamentos"]]
            dir_col = 4
        else:
            self.lbl_div.setText(f"Contabilidade maior (+{brl(abs(div['dif']))}) — lançamentos da {rl.CONTA_CONTAB} "
                                 "sem correspondência no livro" + (" (nenhum isolado: todos os do dia)" if div["todos"] else ""))
            cab = ["Seq.", "Doc", "Conta partida", "Valor", "Histórico"]
            linhas = [[r["seq"], r["doc"], r["conta_partida"], brl(r["valor"]), r["hist"]] for r in div["lancamentos"]]
            dir_col = 3
        td.setColumnCount(len(cab))
        td.setHorizontalHeaderLabels(cab)
        td.setRowCount(len(linhas) + (1 if linhas else 0))
        for i, vals in enumerate(linhas):
            for c, v in enumerate(vals):
                td.setItem(i, c, _cell(_txt(v), "pendente", alinhamento=DIREITA if c == dir_col else None))
        if linhas:
            total = sum(r["valor"] for r in div["lancamentos"])
            for c in range(len(cab)):
                td.setItem(len(linhas), c, _cell("Total" if c == 0 else (brl(total) if c == dir_col else ""),
                                                 "ignorado", negrito=True,
                                                 alinhamento=DIREITA if c == dir_col else None))
        _ajustar_colunas(td, largura_max=320)


# ─────────────────────────────────────────────────────────────────────────────
# Tela
# ─────────────────────────────────────────────────────────────────────────────
class TelaConciliador(QWidget):
    voltar = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(6)
        raiz.addLayout(cabecalho("Conciliador de Contas e Livro Entrada",
                                 "Contas 989 / 1677 (débito × crédito, perfis e confronto) e Livro Fiscal de "
                                 f"Entrada × conta {rl.CONTA_CONTAB}", self.voltar.emit))
        self.abas = QTabWidget()
        self.contas = PainelContas()
        self.livro = PainelLivro()
        self.abas.addTab(self.contas, "Contas 989 / 1677")
        self.abas.addTab(self.livro, "Livro Fiscal de Entrada")
        raiz.addWidget(self.abas, 1)
