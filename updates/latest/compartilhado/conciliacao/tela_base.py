"""
ui/conciliacao_base.py — seletor de arquivo, worker e widget base (layout e conciliação manual)
"""
from __future__ import annotations


from PyQt6.QtCore import Qt, QThread, QTimer, pyqtSignal
from PyQt6.QtWidgets import (
    QComboBox, QFileDialog, QFrame, QHBoxLayout, QHeaderView, QLabel, QLineEdit,
    QMessageBox, QProgressBar, QPushButton, QSplitter, QVBoxLayout,
    QWidget, QToolButton, QGroupBox, QScrollArea,
)
from plataforma.ui.estilo import COLORS

import logging
log = logging.getLogger(__name__)
from datetime import datetime

from core.auth import get_current_user
from compartilhado.base.exportacao import exportar_excel
from compartilhado.base.validacao import validar_entradas
from compartilhado.base.workers import WorkerCancelavel
from compartilhado.conciliacao.tela_comum import ROW_INDEX_ROLE, _ajustar_colunas, _badge, _btn, _campo, _cell, _centralizado, _fmt, _label_secao, _separador, _status_label, _tabela


# ─────────────────────────────────────────────────────────────────────────────
# PAINEL SELETOR DE ARQUIVO
# ─────────────────────────────────────────────────────────────────────────────
class SeletorArquivo(QWidget):
    """Linha: [label] [campo read-only] [botão Selecionar] [botão ×]"""

    def __init__(self, label, filtro="PDF (*.pdf)", parent=None):
        super().__init__(parent)
        self._filtro = filtro
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(6)

        lbl = QLabel(label)
        lbl.setFixedWidth(118)
        lbl.setObjectName("label_sec")
        lbl.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)

        self._campo = _campo(f"Nenhum arquivo selecionado")
        self._campo.textChanged.connect(lambda t: self._campo.setToolTip(t))

        btn_sel = _btn("Selecionar…", largura=118)
        btn_sel.setObjectName("btn_secundario")
        btn_sel.clicked.connect(self._selecionar)

        btn_x = QToolButton()
        btn_x.setText("\uE711")
        btn_x.setObjectName("guia_fechar")
        btn_x.setToolTip("Limpar este arquivo")
        btn_x.setFixedSize(28, 28)
        btn_x.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_x.clicked.connect(lambda: self._campo.clear())

        lay.addWidget(lbl)
        lay.addWidget(self._campo, 1)
        lay.addWidget(btn_sel)
        lay.addWidget(btn_x)

    def _selecionar(self):
        p, _ = QFileDialog.getOpenFileName(self, "Selecionar arquivo", filter=self._filtro)
        if p:
            self._campo.setText(p)

    def texto(self):
        return self._campo.text().strip()


# ─────────────────────────────────────────────────────────────────────────────
# WORKER
# ─────────────────────────────────────────────────────────────────────────────
class ConciliacaoWorker(WorkerCancelavel):
    progresso = pyqtSignal(int)
    log       = pyqtSignal(str)
    concluido = pyqtSignal(object, object)

    def __init__(self, fn, *args, **kwargs):
        super().__init__()
        self._fn = fn
        self._args = args
        self._kwargs = kwargs

    def executar(self):
        dv, db = self._fn(
            *self._args,
            cb_progresso=self.progresso.emit,
            cb_log=self.log.emit,
            **self._kwargs,
        )
        self.concluido.emit(dv, db)


# ─────────────────────────────────────────────────────────────────────────────
# BASE WIDGET — layout e lógica compartilhados
# ─────────────────────────────────────────────────────────────────────────────
class ConciliacaoBaseWidget(QWidget):
    voltar = pyqtSignal()

    COLS_VENDAS = ["Referência", "Valor", "Status", "Par Banco"]
    COLS_BANCO  = ["Data", "Tipo", "Valor", "Status", "Par Venda"]

    # Candidatos de nome de coluna usados pelos filtros da sidebar — cada
    # conciliador (Cartões, PIX QR Code, PIX Maquineta) usa nomes ligeiramente
    # diferentes, então tentamos em ordem até achar um presente no DataFrame.
    _DATA_COLS   = ("data", "DT_VENDA", "DT_RECEB", "DT_ENVIO", "DATA")
    _TIPO_COLS   = ("tipo", "TIPO")
    _STATUS_COLS = ("status",)

    def __init__(self, titulo, parent=None):
        super().__init__(parent)
        self._worker = None
        # DataFrames correntes (para conciliação manual)
        self._df_vendas = None
        self._df_banco  = None
        # Histórico de pares manuais: lista de dicts {par_id, iv, ib, val_v, val_b}
        self._hist_manual: list[dict] = []
        self._par_counter = 0

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # ── Cabeçalho ────────────────────────────────────────────────────────
        hdr = QWidget()
        hdr.setFixedHeight(64)
        self._hdr = hdr
        hl = QHBoxLayout(hdr)
        hl.setContentsMargins(24, 12, 24, 0)

        btn_v = _btn("Voltar", largura=90)
        btn_v.setObjectName("btn_secundario")
        btn_v.setToolTip("Voltar à escolha da conciliação")
        btn_v.clicked.connect(self.voltar)

        lbl_titulo = QLabel(titulo)
        lbl_titulo.setObjectName("tela_titulo")

        hl.addWidget(lbl_titulo)
        hl.addStretch()
        hl.addWidget(btn_v)
        root.addWidget(hdr)

        # ── Corpo principal ───────────────────────────────────────────────────
        body = QWidget()
        body_lay = QVBoxLayout(body)
        body_lay.setContentsMargins(24, 12, 24, 16)
        body_lay.setSpacing(10)
        self._body_lay = body_lay

        # Seção de seletores — retrátil (marcar/desmarcar recolhe/expande),
        # para liberar espaço vertical para as tabelas depois de carregado.
        grp_sel = QGroupBox("Arquivos de entrada  ·  desmarque para recolher")
        grp_sel.setCheckable(True)
        grp_sel.setChecked(True)
        sel_lay = QVBoxLayout(grp_sel)
        sel_lay.setContentsMargins(14, 16, 14, 12)
        sel_lay.setSpacing(6)
        self._sel_lay = sel_lay
        self._build_seletores(sel_lay)
        self._grp_sel = grp_sel

        def _alternar_seletores(visivel):
            for i in range(sel_lay.count()):
                w = sel_lay.itemAt(i).widget()
                if w:
                    w.setVisible(visivel)

        grp_sel.toggled.connect(_alternar_seletores)
        body_lay.addWidget(grp_sel)

        # Barra de ações
        acoes_lay = QHBoxLayout()
        acoes_lay.setSpacing(8)

        # um botão principal (Executar); os demais neutros; Limpar em vermelho discreto
        self._btn_exec = _btn("Executar conciliação automática")
        self._btn_exec.setToolTip("Lê os arquivos e concilia automaticamente")
        self._btn_exec.clicked.connect(self._executar)

        self._btn_manual = _btn("Conciliar selecionados")
        self._btn_manual.setObjectName("btn_secundario")
        self._btn_manual.setEnabled(False)
        self._btn_manual.clicked.connect(self._conciliar_manual)

        self._btn_desfazer = _btn("Desfazer último par")
        self._btn_desfazer.setObjectName("btn_secundario")
        self._btn_desfazer.setEnabled(False)
        self._btn_desfazer.clicked.connect(self._desfazer_ultimo)

        self._btn_limpar = _btn("Limpar", perigo=True, largura=96)
        self._btn_limpar.setToolTip("Limpa arquivos e resultados")
        self._btn_limpar.clicked.connect(self._limpar)
        self._btn_exportar = _btn("Exportar Excel", largura=130)
        self._btn_exportar.setObjectName("btn_secundario")
        self._btn_exportar.clicked.connect(self._exportar_excel)

        acoes_lay.addWidget(self._btn_exec)
        acoes_lay.addWidget(self._btn_manual)
        acoes_lay.addWidget(self._btn_desfazer)
        acoes_lay.addStretch()
        acoes_lay.addWidget(self._btn_exportar)
        acoes_lay.addWidget(self._btn_limpar)
        body_lay.addLayout(acoes_lay)

        # Progresso + log
        pgr_lay = QHBoxLayout()
        self._progress = QProgressBar()
        self._progress.setRange(0, 100)
        self._progress.setFixedHeight(6)
        self._progress.setTextVisible(False)
        self._progress.hide()

        self._lbl_log = QLabel("")
        self._lbl_log.setObjectName("label_sec")
        self._btn_cancelar = QPushButton("Cancelar")
        self._btn_cancelar.setObjectName("btn_perigo")
        self._btn_cancelar.setFixedHeight(30)
        self._btn_cancelar.hide()
        self._btn_cancelar.clicked.connect(self._cancelar_worker)
        pgr_lay.addWidget(self._progress, 1)
        pgr_lay.addWidget(self._lbl_log)
        pgr_lay.addWidget(self._btn_cancelar)
        body_lay.addLayout(pgr_lay)

        # Splitter com tabelas
        sp = QSplitter(Qt.Orientation.Vertical)
        sp.setHandleWidth(8)

        # Painel Vendas
        pnl_v = QWidget()
        v_lay = QVBoxLayout(pnl_v)
        v_lay.setContentsMargins(0, 0, 0, 0)
        v_lay.setSpacing(4)
        hdr_v = QHBoxLayout()
        hdr_v.addWidget(_label_secao("Vendas (PDFs)"))
        hdr_v.addStretch()
        self._badge_v_conc = _badge("0 concil.", "ok")
        self._badge_v_pend = _badge("0 pend.", "ruim")
        hdr_v.addWidget(self._badge_v_conc)
        hdr_v.addSpacing(4)
        hdr_v.addWidget(self._badge_v_pend)
        v_lay.addLayout(hdr_v)
        self._tbl_vendas = _tabela(self.COLS_VENDAS, multisel=True)
        self._tbl_vendas.selectionModel().selectionChanged.connect(self._on_selecao_changed)
        v_lay.addLayout(_centralizado(self._tbl_vendas))

        # Painel Banco
        pnl_b = QWidget()
        b_lay = QVBoxLayout(pnl_b)
        b_lay.setContentsMargins(0, 0, 0, 4)
        b_lay.setSpacing(4)
        hdr_b = QHBoxLayout()
        hdr_b.addWidget(_label_secao("Extrato Banco / Adquirente"))
        hdr_b.addStretch()
        self._badge_b_conc = _badge("0 concil.", "ok")
        self._badge_b_pend = _badge("0 pend.", "ruim")
        hdr_b.addWidget(self._badge_b_conc)
        hdr_b.addSpacing(4)
        hdr_b.addWidget(self._badge_b_pend)
        b_lay.addLayout(hdr_b)
        self._tbl_banco = _tabela(self.COLS_BANCO, multisel=True)
        self._tbl_banco.selectionModel().selectionChanged.connect(self._on_selecao_changed)
        b_lay.addLayout(_centralizado(self._tbl_banco))

        sp.addWidget(pnl_v)
        sp.addWidget(pnl_b)
        sp.setSizes([400, 280])
        sp.setChildrenCollapsible(False)
        sp.setStretchFactor(0, 3)
        sp.setStretchFactor(1, 2)
        pnl_v.setMinimumHeight(110)
        pnl_b.setMinimumHeight(90)

        tabelas_lay = QHBoxLayout()
        tabelas_lay.setSpacing(10)
        tabelas_lay.addWidget(self._build_sidebar_filtros())
        tabelas_lay.addWidget(sp, 1)
        body_lay.addLayout(tabelas_lay, 1)

        # Dica de conciliação manual
        self._lbl_dica = QLabel(
            "Dica: selecione uma ou mais linhas em cada tabela e clique em "
            "<b>Conciliar selecionados</b> para criar um par manual."
        )
        self._lbl_dica.setObjectName("label_sec")
        self._lbl_dica.hide()
        body_lay.addWidget(self._lbl_dica)
        self._btn_manual.setToolTip(
            "Selecione uma ou mais linhas em cada tabela e clique aqui para criar um par manual.")

        root.addWidget(body, 1)

        # Densidade da UI: modo compacto para telas/janelas abaixo de Full HD
        self._compacto = None
        self._col_max = 240
        self._t_cols = QTimer(self)
        self._t_cols.setSingleShot(True)
        self._t_cols.setInterval(120)
        self._t_cols.timeout.connect(self._reajustar_larguras)

    # ── Densidade (resoluções abaixo de Full HD) ─────────────────────────────
    def resizeEvent(self, ev):
        super().resizeEvent(ev)
        self._aplicar_densidade(self.height() < 800 or self.width() < 1450)
        self._t_cols.start()   # refaz a largura das tabelas depois que o redimensionamento assenta

    def _aplicar_densidade(self, compacto: bool):
        if compacto == self._compacto:
            return
        self._compacto = compacto
        h_btn, h_campo, h_combo, h_linha, h_hdr, w_side = (
            (32, 30, 30, 26, 52, 170) if compacto else (36, 34, 32, 30, 64, 200))
        mx, my, gap = (12, 8, 6) if compacto else (24, 12, 10)

        self._hdr.setFixedHeight(h_hdr)
        self._body_lay.setContentsMargins(mx, my, mx, my)
        self._body_lay.setSpacing(gap)
        self._sel_lay.setContentsMargins(10, 8 if compacto else 12, 10, 6 if compacto else 10)
        self._sel_lay.setSpacing(3 if compacto else 6)

        for b in self.findChildren(QPushButton):
            if b.minimumHeight() == b.maximumHeight():    # só os de altura fixa (_btn)
                b.setFixedHeight(h_btn)
        for e in self.findChildren(QLineEdit):
            e.setFixedHeight(h_campo)
        for cb in self._sidebar.findChildren(QComboBox):
            cb.setFixedHeight(h_combo)
        for t in (self._tbl_vendas, self._tbl_banco):
            t.verticalHeader().setDefaultSectionSize(h_linha)
            t.verticalHeader().resizeSections(QHeaderView.ResizeMode.Fixed)
        self._sidebar_scroll.setFixedWidth(w_side + 14)
        self._sidebar_lay.setSpacing(5 if compacto else 8)
        self._col_max = 180 if compacto else 240

        if compacto:
            self._lbl_dica.hide()
        elif self._df_vendas is not None:
            self._lbl_dica.show()   # (_df_vendas só existe após executar)

    def _reajustar_larguras(self):
        for t in (self._tbl_vendas, self._tbl_banco):
            if t.rowCount():
                _ajustar_colunas(t, largura_max=self._col_max)

    # ── Sidebar de filtros ───────────────────────────────────────────────────
    def _build_sidebar_filtros(self) -> QWidget:
        sidebar = QWidget()
        sidebar.setObjectName("sidebarFiltros")
        self._sidebar = sidebar
        lay = QVBoxLayout(sidebar)
        self._sidebar_lay = lay
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(8)

        lay.addWidget(_label_secao("Filtros"))

        def _rotulo(txt):
            lbl = QLabel(txt)
            lbl.setObjectName("label_sec")
            return lbl

        def _combo():
            cb = QComboBox()
            cb.setFixedHeight(32)
            cb.setMinimumWidth(80)
            return cb

        lay.addWidget(_rotulo("Data"))
        self._cb_filtro_data = _combo()
        self._cb_filtro_data.addItem("Todas")
        self._cb_filtro_data.currentIndexChanged.connect(self._aplicar_filtros)
        lay.addWidget(self._cb_filtro_data)

        lay.addWidget(_rotulo("Status"))
        self._cb_filtro_status = _combo()
        self._cb_filtro_status.addItems(["Todos", "pendente", "parcial", "conciliado"])
        self._cb_filtro_status.currentIndexChanged.connect(self._aplicar_filtros)
        lay.addWidget(self._cb_filtro_status)

        lay.addWidget(_rotulo("Tipo"))
        self._cb_filtro_tipo = _combo()
        self._cb_filtro_tipo.addItem("Todos")
        self._cb_filtro_tipo.currentIndexChanged.connect(self._aplicar_filtros)
        lay.addWidget(self._cb_filtro_tipo)

        btn_limpar_filtro = _btn("Limpar filtros")
        btn_limpar_filtro.setObjectName("btn_secundario")
        btn_limpar_filtro.clicked.connect(self._limpar_filtros)
        lay.addWidget(btn_limpar_filtro)

        lay.addWidget(_separador())
        lay.addWidget(_label_secao("Seleção p/ conciliar"))

        self._lbl_sel_vendas = QLabel("Vendas (0): R$ 0,00")
        self._lbl_sel_banco  = QLabel("Banco (0): R$ 0,00")
        for lbl in (self._lbl_sel_vendas, self._lbl_sel_banco):
            lbl.setWordWrap(True)
            lbl.setObjectName("label_sec")
        self._lbl_sel_dif = QLabel("Diferença: R$ 0,00")
        self._lbl_sel_dif.setWordWrap(True)
        self._lbl_sel_dif.setObjectName("valor_diferenca")
        lay.addWidget(self._lbl_sel_vendas)
        lay.addWidget(self._lbl_sel_banco)
        lay.addWidget(self._lbl_sel_dif)

        lay.addWidget(_separador())
        lay.addWidget(_label_secao("Resumo por origem"))
        self._resumo_container = QWidget()
        self._resumo_lay = QVBoxLayout(self._resumo_container)
        self._resumo_lay.setContentsMargins(0, 0, 0, 0)
        self._resumo_lay.setSpacing(8)
        lay.addWidget(self._resumo_container)

        lay.addStretch()

        # Rolagem vertical: em telas baixas filtros + seleção + resumo não cabem
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.viewport().setAutoFillBackground(False)
        scroll.setWidget(sidebar)
        scroll.setFixedWidth(214)
        self._sidebar_scroll = scroll
        return scroll

    @staticmethod
    def _achar_coluna(df, candidatos):
        if df is None or df.empty:
            return None
        for c in candidatos:
            if c in df.columns:
                return c
        return None

    def _preencher_combo(self, combo: QComboBox, itens: list[str]):
        atual = combo.currentText() or itens[0]
        combo.blockSignals(True)
        combo.clear()
        combo.addItems(itens)
        idx = combo.findText(atual)
        combo.setCurrentIndex(idx if idx >= 0 else 0)
        combo.blockSignals(False)

    def _atualizar_opcoes_filtro(self):
        col_data_v = self._achar_coluna(self._df_vendas, self._DATA_COLS)
        col_data_b = self._achar_coluna(self._df_banco,  self._DATA_COLS)
        datas = set()
        if col_data_v:
            datas |= set(self._df_vendas[col_data_v].astype(str).str[:10])
        if col_data_b:
            datas |= set(self._df_banco[col_data_b].astype(str).str[:10])
        datas.discard("")
        datas.discard("nan")

        col_tipo_v = self._achar_coluna(self._df_vendas, self._TIPO_COLS)
        col_tipo_b = self._achar_coluna(self._df_banco,  self._TIPO_COLS)
        tipos = set()
        if col_tipo_v:
            tipos |= set(self._df_vendas[col_tipo_v].astype(str))
        if col_tipo_b:
            tipos |= set(self._df_banco[col_tipo_b].astype(str))
        tipos.discard("")
        tipos.discard("nan")

        self._preencher_combo(self._cb_filtro_data, ["Todas"] + sorted(datas))
        self._preencher_combo(self._cb_filtro_tipo,  ["Todos"] + sorted(tipos))

    def _filtrar(self, df):
        """Aplica os filtros da sidebar a uma cópia (por índice) do DataFrame."""
        if df is None or df.empty:
            return df
        sub = df

        col_status = self._achar_coluna(sub, self._STATUS_COLS)
        status_valor = self._cb_filtro_status.currentText()
        if status_valor != "Todos" and col_status:
            sub = sub[sub[col_status].astype(str).str.lower() == status_valor.lower()]

        col_tipo = self._achar_coluna(sub, self._TIPO_COLS)
        tipo_valor = self._cb_filtro_tipo.currentText()
        if tipo_valor != "Todos" and col_tipo:
            sub = sub[sub[col_tipo].astype(str) == tipo_valor]

        col_data = self._achar_coluna(sub, self._DATA_COLS)
        data_valor = self._cb_filtro_data.currentText()
        if data_valor != "Todas" and col_data:
            sub = sub[sub[col_data].astype(str).str[:10] == data_valor]

        return sub

    def _reaplicar_tabelas(self):
        self._preencher_tabela_vendas(self._filtrar(self._df_vendas))
        self._preencher_tabela_banco(self._filtrar(self._df_banco))
        _ajustar_colunas(self._tbl_vendas, largura_max=self._col_max)
        _ajustar_colunas(self._tbl_banco, largura_max=self._col_max)

    def _aplicar_filtros(self):
        if self._df_vendas is None and self._df_banco is None:
            return
        self._reaplicar_tabelas()

    def _limpar_filtros(self):
        for cb in (self._cb_filtro_data, self._cb_filtro_status, self._cb_filtro_tipo):
            cb.blockSignals(True)
            cb.setCurrentIndex(0)
            cb.blockSignals(False)
        self._aplicar_filtros()

    def _atualizar_soma_selecao(self, soma_v: float, soma_b: float, n_v: int, n_b: int):
        self._lbl_sel_vendas.setText(f"Vendas ({n_v}): {_fmt(soma_v)}")
        self._lbl_sel_banco.setText(f"Banco ({n_b}): {_fmt(soma_b)}")
        dif = round(soma_v - soma_b, 2)
        if n_v == 0 and n_b == 0:
            estado = "neutro"
        elif abs(dif) < 0.01:
            estado = "ok"
        else:
            estado = "ruim"
        self._lbl_sel_dif.setText(f"Diferença: {_fmt(dif)}")
        self._lbl_sel_dif.setProperty("estado", estado)
        self._lbl_sel_dif.style().unpolish(self._lbl_sel_dif)
        self._lbl_sel_dif.style().polish(self._lbl_sel_dif)

    @staticmethod
    def _linha_resumo(nome: str, total: float, concil: float, dif: float, negrito: bool = False) -> QLabel:
        cor_dif = COLORS["POSITIVO"] if abs(dif) < 0.01 else COLORS["NEGATIVO"]
        peso    = "700" if negrito else "600"
        texto, apoio = COLORS["TEXTO"], COLORS["TEXTO_SEC"]
        html = (
            f"<span style='font-weight:{peso}; color:{texto};'>{nome}</span><br>"
            f"<span style='color:{apoio};'>Total: {_fmt(total)}</span><br>"
            f"<span style='color:{apoio};'>Concil.: {_fmt(concil)}</span><br>"
            f"<span style='color:{cor_dif}; font-weight:600;'>Dif.: {_fmt(dif)}</span>"
        )
        lbl = QLabel(html)
        lbl.setWordWrap(True)
        lbl.setStyleSheet("font-size: 9pt; background: transparent; border: none;")
        lbl.setMinimumHeight(lbl.fontMetrics().lineSpacing() * 4 + 8)   # 4 linhas sem cortar
        return lbl

    def _atualizar_resumo_origem(self):
        """Sidebar: soma por origem (Cupom Fiscal / Nota Fiscal / Recibo, etc.)
        do total vendido, do valor já conciliado e da diferença pendente."""
        while self._resumo_lay.count():
            item = self._resumo_lay.takeAt(0)
            w = item.widget()
            if w:
                w.deleteLater()

        df = self._df_vendas
        if df is None or df.empty or "origem" not in df.columns:
            lbl = QLabel("Sem dados.")
            lbl.setObjectName("label_sec")
            self._resumo_lay.addWidget(lbl)
            return

        origens = sorted(df["origem"].astype(str).unique())
        tot_geral   = 0.0
        concil_geral = 0.0
        for origem in origens:
            sub    = df[df["origem"].astype(str) == origem]
            total  = float(sub["valor"].sum())
            pend   = float(sub["saldo_rest"].sum()) if "saldo_rest" in sub.columns else 0.0
            concil = total - pend
            tot_geral    += total
            concil_geral += concil
            self._resumo_lay.addWidget(self._linha_resumo(origem, total, concil, pend))

        self._resumo_lay.addWidget(_separador())
        self._resumo_lay.addWidget(
            self._linha_resumo("Total geral", tot_geral, concil_geral,
                                tot_geral - concil_geral, negrito=True)
        )

    # ── Overrides obrigatórios ────────────────────────────────────────────────
    def _build_seletores(self, layout):
        raise NotImplementedError

    def _executar(self):
        raise NotImplementedError

    # ── Lógica interna ────────────────────────────────────────────────────────
    def _limpar(self):
        self._tbl_vendas.setRowCount(0)
        self._tbl_banco.setRowCount(0)
        self._df_vendas = None
        self._df_banco  = None
        self._hist_manual.clear()
        self._btn_desfazer.setEnabled(False)
        self._btn_manual.setEnabled(False)
        self._lbl_log.clear()
        self._progress.setValue(0)
        self._progress.hide()
        self._lbl_dica.hide()
        self._atualizar_badges(None, None)
        self._atualizar_opcoes_filtro()
        self._atualizar_soma_selecao(0.0, 0.0, 0, 0)
        self._atualizar_resumo_origem()
        self._grp_sel.setChecked(True)  # reabre "Arquivos de entrada" ao limpar

    def _validar_entradas(self, *itens) -> bool:
        """itens = (caminho, rótulo, tipos). Mostra o 1º problema encontrado; True se tudo ok."""
        msg = validar_entradas(*itens)
        if msg:
            QMessageBox.warning(self, "Arquivo inválido", msg)
            return False
        return True

    def _exportar_excel(self):
        dv, db = self._df_vendas, self._df_banco
        if (dv is None or dv.empty) and (db is None or db.empty):
            QMessageBox.information(self, "Exportar", "Execute a conciliação antes de exportar.")
            return
        titulo = self._titulo_export()
        path, _ = QFileDialog.getSaveFileName(
            self, "Exportar Excel", f"{titulo}_{datetime.now():%Y%m%d}.xlsx", "Excel (*.xlsx)")
        if not path:
            return
        resumo: dict = {}
        abas: dict = {}
        for nome, df in (("Vendas", dv), ("Banco", db)):
            if df is None or df.empty:
                continue
            abas[nome] = df
            if "status" in df.columns:
                resumo[f"{nome} — conciliados"] = int((df["status"] == "conciliado").sum())
                resumo[f"{nome} — pendentes"] = int((df["status"] == "pendente").sum())
        u = get_current_user() or {}
        try:
            exportar_excel(path, abas, resumo, titulo=titulo,
                           usuario=u.get("nome") or u.get("username"))
            QMessageBox.information(self, "Exportar", f"Arquivo gerado:\n{path}")
        except Exception as e:
            log.exception("Falha ao exportar conciliação")
            QMessageBox.critical(self, "Erro ao exportar", str(e))

    def _titulo_export(self) -> str:
        return type(self).__name__.replace("Widget", "").replace("Conciliacao", "Conciliação ").strip() or "Conciliação"

    def _iniciar_worker(self, fn, *args, **kwargs):
        self._btn_exec.setEnabled(False)
        self._progress.show()
        self._progress.setValue(0)
        self._btn_cancelar.setEnabled(True)
        self._btn_cancelar.show()
        self._lbl_log.clear()
        self._worker = ConciliacaoWorker(fn, *args, **kwargs)
        self._worker.progresso.connect(self._progress.setValue)
        self._worker.log.connect(self._lbl_log.setText)
        self._worker.concluido.connect(self._on_concluido)
        self._worker.erro.connect(self._on_erro)
        self._worker.cancelado.connect(self._on_cancelado)
        self._worker.start()

    def _cancelar_worker(self):
        if self._worker is not None and self._worker.isRunning():
            self._btn_cancelar.setEnabled(False)
            self._lbl_log.setText("Cancelando…")
            self._worker.cancelar()

    def _on_cancelado(self):
        self._progress.hide()
        self._btn_cancelar.hide()
        self._btn_exec.setEnabled(True)
        self._lbl_log.setText("Conciliação cancelada.")

    def _on_concluido(self, dv, db):
        self._btn_cancelar.hide()
        self._progress.hide()
        self._btn_exec.setEnabled(True)
        self._df_vendas = dv.copy()
        self._df_banco  = db.copy()
        self._hist_manual.clear()
        self._btn_desfazer.setEnabled(False)
        self._atualizar_opcoes_filtro()
        self._reaplicar_tabelas()
        self._atualizar_badges(dv, db)
        self._atualizar_soma_selecao(0.0, 0.0, 0, 0)
        self._atualizar_resumo_origem()
        if not self._compacto:
            self._lbl_dica.show()
        self._grp_sel.setChecked(False)  # recolhe "Arquivos de entrada" p/ dar espaço às tabelas

    def _on_erro(self, msg):
        self._btn_cancelar.hide()
        self._progress.hide()
        self._btn_exec.setEnabled(True)
        QMessageBox.critical(self, "Erro na conciliação", msg)

    def _atualizar_badges(self, dv, db):
        if dv is not None and not dv.empty:
            cv = (dv["status"] == "conciliado").sum()
            pv = (dv["status"] == "pendente").sum()
        else:
            cv = pv = 0
        if db is not None and not db.empty:
            cb = (db["status"] == "conciliado").sum()
            pb = (db["status"] == "pendente").sum()
        else:
            cb = pb = 0

        self._badge_v_conc.setText(f"{cv} concil.")
        self._badge_v_pend.setText(f"{pv} pend.")
        self._badge_b_conc.setText(f"{cb} concil.")
        self._badge_b_pend.setText(f"{pb} pend.")

    def _on_selecao_changed(self):
        """Habilita botão de conciliação manual e atualiza a soma da seleção."""
        sel_v = self._tbl_vendas.selectionModel().selectedRows()
        sel_b = self._tbl_banco.selectionModel().selectedRows()
        pode = bool(sel_v) and bool(sel_b) and self._df_vendas is not None and self._df_banco is not None
        self._btn_manual.setEnabled(pode)

        soma_v = 0.0
        if self._df_vendas is not None:
            for idx in sel_v:
                orig = self._tbl_vendas.item(idx.row(), 0).data(ROW_INDEX_ROLE)
                soma_v += float(self._df_vendas.at[orig, "valor"])

        soma_b = 0.0
        if self._df_banco is not None:
            for idx in sel_b:
                orig = self._tbl_banco.item(idx.row(), 0).data(ROW_INDEX_ROLE)
                soma_b += float(self._df_banco.at[orig, "VALOR"])

        self._atualizar_soma_selecao(soma_v, soma_b, len(sel_v), len(sel_b))

    # ── Conciliação Manual ────────────────────────────────────────────────────
    def _novo_par_id(self) -> str:
        self._par_counter += 1
        return f"M{self._par_counter:04d}"

    def _conciliar_manual(self):
        if self._df_vendas is None or self._df_banco is None:
            return

        rows_v = sorted({idx.row() for idx in self._tbl_vendas.selectionModel().selectedRows()})
        rows_b = sorted({idx.row() for idx in self._tbl_banco.selectionModel().selectedRows()})

        if not rows_v or not rows_b:
            return

        # Coleta índices originais no DataFrame
        ivs = [self._tbl_vendas.item(r, 0).data(ROW_INDEX_ROLE) for r in rows_v]
        ibs = [self._tbl_banco.item(r, 0).data(ROW_INDEX_ROLE) for r in rows_b]

        # Checa se algum item já conciliado
        ja_conc_v = [iv for iv in ivs if self._df_vendas.at[iv, "status"] == "conciliado"]
        ja_conc_b = [ib for ib in ibs if self._df_banco.at[ib, "status"] == "conciliado"]
        if ja_conc_v or ja_conc_b:
            resp = QMessageBox.question(
                self, "Atenção",
                "Alguns itens já estão conciliados. Deseja forçar o par mesmo assim?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if resp != QMessageBox.StandardButton.Yes:
                return

        par_id = self._novo_par_id()

        # Aplica nos DataFrames
        for iv in ivs:
            old_par = str(self._df_vendas.at[iv, "par_banco"])
            self._df_vendas.at[iv, "par_banco"] = (
                (old_par + "," if old_par else "") + par_id
            )
            self._df_vendas.at[iv, "status"]    = "conciliado"
            self._df_vendas.at[iv, "saldo_rest"] = 0.0

        for ib in ibs:
            old_par = str(self._df_banco.at[ib, "par_venda"])
            self._df_banco.at[ib, "par_venda"] = (
                (old_par + "," if old_par else "") + par_id
            )
            self._df_banco.at[ib, "status"]    = "conciliado"
            self._df_banco.at[ib, "saldo_rest"] = 0.0

        self._hist_manual.append({"par_id": par_id, "ivs": ivs, "ibs": ibs})
        self._btn_desfazer.setEnabled(True)

        # Rebate nas tabelas
        self._reaplicar_tabelas()
        self._atualizar_badges(self._df_vendas, self._df_banco)
        self._atualizar_soma_selecao(0.0, 0.0, 0, 0)
        self._atualizar_resumo_origem()
        self._lbl_log.setText(f"Par manual {par_id} criado — {len(ivs)} venda(s) × {len(ibs)} banco(s).")

    def _desfazer_ultimo(self):
        if not self._hist_manual:
            return

        entrada = self._hist_manual.pop()
        par_id  = entrada["par_id"]

        def _remover_par(val: str, pid: str) -> str:
            partes = [p for p in val.split(",") if p and p != pid]
            return ",".join(partes)

        for iv in entrada["ivs"]:
            self._df_vendas.at[iv, "par_banco"] = _remover_par(
                str(self._df_vendas.at[iv, "par_banco"]), par_id
            )
            # Recalcula status
            novo_par = self._df_vendas.at[iv, "par_banco"]
            if not novo_par:
                self._df_vendas.at[iv, "status"]    = "pendente"
                self._df_vendas.at[iv, "saldo_rest"] = self._df_vendas.at[iv, "valor"]

        for ib in entrada["ibs"]:
            self._df_banco.at[ib, "par_venda"] = _remover_par(
                str(self._df_banco.at[ib, "par_venda"]), par_id
            )
            novo_par = self._df_banco.at[ib, "par_venda"]
            if not novo_par:
                self._df_banco.at[ib, "status"]    = "pendente"
                self._df_banco.at[ib, "saldo_rest"] = self._df_banco.at[ib, "VALOR"]

        if not self._hist_manual:
            self._btn_desfazer.setEnabled(False)

        self._reaplicar_tabelas()
        self._atualizar_badges(self._df_vendas, self._df_banco)
        self._atualizar_soma_selecao(0.0, 0.0, 0, 0)
        self._atualizar_resumo_origem()
        self._lbl_log.setText(f"Par {par_id} desfeito.")

    # ── Preenchimento de tabelas ──────────────────────────────────────────────
    def _preencher_tabela_vendas(self, df):
        self._tbl_vendas.setRowCount(0)
        if df is None or df.empty:
            return
        for orig_idx, row in df.iterrows():
            r = self._tbl_vendas.rowCount()
            self._tbl_vendas.insertRow(r)
            status = str(row.get("status", ""))
            vals = [
                str(row.get("referencia", row.get("DT_VENDA", ""))),
                _fmt(row.get("valor", row.get("VALOR", 0))),
                _status_label(status),
                str(row.get("par_banco", "")),
            ]
            for c, v in enumerate(vals):
                item = _cell(v, status, negrito=(c == 2))
                item.setData(ROW_INDEX_ROLE, orig_idx)
                self._tbl_vendas.setItem(r, c, item)

    def _preencher_tabela_banco(self, df):
        self._tbl_banco.setRowCount(0)
        if df is None or df.empty:
            return
        for orig_idx, row in df.iterrows():
            r = self._tbl_banco.rowCount()
            self._tbl_banco.insertRow(r)
            status = str(row.get("status", ""))
            vals = [
                str(row.get("DT_VENDA", row.get("DT_RECEB", ""))),
                str(row.get("TIPO", "")),
                _fmt(row.get("VALOR", 0)),
                _status_label(status),
                str(row.get("par_venda", "")),
            ]
            for c, v in enumerate(vals):
                item = _cell(v, status, negrito=(c == 3))
                item.setData(ROW_INDEX_ROLE, orig_idx)
                self._tbl_banco.setItem(r, c, item)
