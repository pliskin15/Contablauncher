"""
ui/analise_evolucao.py — aba Evolução: pontualidade mês a mês de cada colaborador (linhas).

Gestor e admin veem todos; o auditor vê só a própria linha e a da equipe (quem decide é
core/analise_logic.evolucao_pontualidade). Sem lançamento com veredito no mês = sem ponto (a linha abre).
"""
from __future__ import annotations

from PyQt6.QtCore import QPoint, Qt
from PyQt6.QtGui import QColor
from PyQt6.QtWidgets import (
    QCheckBox, QComboBox, QFrame, QGridLayout, QHBoxLayout, QHeaderView, QLabel, QScrollArea,
    QTableWidget, QTableWidgetItem, QToolTip, QVBoxLayout, QWidget,
)
from matplotlib.figure import Figure

from theme import COLORS
from ui.analise_comum import CanvasRolavel, _btn, _label_sec, _TabelaEncadeada

C = COLORS

# Paleta categórica (ordem fixa, separável por daltônicos) para fundo claro e escuro.
CORES_CLARO  = ["#257de0", "#f47230", "#00b894", "#f2a600", "#ee7fac", "#008a17", "#6a4ce2", "#ec4647"]
CORES_ESCURO = ["#338ced", "#e76624", "#00a888", "#d28e05", "#e24d8b", "#0aac23", "#9887ef", "#eb6263"]
TRACOS = ["-", (0, (6, 2)), (0, (1.5, 1.5)), (0, (6, 2, 1.5, 2))]    # do 9º em diante a cor repete com outro traço
PERIODOS = [("Últimos 6 meses", 6), ("Últimos 12 meses", 12), ("Todos os meses", 0)]
EQUIPE = "Equipe"


def _paleta() -> list[str]:
    return CORES_ESCURO if QColor(C["SURFACE"]).lightness() < 128 else CORES_CLARO


def _curto(mes_full: str) -> str:
    nome, ano = mes_full.split("/")
    return f"{nome[:3]}/{ano[2:]}"


def _pct(v) -> str:
    return "—" if v is None else f"{v:.1f}%".replace(".", ",")


def rotulos_que_cabem(finais: list[tuple[str, float]], minimo: float) -> list[tuple[str, float]]:
    """Dos (nome, valor) no fim das linhas, os que podem ser escritos sem encostar em outro."""
    return [(n, v) for i, (n, v) in enumerate(finais)
            if all(abs(v - w) >= minimo for j, (_, w) in enumerate(finais) if j != i)]


class AbaEvolucao(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self._dados: dict = {}
        self._ordem: list[str] = []                          # posição na paleta: não muda depois de atribuída
        self._estilo: dict[str, tuple[str, object]] = {}     # colaborador → (cor, traço)
        self._checks: dict[str, QCheckBox] = {}
        self._desmarcados: set[str] = set()
        self._canvas = self._ax = self._guia = None

        outer = QVBoxLayout(self); outer.setContentsMargins(0, 0, 0, 0)
        scroll = QScrollArea(); scroll.setWidgetResizable(True); scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.verticalScrollBar().setSingleStep(40)
        outer.addWidget(scroll)
        conteudo = QWidget(); scroll.setWidget(conteudo)
        lay = QVBoxLayout(conteudo); lay.setContentsMargins(10, 10, 10, 10); lay.setSpacing(10)

        topo = QHBoxLayout()
        topo.addWidget(_label_sec("Evolução da pontualidade")); topo.addStretch()
        self._cb_periodo = QComboBox(); self._cb_periodo.setMinimumWidth(170)
        for txt, n in PERIODOS: self._cb_periodo.addItem(txt, n)
        self._cb_periodo.setCurrentIndex(1)
        self._cb_periodo.currentIndexChanged.connect(self._desenhar)
        self._b_todos = _btn("Marcar todos", largura=120); self._b_nenhum = _btn("Desmarcar todos", largura=140)
        for b, v in ((self._b_todos, True), (self._b_nenhum, False)):
            b.setObjectName("btn_secundario"); b.clicked.connect(lambda _=False, v=v: self._marcar(v))
            topo.addWidget(b)
        topo.addWidget(self._cb_periodo)
        lay.addLayout(topo)

        self._dica = QLabel("Clique em Analisar para carregar.")
        self._dica.setWordWrap(True)
        lay.addWidget(self._dica)

        self._legenda = QWidget(); self._grade = QGridLayout(self._legenda)
        self._grade.setContentsMargins(0, 0, 0, 0); self._grade.setHorizontalSpacing(18); self._grade.setVerticalSpacing(4)
        lay.addWidget(self._legenda)

        self._area = QWidget(); self._area.setLayout(QVBoxLayout()); self._area.layout().setContentsMargins(0, 0, 0, 0)
        self._area.setMinimumHeight(400)
        lay.addWidget(self._area)

        lay.addWidget(_label_sec("Mês a mês"))
        self._tbl = _TabelaEncadeada(0, 0)
        self._tbl.verticalHeader().setVisible(False)
        self._tbl.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self._tbl.setAlternatingRowColors(True)
        lay.addWidget(self._tbl)
        lay.addStretch()

    # ── dados ────────────────────────────────────────────────────────────────
    def atualizar(self, evolucao: dict) -> None:
        self._dados = evolucao or {}
        colab = self._dados.get("colaboradores") or {}
        # quem tem dados no último mês vem primeiro e marcado; quem não lança mais começa desmarcado
        nomes = sorted(colab, key=lambda n: (colab[n][-1] is None, n.lower()))
        novos = [n for n in nomes if n not in self._ordem]
        self._ordem += novos
        if len(nomes) > 1:
            self._desmarcados |= {n for n in novos if colab[n][-1] is None}
        pal = _paleta()
        self._estilo = {n: (pal[i % len(pal)], TRACOS[(i // len(pal)) % len(TRACOS)]) for i, n in enumerate(self._ordem)}
        self._dica.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:8pt;background:transparent;border:none;")
        self._montar_legenda(nomes)
        self._desenhar()

    def _montar_legenda(self, nomes: list[str]) -> None:
        while self._grade.count():
            it = self._grade.takeAt(0)
            if it.widget(): it.widget().deleteLater()
        self._checks = {}
        for i, n in enumerate([*nomes, EQUIPE] if nomes else []):
            chk = QCheckBox("Equipe (todos)" if n == EQUIPE else n)
            chk.setChecked(n not in self._desmarcados)
            chk.toggled.connect(lambda v, n=n: self._alternar(n, v))
            self._checks[n] = chk
            linha = QWidget(); l = QHBoxLayout(linha); l.setContentsMargins(0, 0, 0, 0); l.setSpacing(6)
            l.addWidget(_Amostra(*self._estilo_de(n))); l.addWidget(chk); l.addStretch()
            self._grade.addWidget(linha, i // 6, i % 6)
        self._b_todos.setVisible(len(nomes) > 1); self._b_nenhum.setVisible(len(nomes) > 1)

    def _estilo_de(self, nome: str):
        return (C["TEXTO_SEC"], (0, (6, 4))) if nome == EQUIPE else self._estilo[nome]

    def _alternar(self, nome: str, marcado: bool) -> None:
        (self._desmarcados.discard if marcado else self._desmarcados.add)(nome)
        self._desenhar()

    def _marcar(self, valor: bool) -> None:
        for n, chk in self._checks.items():
            if n == EQUIPE: continue
            chk.blockSignals(True); chk.setChecked(valor); chk.blockSignals(False)
            (self._desmarcados.discard if valor else self._desmarcados.add)(n)
        self._desenhar()

    def _recorte(self) -> tuple[list[str], dict[str, list]]:
        """(meses, {nome: valores}) do período escolhido, só dos marcados."""
        meses = self._dados.get("meses") or []
        n = self._cb_periodo.currentData() or len(meses)
        series = {**(self._dados.get("colaboradores") or {}), EQUIPE: self._dados.get("equipe") or []}
        return meses[-n:], {k: v[-n:] for k, v in series.items() if k not in self._desmarcados and k in self._checks}

    # ── desenho ──────────────────────────────────────────────────────────────
    def _desenhar(self, *_):
        QToolTip.hideText()
        lay = self._area.layout()
        while lay.count():
            it = lay.takeAt(0)
            if it.widget(): it.widget().deleteLater()
        self._canvas = self._ax = self._guia = None
        meses, series = self._recorte()
        self._preencher_tabela(meses, series)
        com_ponto = {n: v for n, v in series.items() if any(x is not None for x in v)}
        if not meses or not com_ponto:
            self._dica.setText("Nenhum colaborador marcado com pontualidade no período."
                               if self._checks else "Sem dados de pontualidade para mostrar.")
            return
        txt = ("Percentual de dias entregues no prazo em cada mês, pela mesma conta da aba Gestão. "
               "Passe o mouse no gráfico para ver os valores.")
        if any(not c.isChecked() for c in self._checks.values()):
            txt += " Quem não tem dados no último mês começa desmarcado."
        if self._dados.get("parcial") == meses[-1]:
            txt += f" {_curto(meses[-1])} ainda está em andamento: o valor pode mudar."
        if len(meses) == 1:
            txt += " Com um mês só não há evolução; a linha aparece a partir do segundo."
        self._dica.setText(txt)

        fig = Figure(figsize=(10, 4.2)); fig.patch.set_facecolor(C["SURFACE"])
        ax = fig.add_subplot(111); ax.set_facecolor(C["SURFACE"])
        valores = [x for v in com_ponto.values() for x in v if x is not None]
        base = max(0, int((min(valores) - 4) // 10) * 10)
        xs = range(len(meses))
        for nome, v in com_ponto.items():
            cor, traco = self._estilo_de(nome)
            equipe = nome == EQUIPE
            ax.plot(xs, [float("nan") if x is None else x for x in v], color=cor, linestyle=traco,
                    linewidth=1.5 if equipe else 2, marker=None if equipe and len(meses) > 1 else "o", markersize=8,
                    markeredgecolor=C["SURFACE"], markeredgewidth=1.5, zorder=2 if equipe else 3,
                    solid_joinstyle="round", solid_capstyle="round", clip_on=False)
        ax.set_ylim(base, 100); ax.set_xlim(-0.3, len(meses) - 0.7)
        ax.set_xticks(list(xs), [_curto(m) for m in meses])
        ax.yaxis.set_major_formatter(lambda y, _p: f"{y:.0f}%")
        ax.tick_params(colors=C["TEXTO_SEC"], labelsize=9, length=0)
        ax.grid(True, axis="y", color=C["BORDA"], linewidth=1); ax.set_axisbelow(True)
        for s in ax.spines.values(): s.set_visible(False)
        finais = [(n, v[-1]) for n, v in com_ponto.items() if v[-1] is not None]
        for n, y in rotulos_que_cabem(finais, (100 - base) * 0.055):
            ax.annotate(f"{n}  {_pct(y)}", (len(meses) - 1, y), xytext=(10, 0), textcoords="offset points",
                        va="center", fontsize=9, color=C["TEXTO"], annotation_clip=False)
        self._guia = ax.axvline(0, color=C["TEXTO_SEC"], linewidth=1, visible=False, zorder=1)
        fig.subplots_adjust(left=0.05, right=0.86, top=0.95, bottom=0.09)
        self._ax = ax
        self._canvas = CanvasRolavel(fig)
        self._canvas.mpl_connect("motion_notify_event", self._ao_mover)
        self._canvas.mpl_connect("axes_leave_event", self._ao_sair)
        lay.addWidget(self._canvas)

    def texto_do_mes(self, i: int) -> str:
        meses, series = self._recorte()
        linhas = sorted(((v[i], n) for n, v in series.items() if v[i] is not None), key=lambda t: (-t[0], t[1]))
        return "\n".join([meses[i], *(f"{_pct(v)}   {n}" for v, n in linhas)]) if linhas else f"{meses[i]}\nsem dados"

    def _ao_mover(self, e) -> None:
        if e.inaxes is not self._ax or e.xdata is None:
            return
        i = min(max(round(e.xdata), 0), len(self._recorte()[0]) - 1)
        if not self._guia.get_visible() or self._guia.get_xdata()[0] != i:
            self._guia.set_xdata([i, i]); self._guia.set_visible(True); self._canvas.draw_idle()
        if e.guiEvent is not None:
            QToolTip.showText(e.guiEvent.globalPosition().toPoint() + QPoint(14, 0), self.texto_do_mes(i), self._canvas)

    def _ao_sair(self, _e) -> None:
        QToolTip.hideText()
        if self._guia is not None:
            self._guia.set_visible(False); self._canvas.draw_idle()

    def _preencher_tabela(self, meses, series) -> None:
        self._tbl.setRowCount(0); self._tbl.setColumnCount(len(meses) + 2 if meses else 0)
        if not meses: return
        self._tbl.setHorizontalHeaderLabels(["Colaborador", *(_curto(m) for m in meses), "Variação"])
        for nome, v in series.items():
            r = self._tbl.rowCount(); self._tbl.insertRow(r)
            validos = [x for x in v if x is not None]
            dif = validos[-1] - validos[0] if len(validos) > 1 else None
            txt_dif = "—" if dif is None else f"{dif:+.1f} pp".replace(".", ",")
            for c, t in enumerate(["Equipe (todos)" if nome == EQUIPE else nome, *map(_pct, v), txt_dif]):
                it = QTableWidgetItem(t)
                it.setTextAlignment((Qt.AlignmentFlag.AlignRight if c else Qt.AlignmentFlag.AlignLeft)
                                    | Qt.AlignmentFlag.AlignVCenter)
                if c == len(meses) + 1:
                    it.setToolTip("Último mês com dados menos o primeiro do período, em pontos percentuais")
                    if dif: it.setForeground(QColor(C["POSITIVO"] if dif > 0 else C["NEGATIVO"]))
                self._tbl.setItem(r, c, it)
        hh = self._tbl.horizontalHeader()
        hh.setSectionResizeMode(QHeaderView.ResizeMode.Stretch if len(meses) <= 12 else QHeaderView.ResizeMode.ResizeToContents)
        hh.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self._tbl.resizeRowsToContents()
        self._tbl.setFixedHeight(hh.sizeHint().height() + 24
                                 + sum(self._tbl.rowHeight(r) for r in range(self._tbl.rowCount())))


class _Amostra(QWidget):
    """Tracinho com a cor e o traço da linha, ao lado do nome (a legenda)."""
    def __init__(self, cor, traco, parent=None):
        super().__init__(parent)
        self._cor, self._traco = cor, traco
        self.setFixedSize(26, 14)

    def paintEvent(self, _e):
        from PyQt6.QtGui import QPainter, QPen
        p = QPainter(self); p.setRenderHint(QPainter.RenderHint.Antialiasing)
        caneta = QPen(QColor(self._cor), 2.4)
        if self._traco != "-":
            caneta.setDashPattern([max(0.5, x / 2) for x in self._traco[1]])
        p.setPen(caneta); p.drawLine(1, 7, 25, 7); p.end()
