"""
ui/controle_termos.py — menu "Controle de Termos": visão gerencial dos termos cobrados nas lojas.

Mesmas visões da aba "Controle de termos" da Plataforma Web (o cálculo é da web, app/termos.py):
cartões, funil do valor, divergências entre o início e o fim, pendentes por idade, por regional e
loja, por auditor, colaboradores, reincidência e forma de pagamento. Clique numa linha com caixa
→ abre o dia no Controle de Lojas (mesmo caminho das novidades).
Meses: seletor moderno (ui/seletor_meses.py), um ou vários, avulsos ou em faixa.
Lojas: as dos perfis do usuário nos meses escolhidos (admin: todas as dos perfis).
"""
from __future__ import annotations

from PyQt6.QtCore import QRectF, Qt, pyqtSignal
from PyQt6.QtGui import QColor, QPainter, QPainterPath
from PyQt6.QtWidgets import (
    QComboBox, QFrame, QGridLayout, QHBoxLayout, QHeaderView, QLabel, QLineEdit, QScrollArea, QTableWidget,
    QTableWidgetItem, QVBoxLayout, QWidget,
)

from config import MESES_PTBR
from core import fechamento_web as fw
from theme import COLORS
from ui.fechamento_web import _ComTarefas, _botao, _rotulo, _secao
from ui.seletor_meses import SeletorMeses

C = COLORS
SERIE_1, SERIE_2 = "#2a78d6", "#eb6834"                    # cobrado, assinado (paleta de referência)
FUNIL = ("#86b6ef", "#5598e7", "#2a78d6", "#1c5cab", "#184f95")
IDADE = ("#0ca30c", "#fab219", "#ec835a", "#d03b3b")


class _Barra(QWidget):
    """Barra horizontal fina (4px de canto na ponta), proporção 0..1."""

    def __init__(self, fracoes: list[tuple[float, str]], altura: int = 7, dica: str = "", parent=None):
        super().__init__(parent)
        self._fracoes = fracoes
        self._altura = altura
        self.setMinimumHeight(len(fracoes) * (altura + 2) + 6)
        self.setToolTip(dica)

    def paintEvent(self, _e):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        y = (self.height() - len(self._fracoes) * (self._altura + 2)) / 2
        for frac, cor in self._fracoes:
            w = max(2.0, (self.width() - 4) * max(0.0, min(1.0, frac)))
            r = QRectF(2, y, w, self._altura)
            path = QPainterPath()
            path.addRoundedRect(r, 3, 3)
            path.addRect(QRectF(2, y, min(4, w), self._altura))      # base reta (sai do eixo)
            p.fillPath(path.simplified(), QColor(cor))
            y += self._altura + 2
        p.end()


def _tile(rotulo: str, valor: str, sub: str = "", alerta: bool = False) -> QFrame:
    f = QFrame()
    f.setObjectName("tile_termos")
    borda = f"border-left:3px solid {C['NEGATIVO']};" if alerta else ""
    f.setStyleSheet(f"QFrame#tile_termos{{background:{C['SURFACE']};border:1px solid {C['BORDA']};border-radius:8px;{borda}}}")
    l = QVBoxLayout(f)
    l.setContentsMargins(12, 8, 12, 10)
    l.setSpacing(1)
    l.addWidget(_rotulo(rotulo, 8.5, C["TEXTO_SEC"]))
    l.addWidget(_rotulo(valor, 14, negrito=True))
    if sub:
        l.addWidget(_rotulo(sub, 8, C["TEXTO_SEC"]))
    return f


def _tabela(cabecalho: list[str], linhas: list[list], esticar: int | None = None, barras: dict | None = None,
            ao_clicar=None, ids: list | None = None, max_altura: int = 360) -> QTableWidget:
    """`barras`: {coluna: [list[(fração, cor)], ...]} desenha barras naquela coluna."""
    t = QTableWidget(len(linhas), len(cabecalho))
    t.setHorizontalHeaderLabels(cabecalho)
    t.verticalHeader().setVisible(False)
    t.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
    t.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
    t.setWordWrap(True)
    t.setStyleSheet("font-size:9pt;")
    for r, linha in enumerate(linhas):
        for c, v in enumerate(linha):
            it = QTableWidgetItem(str(v))
            if isinstance(v, str) and v.startswith("R$"):
                it.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            t.setItem(r, c, it)
    for col, lista in (barras or {}).items():
        for r, (fr, dica) in enumerate(lista):
            t.setCellWidget(r, col, _Barra(fr, dica=dica))
    cab = t.horizontalHeader()
    for c in range(len(cabecalho)):
        cab.setSectionResizeMode(c, QHeaderView.ResizeMode.ResizeToContents)
    for col in (barras or {}):
        cab.setSectionResizeMode(col, QHeaderView.ResizeMode.Stretch)
    if esticar is not None:
        cab.setSectionResizeMode(esticar, QHeaderView.ResizeMode.Stretch)
    t.resizeRowsToContents()
    altura = cab.height() + sum(t.rowHeight(r) for r in range(t.rowCount())) + 6
    t.setFixedHeight(min(max(altura, 44), max_altura))
    if ao_clicar and ids:
        t.setCursor(Qt.CursorShape.PointingHandCursor)
        t.cellDoubleClicked.connect(lambda r, _c: ao_clicar(ids[r]) if r < len(ids) and ids[r] else None)
        t.setToolTip("Clique duas vezes para abrir o dia da loja")
    return t


def _f(v) -> float:
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


class ControleTermosWidget(QWidget, _ComTarefas):
    voltar = pyqtSignal()

    def __init__(self, usuario: dict, parent=None):
        super().__init__(parent)
        self._usuario = usuario
        self._perfis: list[dict] | None = None

        root = QVBoxLayout(self)
        root.setContentsMargins(24, 18, 24, 12)
        root.setSpacing(8)
        topo = QHBoxLayout()
        titulo = QLabel("Controle de Termos (TESTE)")
        titulo.setObjectName("tela_titulo")
        topo.addWidget(titulo)
        topo.addStretch()
        bv = _botao("← Voltar", secundario=True)
        bv.clicked.connect(self.voltar)
        topo.addWidget(bv)
        root.addLayout(topo)

        filtros = QHBoxLayout()
        self._seletor = SeletorMeses()
        self._seletor.aplicado.connect(lambda _m: self.carregar())
        filtros.addWidget(self._seletor)
        filtros.addSpacing(16)
        self._cb_regional = QComboBox()
        self._cb_auditor = QComboBox()
        for cb, rot in ((self._cb_regional, "Regional"), (self._cb_auditor, "Auditor")):
            filtros.addWidget(_rotulo(rot, 9, C["TEXTO_SEC"]))
            cb.setMinimumWidth(160)
            cb.addItem("Todos" if cb is self._cb_auditor else "Todas", "")
            cb.activated.connect(lambda _i: self.carregar())
            filtros.addWidget(cb)
        filtros.addWidget(_rotulo("Divergência a partir de R$", 9, C["TEXTO_SEC"]))
        self._e_limite = QLineEdit("10,00")
        self._e_limite.setFixedWidth(80)
        self._e_limite.editingFinished.connect(self.carregar)
        filtros.addWidget(self._e_limite)
        filtros.addStretch()
        self._status = _rotulo("", 8.5, C["TEXTO_SEC"])
        filtros.addWidget(self._status)
        b = _botao("Atualizar", secundario=True)
        b.clicked.connect(self.carregar)
        filtros.addWidget(b)
        root.addLayout(filtros)

        self._scroll = QScrollArea()
        self._scroll.setWidgetResizable(True)
        self._scroll.setStyleSheet("QScrollArea{border:none;background:transparent;}")
        root.addWidget(self._scroll, 1)
        self.carregar()

    # ── dados ────────────────────────────────────────────────────────────────
    def carregar(self) -> None:
        self._status.setText("Carregando…")
        meses = self._seletor.meses()
        ano, mes = int(meses[-1][:4]), int(meses[-1][5:7])
        nomes = [f"{MESES_PTBR[int(m[5:7]) - 1]}/{m[:4]}" for m in meses]
        regional, auditor, limite = self._cb_regional.currentData() or "", self._cb_auditor.currentData() or "", \
            self._e_limite.text().strip()

        def buscar():
            if self._perfis is None:
                from core.controle_logic import carregar_perfis
                self._perfis = carregar_perfis(self._usuario)
            lojas = fw.lojas_dos_perfis(self._perfis, nomes) or fw.lojas_dos_perfis(self._perfis)
            if not lojas:
                raise fw.ErroWeb("Nenhuma loja nos seus perfis do Controle de Lojas.")
            return fw.controle_termos(lojas, ano, mes, regional, auditor, limite, meses)

        self._rodar(buscar, ok=self._montar, falha=lambda m: self._status.setText(m))

    def _preencher_combo(self, cb: QComboBox, itens: list[str]) -> None:
        atual = cb.currentData() or ""
        cb.blockSignals(True)
        cb.clear()
        cb.addItem("Todos" if cb is self._cb_auditor else "Todas", "")
        for x in itens:                      # texto, ou {"login", "nome"} (auditores)
            if isinstance(x, dict):
                cb.addItem(x.get("nome") or x.get("login"), x.get("login"))
            else:
                cb.addItem(x, x)
        i = cb.findData(atual)
        cb.setCurrentIndex(i if i >= 0 else 0)
        cb.blockSignals(False)

    def _abrir_dia(self, caso: dict) -> None:
        janela = self.window()
        if hasattr(janela, "_abrir_dia_fechamento"):
            janela._abrir_dia_fechamento({"loja": caso["loja"], "data": caso["data"],
                                          "fechamento_id": caso["fechamento_id"]})

    # ── tela ─────────────────────────────────────────────────────────────────
    def _montar(self, p: dict) -> None:
        from datetime import datetime
        self._status.setText(f"Atualizado às {datetime.now():%H:%M}")
        self._preencher_combo(self._cb_regional, p.get("regionais", []))
        self._preencher_combo(self._cb_auditor, p.get("auditores", []))
        nomes = {a["login"]: a.get("nome") or a["login"] for a in p.get("auditores", []) if isinstance(a, dict)}
        for a in p.get("por_auditor", []):
            a["nome"] = nomes.get(a["nome"], a["nome"])
        r = p["resumo"]
        w = QWidget()
        root = QVBoxLayout(w)
        root.setContentsMargins(0, 4, 8, 12)
        root.setSpacing(12)

        tiles = QGridLayout()
        tiles.setSpacing(10)
        dados = [
            ("Cobrado na análise", fw.brl(r["cobrado"]), f"{r['casos']} caixa(s) com termo", False),
            ("Assinado", fw.brl(r["assinado"]), f"{r['termos']} termo(s) · {r['assinados']} caixa(s)", False),
            ("Pendente", fw.brl(r["pendente"]), f"{r['pendentes']} caixa(s)"
             + (f" · {r['com_coordenador']} com o coordenador" if r["com_coordenador"] else ""), bool(r["pendentes"])),
            ("Tirado na reconferência", fw.brl(r["reduzido"]), f"{r['retirados']} cobrança(s) retirada(s)", False),
            ("Lojas com termo", f"{r['pct_lojas']:.0f}%", f"{r['lojas_com_termo']} de {r['lojas']} loja(s)", False),
            ("Ticket médio do termo", fw.brl(r["ticket_medio"]), "valor médio por termo assinado", False),
        ]
        for i, d in enumerate(dados):
            tiles.addWidget(_tile(*d), 0, i)
        root.addLayout(tiles)

        # funil + evolução
        linha = QHBoxLayout()
        linha.setSpacing(12)
        caixa, l = _secao("Funil do valor")
        l.addWidget(_rotulo("Do que a loja sugeriu até o que foi assinado. 100% = cobrado na análise.", 8.5,
                            C["TEXTO_SEC"], quebra=True))
        base = _f(r["cobrado"]) or 1.0
        maior = max((_f(e["valor"]) for e in p["funil"]), default=0) or 1.0
        g = QGridLayout()
        g.setHorizontalSpacing(10)
        for i, e in enumerate(p["funil"]):
            v = _f(e["valor"])
            g.addWidget(_rotulo(e["etapa"], 9, C["TEXTO_SEC"]), i, 0)
            g.addWidget(_Barra([(v / maior, FUNIL[i])], altura=16, dica=f"{e['etapa']}: {fw.brl(v)}"), i, 1)
            g.addWidget(_rotulo(f"{fw.brl(v)}  {100 * v / base:.0f}%", 9), i, 2)
        g.setColumnStretch(1, 1)
        l.addLayout(g)
        linha.addWidget(caixa, 1)

        caixa, l = _secao("Evolução — últimos 6 meses" if len(p.get("meses") or []) <= 1 else "Evolução — meses escolhidos")
        l.addWidget(_rotulo("■ Cobrado na análise    ■ Assinado", 8.5, C["TEXTO_SEC"]))
        ev = p["evolucao"]
        topo = max([_f(m["cobrado"]) for m in ev] + [_f(m["assinado"]) for m in ev] + [1.0])
        linhas = []
        barras = []
        for m in ev:
            nome = f"{MESES_PTBR[int(m['mes'][5:7]) - 1][:3]}/{m['mes'][2:4]}"
            linhas.append([nome, "", fw.brl(m["cobrado"]), fw.brl(m["assinado"]), fw.brl(m["pendente"])])
            barras.append(([(_f(m["cobrado"]) / topo, SERIE_1), (_f(m["assinado"]) / topo, SERIE_2)],
                           f"{nome}: cobrado {fw.brl(m['cobrado'])} · assinado {fw.brl(m['assinado'])}"))
        l.addWidget(_tabela(["Mês", "", "Cobrado", "Assinado", "Pendente"], linhas, barras={1: barras}))
        linha.addWidget(caixa, 1)
        root.addLayout(linha)

        # divergências
        caixa, l = _secao("Divergências entre o início e o fim")
        l.addWidget(_rotulo(f"Caixas em que o termo não bate com o ponto de partida. \"Acima\" conta a partir de "
                            f"{fw.brl(p['limite'])}. Clique duas vezes para abrir o dia.", 8.5, C["TEXTO_SEC"], quebra=True))
        mini = QHBoxLayout()
        for tipo in p["tipos_divergencia"]:
            mini.addWidget(_tile(tipo, str(len(p["divergencias"][tipo]))))
        l.addLayout(mini)
        casos = sorted(p["casos_divergentes"], key=lambda c: c["data"], reverse=True)
        if casos:
            l.addWidget(_tabela(["Caixa", "Loja", "Sugerido", "Cobrado", "Final", "Assinado", "Divergência"],
                                [[fw.data_br(c["data"]), c["loja"], fw.brl(c["sugerido"]), fw.brl(c["cobrado"]),
                                  fw.brl(c["final"]), fw.brl(c["assinado"]), " · ".join(c["divergencias"])] for c in casos],
                                esticar=6, ao_clicar=self._abrir_dia, ids=casos))
        root.addWidget(caixa)

        # pendentes por idade
        caixa, l = _secao("Pendentes por idade")
        l.addWidget(_rotulo("Dias (sem domingo) desde a cobrança do auditor. \"Com quem\" é quem precisa agir agora.",
                            8.5, C["TEXTO_SEC"]))
        faixas = QHBoxLayout()
        for i, fx in enumerate(p["faixas"]):
            grupo = p["idade"][fx]
            t = _tile(fx, str(len(grupo)), fw.brl(sum(_f(c["pendente"]) for c in grupo)))
            t.setStyleSheet(t.styleSheet() + f"QFrame#tile_termos{{border-left:3px solid {IDADE[i]};}}")
            faixas.addWidget(t)
        l.addLayout(faixas)
        pend = p["pendentes"]
        if pend:
            l.addWidget(_tabela(["Caixa", "Loja", "Situação", "Com quem", "Idade", "Pendente", "Parecer do auditor"],
                                [[fw.data_br(c["data"]), c["loja"], c["situacao"],
                                  c["com"] + (" (prazo da loja perdido)" if c["com"] == "Coordenador" else ""),
                                  f"{c['idade']} d", fw.brl(c["pendente"]), c["parecer"]] for c in pend],
                                esticar=6, ao_clicar=self._abrir_dia, ids=pend))
        root.addWidget(caixa)

        # por regional e por loja
        linha = QHBoxLayout()
        linha.setSpacing(12)
        for titulo, chave in (("Por regional", "por_regional"), ("Por loja", "por_loja")):
            caixa, l = _secao(titulo)
            dados_ = p[chave]
            maior = max((_f(x["cobrado"]) for x in dados_), default=0) or 1.0
            l.addWidget(_tabela([titulo.split()[-1].capitalize(), "", "Cobrado", "Assinado", "Pendente"],
                                [[x["nome"], "", fw.brl(x["cobrado"]), fw.brl(x["assinado"]), fw.brl(x["pendente"])]
                                 for x in dados_],
                                barras={1: [([(_f(x["cobrado"]) / maior, SERIE_1), (_f(x["assinado"]) / maior, SERIE_2)],
                                             f"cobrado {fw.brl(x['cobrado'])} · assinado {fw.brl(x['assinado'])}")
                                            for x in dados_]}))
            linha.addWidget(caixa, 1)
        root.addLayout(linha)

        # por auditor
        caixa, l = _secao("Por auditor")
        l.addWidget(_rotulo("\"Tirado\" é quanto a reconferência reduziu da cobrança da análise; a taxa é sobre o cobrado.",
                            8.5, C["TEXTO_SEC"]))
        aud = p["por_auditor"]
        l.addWidget(_tabela(["Auditor", "Caixas", "Cobrado", "Reconferidos", "Tirado", "Taxa de retirada", "%", "Assinado"],
                            [[a["nome"], a["casos"], fw.brl(a["cobrado"]), a["reconferidos"], fw.brl(a["reduzido"]), "",
                              f"{a['taxa_retirada']:.1f}%", fw.brl(a["assinado"])] for a in aud],
                            barras={5: [([(a["taxa_retirada"] / 100, SERIE_1)], f"{a['taxa_retirada']:.1f}% do cobrado")
                                        for a in aud]}))
        root.addWidget(caixa)

        # colaboradores e reincidência
        linha = QHBoxLayout()
        linha.setSpacing(12)
        caixa, l = _secao("Colaboradores com termo (no período)")
        cols = p["colaboradores"][:15]
        maior = max((_f(c["valor"]) for c in cols), default=0) or 1.0
        l.addWidget(_tabela(["Colaborador", "Loja", "", "Termos", "Valor"],
                            [[c["nome"], c["loja"], "", c["termos"], fw.brl(c["valor"])] for c in cols],
                            barras={2: [([(_f(c["valor"]) / maior, SERIE_2)], fw.brl(c["valor"])) for c in cols]}))
        linha.addWidget(caixa, 1)
        caixa, l = _secao("Reincidência (6 meses) e forma de pagamento")
        l.addWidget(_tabela(["Colaborador", "Loja", "Caixas", "Meses", "Valor"],
                            [[c["nome"], c["loja"], c["dias"], c["meses"], fw.brl(c["valor"])]
                             for c in p["reincidentes"][:15]], esticar=0))
        if p["por_forma"]:
            l.addWidget(_tabela(["Forma", "Cobrado", "Assinado", "Termos"],
                                [[x["nome"], fw.brl(x["cobrado"]), fw.brl(x["assinado"]), x["termos"]] for x in p["por_forma"]],
                                esticar=0))
        linha.addWidget(caixa, 1)
        root.addLayout(linha)
        root.addStretch()
        self._scroll.setWidget(w)
