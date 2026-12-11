"""
ui/indicadores_prazo.py — menu "Indicadores de Prazo": onde o dia de caixa atrasa e com quem.

Mesmas visões da aba "Indicadores de prazo" da Plataforma Web (o cálculo é da web, app/indicadores.py):
cartões, atrasadas agora, com quem fica o atraso (loja / coordenador / auditor), por etapa, por loja,
por auditor, por coordenador e evolução. Clique duas vezes numa atrasada com memorando → abre o dia
no Controle de Lojas (mesmo caminho das novidades).
Meses e lojas: iguais ao Controle de Termos (seletor de meses; lojas dos perfis do usuário).
"""
from __future__ import annotations

from PyQt6.QtCore import pyqtSignal
from PyQt6.QtWidgets import QComboBox, QGridLayout, QHBoxLayout, QLabel, QScrollArea, QVBoxLayout, QWidget

from config import MESES_PTBR
from core import fechamento_web as fw
from theme import COLORS
from ui.controle_termos import _tabela, _tile
from ui.fechamento_web import _ComTarefas, _botao, _rotulo, _secao
from ui.seletor_meses import SeletorMeses

C = COLORS
NO_PRAZO = "#0ca30c"


def pct(v) -> str:
    return "—" if v is None else f"{v:.0f}%"


def dias(v) -> str:
    return "—" if v is None else f"{v:.1f} d"


def _barras(valores: list) -> list:
    return [([((v or 0) / 100, NO_PRAZO)], f"{pct(v)} no prazo") for v in valores]


class IndicadoresPrazoWidget(QWidget, _ComTarefas):
    voltar = pyqtSignal()

    def __init__(self, usuario: dict, parent=None):
        super().__init__(parent)
        self._usuario = usuario
        self._perfis: list[dict] | None = None

        root = QVBoxLayout(self)
        root.setContentsMargins(24, 18, 24, 12)
        root.setSpacing(8)
        topo = QHBoxLayout()
        titulo = QLabel("Indicadores de Prazo (TESTE)")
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
        nomes = [f"{MESES_PTBR[int(m[5:7]) - 1]}/{m[:4]}" for m in meses]
        regional, auditor = self._cb_regional.currentData() or "", self._cb_auditor.currentData() or ""

        def buscar():
            if self._perfis is None:
                from core.controle_logic import carregar_perfis
                self._perfis = carregar_perfis(self._usuario)
            lojas = fw.lojas_dos_perfis(self._perfis, nomes) or fw.lojas_dos_perfis(self._perfis)
            if not lojas:
                raise fw.ErroWeb("Nenhuma loja nos seus perfis do Controle de Lojas.")
            return fw.indicadores(lojas, meses, regional, auditor)

        self._rodar(buscar, ok=self._montar, falha=lambda m: self._status.setText(m))

    def _preencher_combo(self, cb: QComboBox, itens: list) -> None:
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

    def _abrir_dia(self, a: dict) -> None:
        janela = self.window()
        if a.get("fechamento_id") and hasattr(janela, "_abrir_dia_fechamento"):
            janela._abrir_dia_fechamento({"loja": a["loja"], "data": a["data"], "fechamento_id": a["fechamento_id"]})

    # ── tela ─────────────────────────────────────────────────────────────────
    def _montar(self, p: dict) -> None:
        from datetime import datetime
        self._status.setText(f"Atualizado às {datetime.now():%H:%M}")
        self._preencher_combo(self._cb_regional, p.get("regionais", []))
        self._preencher_combo(self._cb_auditor, p.get("auditores_opcoes", []))
        r = p["resumo"]
        w = QWidget()
        root = QVBoxLayout(w)
        root.setContentsMargins(0, 4, 8, 12)
        root.setSpacing(12)

        tiles = QGridLayout()
        tiles.setSpacing(10)
        media = (f"média de {r['atraso_medio']:.1f} dia(s) por etapa atrasada" if r.get("atraso_medio") is not None
                 else "nenhuma etapa atrasada")
        dados = [
            ("Etapas no prazo", pct(r["pct_no_prazo"]), f"{r['no_prazo']} de {r['etapas']} etapa(s) · {r['dias']} dia(s)", False),
            ("Atrasadas agora", str(r["atrasadas_agora"]), "etapas em andamento fora do prazo", bool(r["atrasadas_agora"])),
            ("Passaram ao coordenador", str(r["escaladas"]), f"{pct(r['pct_escaladas'])} das {r['etapas_da_loja']} etapa(s) da loja", False),
            ("Dias de atraso somados", str(r["dias_atraso"]), media, False),
        ]
        for i, d in enumerate(dados):
            tiles.addWidget(_tile(*d), 0, i)
        root.addLayout(tiles)

        # atrasadas agora
        caixa, l = _secao("Atrasadas agora")
        l.addWidget(_rotulo("O que está parado fora do prazo, da mais antiga para a mais nova. \"Com quem\" é quem precisa "
                            "agir. Clique duas vezes para abrir o dia.", 8.5, C["TEXTO_SEC"], quebra=True))
        ag = p["atrasadas_agora"]
        if ag:
            l.addWidget(_tabela(["Caixa", "Loja", "Etapa", "Com quem", "Dias de atraso"],
                                [[fw.data_br(a["data"]), f"{a['loja']} · {a['nome_loja']}", a["etapa"],
                                  a["com"] + (" (prazo da loja perdido)" if a["responsavel"] == "Coordenador" else ""),
                                  a["dias"]] for a in ag],
                                esticar=2, ao_clicar=self._abrir_dia, ids=ag))
        else:
            l.addWidget(_rotulo("Nada atrasado agora.", 9, C["TEXTO_SEC"]))
        root.addWidget(caixa)

        # com quem fica o atraso + por etapa
        linha = QHBoxLayout()
        linha.setSpacing(12)
        caixa, l = _secao("Com quem fica o atraso")
        l.addWidget(_rotulo("Loja: perdeu o prazo e a etapa passou ao coordenador. Coordenador: recebeu e também passou "
                            "do prazo. Auditor: análise ou reconferência fora do prazo.", 8.5, C["TEXTO_SEC"], quebra=True))
        q = p["quem"]
        l.addWidget(_tabela(["Quem", "No prazo", "%", "Etapas", "Atrasadas", "Dias", "Agora"],
                            [[x["quem"], "", pct(x["pct_no_prazo"]), x["etapas"], x["atrasadas"], x["dias_atraso"],
                              x["agora"] or "—"] for x in q],
                            barras={1: _barras([x["pct_no_prazo"] for x in q])}))
        linha.addWidget(caixa, 1)
        caixa, l = _secao("Por etapa")
        l.addWidget(_rotulo("Duração: dias (sem domingo) do início ao fim das etapas concluídas.", 8.5, C["TEXTO_SEC"]))
        e = p["por_etapa"]
        l.addWidget(_tabela(["Etapa", "No prazo", "%", "Etapas", "Ao coord.", "Duração"],
                            [[f"{x['nome']} · {x['responsavel'].lower()}", "", pct(x["pct_no_prazo"]), x["etapas"],
                              x["escaladas"] or "—", dias(x["duracao_media"])] for x in e],
                            barras={1: _barras([x["pct_no_prazo"] for x in e])}))
        linha.addWidget(caixa, 1)
        root.addLayout(linha)

        # por loja
        caixa, l = _secao("Por loja")
        l.addWidget(_rotulo("Lojas com mais prazos perdidos primeiro.", 8.5, C["TEXTO_SEC"]))
        lj = p["lojas"]
        l.addWidget(_tabela(["Loja", "Loja no prazo", "%", "Dias", "Prazos perdidos", "Atraso do coord.",
                             "Auditor atrasou", "Agora"],
                            [[f"{x['loja']} · {x['nome']} · {x['regional']}", "", pct(x["pct_loja_no_prazo"]), x["dias"],
                              x["perdeu_prazo"] or "—", f"{x['atraso_coordenador']} d" if x["atraso_coordenador"] else "—",
                              x["auditor_atrasadas"] or "—", x["atrasadas_agora"] or "—"] for x in lj],
                            barras={1: _barras([x["pct_loja_no_prazo"] for x in lj])}, max_altura=420))
        root.addWidget(caixa)

        # por auditor + por coordenador
        linha = QHBoxLayout()
        linha.setSpacing(12)
        caixa, l = _secao("Por auditor")
        a = p["auditores"]
        l.addWidget(_tabela(["Auditor", "No prazo", "%", "Etapas", "Atrasadas", "Duração", "Agora"],
                            [[x["nome"], "", pct(x["pct_no_prazo"]), x["etapas"], x["atrasadas"] or "—",
                              dias(x["duracao_media"]), x["agora"] or "—"] for x in a],
                            barras={1: _barras([x["pct_no_prazo"] for x in a])}))
        linha.addWidget(caixa, 1)
        caixa, l = _secao("Por coordenador")
        l.addWidget(_rotulo("Etapas que as lojas deixaram passar.", 8.5, C["TEXTO_SEC"]))
        c = p["coordenadores"]
        l.addWidget(_tabela(["Coordenador", "No prazo", "%", "Recebidas", "Atrasadas", "Em aberto"],
                            [[x.get("nome") or x["coordenador"], "", pct(x["pct_no_prazo"]), x["recebidas"], x["atrasadas"] or "—",
                              x["em_aberto"] or "—"] for x in c],
                            barras={1: _barras([x["pct_no_prazo"] for x in c])}))
        linha.addWidget(caixa, 1)
        root.addLayout(linha)

        # evolução
        caixa, l = _secao("Evolução — últimos 6 meses" if len(p.get("meses") or []) <= 1 else "Evolução — meses escolhidos")
        ev = p["evolucao"]
        l.addWidget(_tabela(["Mês", "Etapas no prazo", "%", "Etapas", "Passaram ao coordenador"],
                            [[f"{MESES_PTBR[int(m['mes'][5:7]) - 1]}/{m['mes'][:4]}", "", pct(m["pct_no_prazo"]),
                              m["etapas"] or "—", m["escaladas"] or "—"] for m in ev],
                            barras={1: _barras([m["pct_no_prazo"] for m in ev])}))
        root.addWidget(caixa)
        root.addStretch()
        self._scroll.setWidget(w)
