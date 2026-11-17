"""
ui/resumo_topo.py — resumo de desempenho do mês, fixo na faixa do cabeçalho do Caixa.

Mesmos números do antigo painel "Resumo do mês" do menu (core.analise_logic.resumo_painel sobre os
perfis do usuário), agora sempre à vista, em todas as guias:

    Nov/2026 │ Conclusão  Pontualidade  • Vencidas  No prazo  Com atraso
               21%        61%             13         8         161

- carrega em segundo plano ao abrir e de novo a cada 10 minutos (ou clicando no resumo);
- sem dados no mês (ou sem rede) mostra "—" em vez de sumir;
- as lojas que pedem atenção ficam na dica (passe o mouse);
- em janelas estreitas, os indicadores menos importantes se escondem.
"""
from __future__ import annotations

import logging
from datetime import date

from PyQt6.QtCore import Qt, QTimer
from PyQt6.QtWidgets import QFrame, QHBoxLayout, QLabel, QVBoxLayout, QWidget

from config import MESES_PTBR

log = logging.getLogger(__name__)

ATUALIZAR_MS = 10 * 60 * 1000

# (chave, rótulo, prioridade — maior some primeiro quando falta espaço)
INDICADORES = [
    ("conclusao", "Conclusão", 0),
    ("pontualidade", "Pontualidade", 2),
    ("vencidas", "Vencidas", 0),
    ("no_prazo", "No prazo", 3),
    ("atrasados", "Com atraso", 1),
]


class _Indicador(QWidget):
    def __init__(self, rotulo: str, parent=None):
        super().__init__(parent)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        topo = QHBoxLayout()
        topo.setSpacing(4)
        self.ponto = QLabel("•")
        self.ponto.setObjectName("topo_ponto")
        self.ponto.hide()
        topo.addWidget(self.ponto)
        r = QLabel(rotulo)
        r.setObjectName("topo_rotulo")
        topo.addWidget(r)
        topo.addStretch()
        lay.addLayout(topo)
        self.valor = QLabel("—")
        self.valor.setObjectName("topo_valor")
        lay.addWidget(self.valor)

    def definir(self, valor: str, alerta: bool = False) -> None:
        self.valor.setText(valor)
        self.valor.setProperty("alerta", "sim" if alerta else "nao")
        self.ponto.setVisible(alerta)
        for w in (self.valor, self.ponto):
            w.style().unpolish(w)
            w.style().polish(w)


class ResumoTopo(QFrame):
    """Faixa de indicadores do mês corrente, para o cabeçalho escuro."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("resumo_topo")
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self._usuario: dict | None = None
        self._worker = None
        self.dados: dict | None = None

        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(18)
        self._mes = _Indicador("Resumo")
        lay.addWidget(self._mes)
        div = QFrame()
        div.setObjectName("cab_div")
        lay.addWidget(div)
        self.indicadores: dict[str, _Indicador] = {}
        self._prioridade: dict[str, int] = {}
        for chave, rotulo, prio in INDICADORES:
            ind = _Indicador(rotulo)
            self.indicadores[chave] = ind
            self._prioridade[chave] = prio
            lay.addWidget(ind)

        self._timer = QTimer(self)
        self._timer.setInterval(ATUALIZAR_MS)
        self._timer.timeout.connect(self.atualizar)
        self._marcar_mes()
        self.setToolTip("Resumo do mês das suas lojas. Clique para atualizar.")

    # ── dados ───────────────────────────────────────────────────────────────
    def iniciar(self, usuario: dict | None) -> None:
        self._usuario = usuario
        self.atualizar()
        self._timer.start()

    def _marcar_mes(self) -> None:
        hoje = date.today()
        self._mes.definir(f"{MESES_PTBR[hoje.month - 1][:3]}/{hoje.year}")

    def atualizar(self) -> None:
        if not self._usuario or (self._worker is not None and self._worker.isRunning()):
            return
        from ui.menu import _PainelWorker
        hoje = date.today()
        self._marcar_mes()
        self._worker = _PainelWorker(self._usuario, MESES_PTBR[hoje.month - 1], hoje.year)
        self._worker.concluido.connect(self._preencher)
        self._worker.erro.connect(lambda m: log.warning("Resumo do mês indisponível: %s", m))
        self._worker.start()

    def _preencher(self, r: dict) -> None:
        self.dados = r
        if not r.get("tem_dados"):
            for ind in self.indicadores.values():
                ind.definir("—")
            self.setToolTip(f"Sem perfis em {r.get('mes', '')}/{r.get('ano', '')}. Clique para atualizar.")
            return
        m = r["metricas"]
        pont = m["pontualidade"]
        self.indicadores["conclusao"].definir(f"{m['pct_conclusao']:.0f}%")
        self.indicadores["pontualidade"].definir("—" if pont is None else f"{pont:.0f}%")
        self.indicadores["vencidas"].definir(str(m["pend_vencidas"]), alerta=bool(m["pend_vencidas"]))
        self.indicadores["no_prazo"].definir(str(m["pend_no_prazo"]))
        self.indicadores["atrasados"].definir(str(m["atrasados"]))

        dica = [f"Resumo de {r['mes']}/{r['ano']} (suas lojas)",
                "Vencidas = pendências fora do prazo · Com atraso = finalizadas depois do prazo"]
        if r.get("lojas_atencao"):
            dica.append("")
            dica.append("Atenção:")
            for x in r["lojas_atencao"]:
                dica.append(f"  Loja {x['loja']} ({x['regional']}): {x['pend_vencidas']} vencida(s)"
                            if x["pend_vencidas"] else
                            f"  Loja {x['loja']} ({x['regional']}): {x['atrasados']} com atraso")
        dica.append("")
        dica.append("Clique para atualizar.")
        self.setToolTip("\n".join(dica))

    def mousePressEvent(self, e) -> None:
        if e.button() == Qt.MouseButton.LeftButton:
            self.atualizar()
        super().mousePressEvent(e)

    # ── espaço ──────────────────────────────────────────────────────────────
    def ajustar_largura(self, disponivel: int) -> None:
        """Esconde os indicadores de maior prioridade até caber em `disponivel` px."""
        for ind in self.indicadores.values():
            ind.show()
        ordem = sorted(self._prioridade, key=lambda k: -self._prioridade[k])
        for chave in ordem:
            self.layout().activate()
            if self.sizeHint().width() <= disponivel or self._prioridade[chave] == 0:
                break
            self.indicadores[chave].hide()
