"""
ui/analise_gestao.py — aba Gestão (gestor/admin) e mapa de lojas
"""
from __future__ import annotations
import calendar

import pandas as pd
from PyQt6.QtCore import Qt, pyqtSignal
from PyQt6.QtGui import QBrush, QColor
from PyQt6.QtWidgets import (
    QCheckBox, QComboBox, QFileDialog, QFrame, QHBoxLayout,
    QHeaderView, QLabel, QMessageBox, QScrollArea, QStyledItemDelegate,
    QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget,
)

from config import STATUS_OPCOES as STATUS_PLANILHA
from config import CORES_STATUS as CORES_STATUS_PLANILHA
from theme import COLORS

C = COLORS

# matplotlib embedado
import matplotlib
matplotlib.use("QtAgg")
import matplotlib.pyplot as plt

import logging
log = logging.getLogger(__name__)
from core.auth import get_current_user
from core.exportacao import exportar_excel
from ui.analise_comum import BG, FG, GRID, _btn, _canvas, _label_sec, _TabelaEncadeada


# ─────────────────────────────────────────────────────────────────────────────
# ABA GESTÃO (gestor / admin)
# ─────────────────────────────────────────────────────────────────────────────

class _NumItem(QTableWidgetItem):
    """Célula que ordena pelo valor numérico (UserRole), não pelo texto."""
    def __lt__(self, other):
        a, b = self.data(Qt.ItemDataRole.UserRole), other.data(Qt.ItemDataRole.UserRole)
        return (-1e18 if a is None else a) < (-1e18 if b is None else b)


def _cor_pont(v):
    if v is None: return C["TEXTO_SEC"]
    return C["POSITIVO"] if v >= 90 else C["ALERTA"] if v >= 70 else C["NEGATIVO"]


def _txt_delta(v, sufixo=" pp"):
    if v is None: return "", C["TEXTO_SEC"]
    if abs(v) < 0.05: return f"= 0{sufixo}", C["TEXTO_SEC"]
    return (f"▲ +{v:.1f}{sufixo}", C["POSITIVO"]) if v > 0 else (f"▼ {v:.1f}{sufixo}", C["NEGATIVO"])


def _card_gestao(titulo, valor, sub="", cor=None, cor_sub=None) -> QFrame:
    f = QFrame()
    f.setStyleSheet(f"QFrame{{background:{C['SURFACE']};border:1px solid {C['BORDA']};border-radius:8px;}}")
    lay = QVBoxLayout(f); lay.setContentsMargins(14,10,14,10); lay.setSpacing(2)
    lt = QLabel(titulo); lt.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:8pt;background:transparent;border:none;")
    lv = QLabel(str(valor))
    lv.setStyleSheet(f"color:{cor or C['TEXTO']};font-size:17pt;font-weight:700;font-family:Consolas,monospace;background:transparent;border:none;")
    ls = QLabel(sub or " ")
    ls.setStyleSheet(f"color:{cor_sub or C['TEXTO_SEC']};font-size:8pt;background:transparent;border:none;")
    for lb in (lt, ls): lb.setWordWrap(True)
    lay.addWidget(lt); lay.addWidget(lv); lay.addWidget(ls)
    return f


_COR_ROLE = Qt.ItemDataRole.UserRole + 7


class _CelulaCorDelegate(QStyledItemDelegate):
    """Pinta a cor guardada em _COR_ROLE direto no retângulo da célula.
    O QSS do tema (QTableWidget::item) sobrepõe setBackground(), por isso não dá para usá-lo."""
    def paint(self, painter, option, index):
        cor = index.data(_COR_ROLE)
        if cor:
            painter.fillRect(option.rect, QColor(cor))
            return
        super().paint(painter, option, index)


class MapaLojas(QWidget):
    """Planilha de status consolidada (lojas × dias) de todos os auditores — somente leitura."""

    PENDENCIAS = ("Atenção", "Falta no caixa", "Sem documentação", "Comprovante GoodCard")
    CORES_PRAZO = {
        "sem_pend_dentro": ("#00c97a", "Finalizado no prazo"),
        "sem_pend_fora":   ("#ffb830", "Finalizado com atraso"),
        "com_pend_dentro": ("#4f7cff", "Pendência no prazo"),
        "com_pend_fora":   ("#ff4d6a", "Pendência vencida"),
    }

    def __init__(self, parent=None):
        super().__init__(parent)
        self._mapa = {}
        lay = QVBoxLayout(self); lay.setContentsMargins(0,0,0,0); lay.setSpacing(6)

        topo = QHBoxLayout(); topo.setSpacing(8)               # linha 1: título + "só com pendência"
        topo.addWidget(_label_sec("Mapa de lojas")); topo.addStretch()
        self._chk_pend = QCheckBox("Só lojas com pendência"); self._chk_pend.toggled.connect(self._render)
        topo.addWidget(self._chk_pend)
        lay.addLayout(topo)

        ctrl = QHBoxLayout(); ctrl.setSpacing(8)               # linha 2: filtros (cabe em janelas estreitas)
        self._cb_aud = QComboBox(); self._cb_reg = QComboBox(); self._cb_modo = QComboBox()
        self._cb_modo.addItems(["Status", "Prazo"])
        for rot, cb, larg in (("Auditor", self._cb_aud, 120), ("Regional", self._cb_reg, 90), ("Colorir por", self._cb_modo, 90)):
            l = QLabel(rot); l.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:8pt;background:transparent;border:none;")
            cb.setFixedWidth(larg); cb.currentIndexChanged.connect(self._render)
            ctrl.addWidget(l); ctrl.addWidget(cb)
        ctrl.addStretch()
        lay.addLayout(ctrl)

        self._lbl_leg = QLabel(""); self._lbl_leg.setTextFormat(Qt.TextFormat.RichText)
        self._lbl_leg.setStyleSheet("background:transparent;border:none;font-size:8pt;")
        self._lbl_leg.setWordWrap(True)
        lay.addWidget(self._lbl_leg)

        self._tbl = _TabelaEncadeada(0, 0)
        self._tbl.verticalHeader().setVisible(False)
        self._tbl.verticalHeader().setDefaultSectionSize(22)
        self._tbl.setVerticalScrollMode(QTableWidget.ScrollMode.ScrollPerPixel)
        self._tbl.setHorizontalScrollMode(QTableWidget.ScrollMode.ScrollPerPixel)
        self._tbl.setMinimumWidth(0)
        self._tbl.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self._tbl.setSelectionMode(QTableWidget.SelectionMode.NoSelection)
        self._tbl.setShowGrid(True)
        self._tbl.setFixedHeight(420)
        self._tbl.setItemDelegate(_CelulaCorDelegate(self._tbl))
        # grade densa (27 px por dia): o espaçamento padrão do tema (10 px no cabeçalho, 8 px nas células)
        # não deixava caber "10".."31", "Reg."/"Pend." nem os números de Fin./Pend.
        self._tbl.setStyleSheet("QHeaderView::section{padding:6px 1px;} QTableWidget::item{padding:0px 4px;}")
        self._tbl.horizontalHeader().setDefaultAlignment(Qt.AlignmentFlag.AlignCenter)
        self._tbl.horizontalHeader().setMinimumSectionSize(20)
        lay.addWidget(self._tbl)
        self._lbl_rodape = QLabel("")
        self._lbl_rodape.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:8pt;background:transparent;border:none;")
        self._lbl_rodape.setWordWrap(True)
        lay.addWidget(self._lbl_rodape)

    def atualizar(self, mapa: dict):
        self._mapa = mapa or {}
        linhas = self._mapa.get("linhas") or []
        auds = sorted({a for r in linhas for a in r["auditores"]})
        regs = sorted({r["regional"] for r in linhas})
        for cb, itens in ((self._cb_aud, ["Todos"] + auds), (self._cb_reg, ["Todas"] + regs)):
            cb.blockSignals(True); cb.clear(); cb.addItems(itens); cb.blockSignals(False)
        self._render()

    def _legenda(self, modo):
        if modo == "Prazo":
            itens = [(c, t) for c, t in self.CORES_PRAZO.values()] + [("#000000", "Domingo")]
        else:
            itens = [(CORES_STATUS_PLANILHA.get(s, "#7f8c8d"), s) for s in STATUS_PLANILHA]
        return "  ".join(f'<span style="background:{c};color:#fff;padding:1px 6px;">&nbsp;{t}&nbsp;</span>' for c, t in itens)

    def _render(self):
        modo = self._cb_modo.currentText() or "Status"
        self._lbl_leg.setText(self._legenda(modo))
        n = self._mapa.get("n_dias", 31)
        linhas = self._mapa.get("linhas") or []
        aud, reg = self._cb_aud.currentText(), self._cb_reg.currentText()
        sel = []
        for r in linhas:
            if aud not in ("", "Todos") and aud not in r["auditores"]: continue
            if reg not in ("", "Todas") and r["regional"] != reg: continue
            if self._chk_pend.isChecked() and not any(v["status"] in self.PENDENCIAS for v in r["dias"].values()): continue
            sel.append(r)

        cab = ["Loja", "Reg.", "Auditor"] + [str(d) for d in range(1, n + 1)] + ["Fin.", "Pend."]
        self._tbl.clear(); self._tbl.setColumnCount(len(cab)); self._tbl.setRowCount(len(sel))
        self._tbl.setHorizontalHeaderLabels(cab)
        h = self._tbl.horizontalHeader()
        h.setSectionResizeMode(QHeaderView.ResizeMode.Fixed)
        fm = self._tbl.fontMetrics()
        larg_aud = max([fm.horizontalAdvance("Auditor")] + [fm.horizontalAdvance(" → ".join(r["auditores"])) for r in sel])
        for c, larg in [(0, 48), (1, 46), (2, min(max(larg_aud + 16, 110), 260))]: self._tbl.setColumnWidth(c, larg)
        for d in range(n):
            self._tbl.setColumnWidth(3 + d, 28)
            wd = calendar.weekday(self._mapa.get("ano", 2026), self._mapa.get("mes_num", 1), d + 1)
            if wd == 6:
                it = self._tbl.horizontalHeaderItem(3 + d)
                if it: it.setForeground(QBrush(QColor(C["TEXTO_DES"])))
        self._tbl.setColumnWidth(3 + n, 46); self._tbl.setColumnWidth(4 + n, 50)

        for i, r in enumerate(sel):
            txts = [r["loja"], r["regional"], " → ".join(r["auditores"])]
            for c, t in enumerate(txts):
                it = QTableWidgetItem(t); it.setForeground(QBrush(QColor(C["TEXTO"])))
                if c < 2:
                    it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                if c == 2:
                    it.setToolTip(t)
                if c == 0:
                    f = it.font(); f.setBold(True); it.setFont(f)
                self._tbl.setItem(i, c, it)
            fin = pend = 0
            for d in range(1, n + 1):
                cel = r["dias"].get(d)
                it = QTableWidgetItem("")
                if cel:
                    st = cel["status"]
                    fin  += st == "Finalizado"; pend += st in self.PENDENCIAS
                    if modo == "Prazo":
                        cor = "#000000" if st == "Domingo" else (self.CORES_PRAZO.get(cel["cat"], (None,))[0] or C["SURFACE2"])
                    else:
                        cor = CORES_STATUS_PLANILHA.get(st, C["SURFACE2"])
                    it.setData(_COR_ROLE, cor)
                    it.setToolTip(f"Loja {r['loja']} — dia {d}\nStatus: {st}\nAuditor: {cel['auditor']}"
                                  + (f"\nPrazo: {self.CORES_PRAZO[cel['cat']][1]}" if cel["cat"] in self.CORES_PRAZO else ""))
                self._tbl.setItem(i, 2 + d, it)
            for c, v, cor in ((3 + n, fin, C["POSITIVO"]), (4 + n, pend, C["NEGATIVO"] if pend else C["TEXTO_SEC"])):
                it = QTableWidgetItem(str(v)); it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                it.setForeground(QBrush(QColor(cor))); self._tbl.setItem(i, c, it)
        from PyQt6.QtGui import QGuiApplication
        tela = QGuiApplication.primaryScreen().availableGeometry().height() if QGuiApplication.primaryScreen() else 900
        conteudo = 30 + 22 * max(len(sel), 1) + 4
        self._tbl.setFixedHeight(max(150, min(conteudo, int(tela * 0.6))))
        self._lbl_rodape.setText(f"{len(sel)} de {len(linhas)} lojas" + ("  ·  passe o mouse numa célula para ver o detalhe" if sel else ""))


class AbaGestao(QWidget):
    auditor_selecionado = pyqtSignal(str)

    COLS = ["Auditor", "Lojas", "Dias válidos", "% Conclusão", "Δ concl.", "Pontualidade", "Δ pont.",
            "Atraso médio (d)", "Pend. abertas", "Pend. vencidas", "Idade pend. (d)", "Sem lanç. vencido"]

    def __init__(self, parent=None):
        super().__init__(parent)
        self._gestao = {}
        outer = QVBoxLayout(self); outer.setContentsMargins(0,0,0,0)
        scroll = QScrollArea(); scroll.setWidgetResizable(True); scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.verticalScrollBar().setSingleStep(40)
        outer.addWidget(scroll)
        conteudo = QWidget(); scroll.setWidget(conteudo)
        lay = QVBoxLayout(conteudo); lay.setContentsMargins(10,10,10,10); lay.setSpacing(10)

        self._lbl_titulo = _label_sec("Visão gerencial")
        lay.addWidget(self._lbl_titulo)
        self._kpis = QHBoxLayout(); self._kpis.setSpacing(10)
        lay.addLayout(self._kpis)
        dica = QLabel(
            "Pontualidade = dias finalizados dentro do prazo ÷ (finalizados + pendências já vencidas + dias sem lançamento "
            "com prazo vencido). Dia em branco ou \"Não iniciada\" depois do prazo conta como atraso. "
            "Pendência ainda no prazo não entra: ainda não tem veredito. Prazo: 2 dias úteis (sábado só conta até 25/12/2026). "
            "Variações (Δ) são em pontos percentuais contra o mês anterior.")
        dica.setWordWrap(True)
        dica.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:8pt;background:transparent;border:none;")
        lay.addWidget(dica)

        topo = QHBoxLayout()
        topo.addWidget(_label_sec("Placar dos auditores")); topo.addStretch()
        self._lbl_ajuda = QLabel("duplo clique em um auditor abre a análise individual")
        self._lbl_ajuda.setWordWrap(True)
        self._lbl_ajuda.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:8pt;background:transparent;border:none;")
        topo.addWidget(self._lbl_ajuda)
        btn = _btn("📊 Exportar XLSX", cor=C["POSITIVO"]); btn.clicked.connect(self._exportar)
        topo.addWidget(btn)
        lay.addLayout(topo)

        self._tbl = _TabelaEncadeada(0, len(self.COLS))
        self._tbl.setHorizontalHeaderLabels(self.COLS)
        self._tbl.verticalHeader().setVisible(False)
        self._tbl.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self._tbl.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self._tbl.setAlternatingRowColors(True)
        self._tbl.setSortingEnabled(True)
        self._tbl.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self._tbl.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self._tbl.setMinimumHeight(190)
        self._tbl.cellDoubleClicked.connect(self._duplo_clique)
        lay.addWidget(self._tbl)

        graf = QHBoxLayout(); graf.setSpacing(10)
        self._g_rank = QWidget(); self._g_rank.setLayout(QVBoxLayout()); self._g_rank.setMinimumHeight(320)
        self._g_comp = QWidget(); self._g_comp.setLayout(QVBoxLayout()); self._g_comp.setMinimumHeight(320)
        for w in (self._g_rank, self._g_comp):
            w.layout().setContentsMargins(0,0,0,0); graf.addWidget(w, 1)
        lay.addLayout(graf)

        lay.addWidget(_label_sec("Lojas que exigem atenção"))
        self._tbl_at = _TabelaEncadeada(0, 7)
        self._tbl_at.setHorizontalHeaderLabels(["Loja", "Regional", "Auditor", "Pend. vencidas", "Sem lanç. vencido",
                                                "Finalizadas c/ atraso", "Pontualidade"])
        self._tbl_at.verticalHeader().setVisible(False)
        self._tbl_at.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self._tbl_at.setAlternatingRowColors(True)
        self._tbl_at.setSortingEnabled(True)
        self._tbl_at.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self._tbl_at.setMinimumHeight(260)
        lay.addWidget(self._tbl_at)
        self._lbl_mais = QLabel("")
        self._lbl_mais.setWordWrap(True)
        self._lbl_mais.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:8pt;background:transparent;border:none;")
        lay.addWidget(self._lbl_mais)

        self._mapa = MapaLojas()
        lay.addSpacing(8)
        lay.addWidget(self._mapa)

    # ── helpers ──────────────────────────────────────────────────────────────
    @staticmethod
    def _limpar(lay):
        while lay.count():
            it = lay.takeAt(0)
            if it.widget(): it.widget().deleteLater()

    @staticmethod
    def _celula(texto, valor=None, cor=None, negrito=False, dir=True):
        it = _NumItem(texto)
        it.setData(Qt.ItemDataRole.UserRole, valor if valor is not None else (texto if not dir else None))
        it.setTextAlignment((Qt.AlignmentFlag.AlignRight if dir else Qt.AlignmentFlag.AlignLeft) | Qt.AlignmentFlag.AlignVCenter)
        if cor: it.setForeground(QColor(cor))
        if negrito:
            f = it.font(); f.setBold(True); it.setFont(f)
        return it

    def _duplo_clique(self, linha, _col):
        it = self._tbl.item(linha, 0)
        if it: self.auditor_selecionado.emit(it.text())

    # ── atualização ──────────────────────────────────────────────────────────
    def atualizar(self, gestao: dict, mes_full: str = ""):
        self._gestao = gestao or {}
        aud = self._gestao.get("auditores") or []
        self._lbl_titulo.setText(f"VISÃO GERENCIAL — {mes_full.upper()}" if mes_full else "VISÃO GERENCIAL")

        self._limpar(self._kpis)
        for w in (self._g_rank, self._g_comp): self._limpar(w.layout())
        self._tbl.setSortingEnabled(False); self._tbl.setRowCount(0)
        self._tbl_at.setSortingEnabled(False); self._tbl_at.setRowCount(0)
        self._lbl_mais.setText("")
        self._mapa.atualizar(self._gestao.get("mapa"))
        if not aud:
            vazio = QLabel("Sem dados no mês selecionado.")
            vazio.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
            self._kpis.addWidget(vazio)
            return

        g, ant = self._gestao["geral"], self._gestao.get("geral_ant")
        d_conc = (g["pct_conclusao"] - ant["pct_conclusao"]) if ant else None
        d_pont = (g["pontualidade"] - ant["pontualidade"]) if (ant and g["pontualidade"] is not None and ant["pontualidade"] is not None) else None
        t_c, c_c = _txt_delta(d_conc); t_p, c_p = _txt_delta(d_pont)
        pont = g["pontualidade"]
        cards = [
            _card_gestao("Auditores no mês", len(aud), f"{sum(a['lojas'] for a in aud)} lojas atendidas"),
            _card_gestao("Dias válidos", f"{g['dias_validos']:,}".replace(",", "."), f"{g['concluidos']:,} concluídos".replace(",", ".")),
            _card_gestao("% Conclusão", f"{g['pct_conclusao']:.1f}%", t_c, C["CIANO"], c_c),
            _card_gestao("Pontualidade", "—" if pont is None else f"{pont:.1f}%", t_p, _cor_pont(pont), c_p),
            _card_gestao("Pendências vencidas", g["pend_vencidas"],
                         f"idade média {g['idade_pend']:.1f} dias" if g["pend_vencidas"] else "nenhuma",
                         C["NEGATIVO"] if g["pend_vencidas"] else C["POSITIVO"]),
            _card_gestao("Atraso médio", f"{g['atraso_medio']:.1f} d", f"{g['atrasados']:,} finalizados fora do prazo".replace(",", "."), C["ALERTA"]),
        ]
        for c in cards: self._kpis.addWidget(c, 1)

        # placar
        for a in sorted(aud, key=lambda r: (r["pontualidade"] is None, r["pontualidade"] if r["pontualidade"] is not None else 0)):
            r = self._tbl.rowCount(); self._tbl.insertRow(r)
            tdc, cdc = _txt_delta(a["delta_concl"]); tdp, cdp = _txt_delta(a["delta_pont"])
            pt = a["pontualidade"]
            vals = [
                self._celula(a["auditor"], a["auditor"].lower(), negrito=True, dir=False),
                self._celula(str(a["lojas"]), a["lojas"]),
                self._celula(str(a["dias_validos"]), a["dias_validos"]),
                self._celula(f"{a['pct_conclusao']:.1f}%", a["pct_conclusao"], _cor_pont(a["pct_conclusao"])),
                self._celula(tdc or "—", a["delta_concl"], cdc),
                self._celula("—" if pt is None else f"{pt:.1f}%", pt, _cor_pont(pt), negrito=True),
                self._celula(tdp or "—", a["delta_pont"], cdp),
                self._celula(f"{a['atraso_medio']:.1f}", a["atraso_medio"], C["ALERTA"] if a["atraso_medio"] >= 3 else None),
                self._celula(str(a["pend_abertas"]), a["pend_abertas"], C["ALERTA"] if a["pend_abertas"] else None),
                self._celula(str(a["pend_vencidas"]), a["pend_vencidas"], C["NEGATIVO"] if a["pend_vencidas"] else None, negrito=bool(a["pend_vencidas"])),
                self._celula(f"{a['idade_pend']:.1f}" if a["pend_vencidas"] else "—", a["idade_pend"] if a["pend_vencidas"] else 0,
                             C["NEGATIVO"] if a["idade_pend"] >= 15 else None),
                self._celula(str(a["sem_lancamento"]), a["sem_lancamento"], C["NEGATIVO"] if a["sem_lancamento"] else None,
                             negrito=bool(a["sem_lancamento"])),
            ]
            for c, it in enumerate(vals): self._tbl.setItem(r, c, it)
        self._tbl.setSortingEnabled(True)
        self._tbl.sortItems(5, Qt.SortOrder.AscendingOrder)          # piores (menor pontualidade) no topo
        self._tbl.setFixedHeight(min(60 + 32 * len(aud), 420))

        self._graficos(aud)

        # lojas que exigem atenção
        at = self._gestao.get("atencao") or []
        for x in at[:15]:
            r = self._tbl_at.rowCount(); self._tbl_at.insertRow(r)
            pt = x["pontualidade"]
            for c, it in enumerate([
                self._celula(str(x["loja"]), None, dir=False, negrito=True),
                self._celula(x["regional"], None, dir=False),
                self._celula(x["auditor"], None, dir=False),
                self._celula(str(x["pend_vencidas"]), x["pend_vencidas"], C["NEGATIVO"] if x["pend_vencidas"] else None),
                self._celula(str(x.get("sem_lancamento", 0)), x.get("sem_lancamento", 0),
                             C["NEGATIVO"] if x.get("sem_lancamento") else None),
                self._celula(str(x["atrasados"]), x["atrasados"], C["ALERTA"] if x["atrasados"] else None),
                self._celula("—" if pt is None else f"{pt:.1f}%", pt, _cor_pont(pt)),
            ]): self._tbl_at.setItem(r, c, it)
        self._tbl_at.setSortingEnabled(True)
        self._tbl_at.sortItems(3, Qt.SortOrder.DescendingOrder)      # mais pendências vencidas primeiro
        self._tbl_at.setFixedHeight(min(60 + 30 * min(len(at), 15), 520))
        if len(at) > 15:
            self._lbl_mais.setText(f"Mostrando as 15 de {len(at)} lojas com atraso, pendência vencida ou dia sem lançamento — a lista completa vai no Excel.")

    def _graficos(self, aud):
        com_pont = [a for a in aud if a["pontualidade"] is not None]
        if com_pont:
            ordem = sorted(com_pont, key=lambda a: a["pontualidade"], reverse=True)   # melhor no topo
            nomes = [a["auditor"] for a in ordem][::-1]
            vals  = [a["pontualidade"] for a in ordem][::-1]
            fig, ax = plt.subplots(figsize=(5.4, max(3.2, len(nomes) * 0.55 + 1.2)))
            barras = ax.barh(nomes, vals, color=[_cor_pont(v) for v in vals], edgecolor=GRID, height=0.62)
            ax.set_xlim(0, 112); ax.axvline(90, color=GRID, linewidth=1, linestyle="--")
            ax.set_title("Pontualidade por auditor (%)"); ax.grid(False)
            ax.grid(True, axis="x", color=GRID, alpha=0.5, linewidth=0.6)
            for b, v in zip(barras, vals):
                ax.text(v + 1, b.get_y() + b.get_height() / 2, f"{v:.1f}%", va="center", fontsize=9, color=FG)
            self._g_rank.layout().addWidget(_canvas(fig))

        ordem = sorted(aud, key=lambda a: a["dias_validos"])
        nomes = [a["auditor"] for a in ordem]
        series = [("no_prazo", "Finalizados no prazo", "#00c97a"), ("atrasados", "Finalizados c/ atraso", "#ffb830"),
                  ("pend_no_prazo", "Pendência no prazo", "#4f7cff"), ("pend_vencidas", "Pendência vencida", "#ff4d6a"),
                  ("sem_lancamento", "Sem lançamento vencido", "#ff9ecf")]
        fig2, ax2 = plt.subplots(figsize=(5.4, max(3.2, len(nomes) * 0.55 + 1.2)))
        esq = [0] * len(nomes)
        for chave, rot, cor in series:
            v = [a[chave] for a in ordem]
            ax2.barh(nomes, v, left=esq, color=cor, edgecolor=GRID, height=0.62, label=rot)
            esq = [e + x for e, x in zip(esq, v)]
        ax2.set_title("Composição dos dias com prazo"); ax2.grid(False)
        ax2.grid(True, axis="x", color=GRID, alpha=0.5, linewidth=0.6)
        ax2.legend(loc="lower right", fontsize=7, facecolor=BG, edgecolor=GRID, labelcolor=FG, framealpha=1.0)
        self._g_comp.layout().addWidget(_canvas(fig2))

    # ── exportação ───────────────────────────────────────────────────────────
    def _exportar(self):
        aud = self._gestao.get("auditores") or []
        if not aud:
            QMessageBox.information(self, "Exportar", "Sem dados para exportar."); return
        path, _ = QFileDialog.getSaveFileName(self, "Exportar XLSX", "analise_gestao.xlsx", "Excel (*.xlsx)")
        if not path: return
        try:
            df_a = pd.DataFrame([{
                "Auditor": a["auditor"], "Lojas": a["lojas"], "Dias válidos": a["dias_validos"],
                "Concluídos": a["concluidos"], "% Conclusão": round(a["pct_conclusao"], 1),
                "Δ conclusão (pp)": None if a["delta_concl"] is None else round(a["delta_concl"], 1),
                "Finalizados no prazo": a["no_prazo"], "Finalizados c/ atraso": a["atrasados"],
                "Pontualidade (%)": None if a["pontualidade"] is None else round(a["pontualidade"], 1),
                "Δ pontualidade (pp)": None if a["delta_pont"] is None else round(a["delta_pont"], 1),
                "Atraso médio (dias)": round(a["atraso_medio"], 1), "Pend. no prazo": a["pend_no_prazo"],
                "Pend. vencidas": a["pend_vencidas"], "Idade pend. vencidas (dias)": round(a["idade_pend"], 1),
                "Sem lançamento vencido": a["sem_lancamento"],
            } for a in aud])
            df_l = pd.DataFrame([{
                "Loja": x["loja"], "Regional": x["regional"], "Auditor": x["auditor"],
                "Pend. vencidas": x["pend_vencidas"], "Sem lançamento vencido": x.get("sem_lancamento", 0),
                "Finalizadas c/ atraso": x["atrasados"],
                "Pontualidade (%)": None if x["pontualidade"] is None else round(x["pontualidade"], 1),
            } for x in (self._gestao.get("atencao") or [])])
            abas = {"Auditores": df_a, "Lojas com atenção": df_l}
            mp = self._gestao.get("mapa") or {}
            if mp.get("linhas"):
                abas["Mapa de lojas"] = pd.DataFrame([{
                    "Loja": r["loja"], "Regional": r["regional"], "Auditor(es)": " → ".join(r["auditores"]),
                    **{str(d): (r["dias"].get(d) or {}).get("status", "") for d in range(1, mp["n_dias"] + 1)},
                } for r in mp["linhas"]])
            u = get_current_user() or {}
            exportar_excel(path, abas, titulo="Análise mensal — Gestão",
                           usuario=u.get("nome") or u.get("username"))
            QMessageBox.information(self, "Sucesso", f"Exportado:\n{path}")
        except Exception as e:
            log.exception("Erro em %s", __name__)
            QMessageBox.critical(self, "Erro", str(e))
