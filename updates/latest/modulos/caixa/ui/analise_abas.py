"""
ui/analise_abas.py — abas Geral, Regionais e Lojas
"""
from __future__ import annotations
from collections import Counter

import pandas as pd
from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import (
    QCheckBox, QComboBox, QFileDialog, QFrame, QHBoxLayout, QHeaderView,
    QLabel, QMessageBox, QScrollArea, QTableWidget,
    QTableWidgetItem, QVBoxLayout, QWidget,
)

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
from ui.analise_comum import (
    BG, CARDS_PRAZO, CORES_NIVEL_PEND, CORES_STACKED, FG, GRID, _btn, _canvas, _kpi_card, _label_sec,
    _TabelaEncadeada,
)
from core.analise_logic import _nivel_pendencia, _norm_txt


# ─────────────────────────────────────────────────────────────────────────────
# ABA GERAL
# ─────────────────────────────────────────────────────────────────────────────

class AbaGeral(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self._individual = {}
        # Conteúdo rolável: com cards e gráficos, a aba passa da altura da tela
        outer = QVBoxLayout(self); outer.setContentsMargins(0,0,0,0)
        scroll = QScrollArea(); scroll.setWidgetResizable(True); scroll.setFrameShape(QFrame.Shape.NoFrame)
        outer.addWidget(scroll)
        conteudo = QWidget(); scroll.setWidget(conteudo)
        lay = QVBoxLayout(conteudo); lay.setContentsMargins(10,10,10,10); lay.setSpacing(10)

        # ── GERAL ────────────────────────────────────────────────────────────
        lay.addWidget(_label_sec("Análise geral"))
        self._cards_geral = QHBoxLayout(); self._cards_geral.setSpacing(10)
        lay.addLayout(self._cards_geral)
        self._kpi_row = QHBoxLayout(); self._kpi_row.setSpacing(10)
        for attr, titulo, cor in [
            ("_kpi_validos", "Dias Válidos",      C["TEXTO"]),
            ("_kpi_fin",     "Finalizados",       C["POSITIVO"]),
            ("_kpi_pct",     "% Finalizados",     C["CIANO"]),
            ("_kpi_gc",      "GoodCard Vencidos", C["NEGATIVO"]),
        ]:
            card = _kpi_card(titulo, "—", cor)
            labels = card.findChildren(QLabel)
            setattr(self, attr, labels[1] if len(labels) > 1 else None)
            self._kpi_row.addWidget(card, 1)
        lay.addLayout(self._kpi_row)
        self._graf_geral = self._linha_graficos(lay)

        # ── INDIVIDUAL ───────────────────────────────────────────────────────
        topo = QHBoxLayout(); topo.setSpacing(10)
        topo.addWidget(_label_sec("Análise individual"))
        self._cb_perfil = QComboBox(); self._cb_perfil.setMinimumWidth(200)
        self._cb_perfil.currentTextChanged.connect(self._mostrar_individual)
        topo.addWidget(self._cb_perfil); topo.addStretch()
        lay.addSpacing(8); lay.addLayout(topo)
        self._lbl_vazio = QLabel("Sem dados no mês selecionado.")
        self._lbl_vazio.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
        lay.addWidget(self._lbl_vazio)
        self._cards_ind = QHBoxLayout(); self._cards_ind.setSpacing(10)
        lay.addLayout(self._cards_ind)
        self._graf_ind = self._linha_graficos(lay)

    @staticmethod
    def _linha_graficos(lay):
        row = QHBoxLayout(); row.setSpacing(10)
        ws = []
        for _ in range(2):
            w = QWidget(); w.setMinimumHeight(340); w.setLayout(QVBoxLayout())
            w.layout().setContentsMargins(0,0,0,0)
            row.addWidget(w, 1); ws.append(w)
        lay.addLayout(row)
        return ws

    @staticmethod
    def _limpar_layout(lay):
        while lay.count():
            it = lay.takeAt(0)
            if it.widget(): it.widget().deleteLater()
            elif it.layout(): AbaGeral._limpar_layout(it.layout())

    @staticmethod
    def _preencher_cards(lay, d):
        AbaGeral._limpar_layout(lay)
        for chave, titulo, cor in CARDS_PRAZO:
            lay.addWidget(_kpi_card(titulo, f"{d.get(chave,0):,}", cor), 1)

    @staticmethod
    def _desenhar(widgets, geral, pend, sufixo=""):
        rosca, pareto = widgets
        for w in widgets: AbaGeral._limpar_layout(w.layout())

        fin  = geral.get("finalizados", 0)
        vals = [geral.get(k,0) for k in ["sem_pend_dentro","sem_pend_fora","com_pend_dentro","com_pend_fora"]]
        rotulos = ["Finalizados — no prazo","Finalizados — fora do prazo",
                   "Com pend. — no prazo","Com pend. — fora do prazo"]
        if fin > 0 and sum(vals) > 0:
            fig, ax = plt.subplots(figsize=(5, 4))
            wedges, _ = ax.pie(vals, labels=None, wedgeprops=dict(width=0.38),
                               colors=["#00c97a","#ffb830","#4f7cff","#ff4d6a"])
            ax.legend(wedges, [f"{l}: {v/fin:.1%}" for l,v in zip(rotulos,vals)],
                      title="Categorias", loc="center left", bbox_to_anchor=(0.9,0.5),
                      labelcolor=FG, facecolor=BG, edgecolor=GRID, framealpha=1.0)
            ax.set_title(f"Dias por categoria{sufixo}")
            rosca.layout().addWidget(_canvas(fig))

        if pend and sum(pend.values()) > 0:
            total_p = sum(pend.values())
            items = sorted(pend.items(), key=lambda kv: kv[1], reverse=True)
            rot = [k for k,_ in items]
            val = [(v/total_p)*100 for _,v in items]
            cores = [CORES_NIVEL_PEND.get(_nivel_pendencia(_norm_txt(k)),"#90A4AE") for k in rot]
            fig2, ax2 = plt.subplots(figsize=(5, 4))
            bars = ax2.bar(rot, val, color=cores, edgecolor=GRID)
            ax2.set_title(f"Pendências — % do total{sufixo}")
            ax2.set_ylabel("%"); ax2.set_ylim(0, max(val)*1.25)
            ax2.tick_params(axis="x", rotation=28)
            pad = max(val)*0.02
            for rct, v in zip(bars, val):
                ax2.text(rct.get_x()+rct.get_width()/2, rct.get_height()+pad, f"{v:.1f}%",
                         ha="center", va="bottom", fontsize=9, color=FG,
                         bbox=dict(facecolor=BG, alpha=0.7, boxstyle="round,pad=0.1"))
            pareto.layout().addWidget(_canvas(fig2))
        else:
            sem = QLabel("Sem pendências no período.")
            sem.setAlignment(Qt.AlignmentFlag.AlignCenter)
            sem.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
            pareto.layout().addWidget(sem)

    def selecionar_perfil(self, nome: str) -> None:
        if nome in self._individual:
            self._cb_perfil.setCurrentText(nome)

    def _mostrar_individual(self, nome):
        d = self._individual.get(nome)
        self._limpar_layout(self._cards_ind)
        for w in self._graf_ind: self._limpar_layout(w.layout())
        if not d: return
        self._preencher_cards(self._cards_ind, d["geral"])
        self._desenhar(self._graf_ind, d["geral"], d["pend"], f" — {nome}")

    def atualizar(self, geral, pend_geral, individual=None):
        dv  = geral.get("dias_validos", 0)
        fin = geral.get("finalizados", 0)
        pct = 0.0 if dv == 0 else fin / dv * 100.0
        for attr, val in [("_kpi_validos", f"{dv:,}"), ("_kpi_fin", f"{fin:,}"),
                          ("_kpi_pct", f"{pct:.1f}%"), ("_kpi_gc", f"{geral.get('goodcard_vencidos',0):,}")]:
            lbl = getattr(self, attr, None)
            if lbl: lbl.setText(val)
        self._preencher_cards(self._cards_geral, geral)
        self._desenhar(self._graf_geral, geral, pend_geral, " — geral")

        self._individual = individual or {}
        self._lbl_vazio.setVisible(not self._individual)
        self._cb_perfil.blockSignals(True)
        self._cb_perfil.clear(); self._cb_perfil.addItems(list(self._individual))
        self._cb_perfil.setEnabled(len(self._individual) > 1)  # não-admin: só o próprio
        self._cb_perfil.blockSignals(False)
        self._mostrar_individual(self._cb_perfil.currentText())


# ─────────────────────────────────────────────────────────────────────────────
# ABA REGIONAIS
# ─────────────────────────────────────────────────────────────────────────────

class AbaRegionais(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        lay = QVBoxLayout(self); lay.setContentsMargins(10,10,10,10); lay.setSpacing(8)

        # Controle de filtro de regional
        ctrl = QHBoxLayout()
        ctrl.addWidget(QLabel("Regional (Pareto):"))
        self._cb_reg = QComboBox(); self._cb_reg.setFixedWidth(100)
        self._cb_reg.currentTextChanged.connect(self._filtrar_pareto)
        ctrl.addWidget(self._cb_reg); ctrl.addStretch()
        lay.addLayout(ctrl)

        # Empilhado 100%
        self._area_emp = QWidget(); self._area_emp.setLayout(QVBoxLayout())
        self._area_emp.layout().setContentsMargins(0,0,0,0)
        lay.addWidget(self._area_emp, 2)

        # Pareto por regional
        self._area_pareto = QWidget(); self._area_pareto.setLayout(QVBoxLayout())
        self._area_pareto.layout().setContentsMargins(0,0,0,0)
        lay.addWidget(self._area_pareto, 1)

        self._regionais_cache = {}

    def _limpar(self, widget):
        lay = widget.layout()
        if lay:
            while lay.count():
                item = lay.takeAt(0)
                if item.widget(): item.widget().deleteLater()

    def atualizar(self, regionais):
        self._regionais_cache = regionais

        # Empilhado 100%
        self._limpar(self._area_emp)
        data_emp = []
        for reg, d in regionais.items():
            base = d.get("finalizados",0)
            if base == 0: continue
            data_emp.append({
                "Regional":                    reg,
                "Sem pend. — No prazo":        d.get("sem_pend_dentro",0)/base*100,
                "Sem pend. — Fora do prazo":   d.get("sem_pend_fora",0)/base*100,
                "Com pend. — No prazo":        d.get("com_pend_dentro",0)/base*100,
                "Com pend. — Fora do prazo":   d.get("com_pend_fora",0)/base*100,
            })
        if data_emp:
            df_emp = pd.DataFrame(data_emp).set_index("Regional")
            fig, ax = plt.subplots(figsize=(10, 3.5))
            df_emp[["Sem pend. — No prazo","Sem pend. — Fora do prazo",
                    "Com pend. — No prazo","Com pend. — Fora do prazo"]].plot(
                kind="bar", stacked=True, ax=ax, width=0.7, color=CORES_STACKED)
            ax.set_title("Distribuição por Regional (%)"); ax.set_ylabel("%"); ax.set_ylim(0,115)
            ax.tick_params(axis="x", rotation=0)
            ax.legend(loc="upper right", facecolor=BG, edgecolor=GRID, labelcolor=FG)
            self._area_emp.layout().addWidget(_canvas(fig))

        # Combo de regionais
        regs = sorted(regionais.keys())
        self._cb_reg.blockSignals(True)
        self._cb_reg.clear()
        self._cb_reg.addItems(regs)
        self._cb_reg.blockSignals(False)
        self._filtrar_pareto()

    def _filtrar_pareto(self):
        self._limpar(self._area_pareto)
        reg = self._cb_reg.currentText()
        if not reg or reg not in self._regionais_cache: return
        d = self._regionais_cache[reg]
        pend = d.get("pend_por_rotulo", Counter())
        if not pend or sum(pend.values()) == 0: return

        total_p = sum(pend.values())
        items   = sorted(pend.items(), key=lambda kv: kv[1], reverse=True)
        rot     = [k for k,_ in items]
        val     = [(v/total_p)*100 for _,v in items]
        cores   = [CORES_NIVEL_PEND.get(_nivel_pendencia(_norm_txt(k)),"#90A4AE") for k in rot]

        fig, ax = plt.subplots(figsize=(10, 3))
        bars = ax.bar(rot, val, color=cores, edgecolor=GRID)
        ax.set_title(f"Pendências — {reg}")
        ax.set_ylabel("%"); ax.set_ylim(0, max(val)*1.25 if val else 1)
        ax.tick_params(axis="x", rotation=28)
        pad = max(val)*0.02 if val else 0.5
        for rct, v in zip(bars, val):
            ax.text(rct.get_x()+rct.get_width()/2, rct.get_height()+pad,
                    f"{v:.1f}%", ha="center", va="bottom",
                    fontsize=8, color=FG,
                    bbox=dict(facecolor=BG, alpha=0.7, boxstyle="round,pad=0.1"))
        self._area_pareto.layout().addWidget(_canvas(fig))


# ─────────────────────────────────────────────────────────────────────────────
# ABA LOJAS
# ─────────────────────────────────────────────────────────────────────────────

def _ordem_loja(nome) -> tuple:
    """Ordem numérica das lojas (4 antes de 12); nomes sem número vão para o fim."""
    import re
    dig = re.sub(r"\D", "", str(nome))
    return (0, int(dig), str(nome)) if dig else (1, 0, str(nome))


class AbaLojas(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        lay = QVBoxLayout(self); lay.setContentsMargins(10,10,10,10); lay.setSpacing(8)

        ctrl = QHBoxLayout()
        ctrl.addWidget(QLabel("Regional:"))
        self._cb_reg = QComboBox(); self._cb_reg.setFixedWidth(90)
        self._cb_reg.addItem("Todas"); self._cb_reg.currentTextChanged.connect(self._filtrar)
        ctrl.addWidget(self._cb_reg)
        self._chk_abaixo = QCheckBox("Gráfico: só lojas abaixo de 100%")
        self._chk_abaixo.setChecked(True)
        self._chk_abaixo.toggled.connect(self._filtrar)
        ctrl.addWidget(self._chk_abaixo)
        btn_xlsx = _btn("📊 Exportar XLSX", cor=C["POSITIVO"])
        btn_xlsx.clicked.connect(self._exportar)
        ctrl.addWidget(btn_xlsx); ctrl.addStretch()
        lay.addLayout(ctrl)

        # Uma única página rolável: a tabela aparece inteira (sem rolagem própria) e o gráfico
        # vem logo abaixo — a roda do mouse rola a página em qualquer ponto.
        scroll = QScrollArea(); scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        pagina = QWidget(); scroll.setWidget(pagina)
        pl = QVBoxLayout(pagina); pl.setContentsMargins(0,0,6,0); pl.setSpacing(12)

        # Tabela
        self._tbl = _TabelaEncadeada(0, 7)
        self._tbl.setHorizontalHeaderLabels(
            ["Loja","Regional","Dias Válidos","Finalizados","% Fin.","Com Pend.","GoodCard"])
        self._tbl.verticalHeader().setVisible(False)
        self._tbl.setAlternatingRowColors(True)
        self._tbl.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self._tbl.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self._tbl.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        hdr = self._tbl.horizontalHeader()
        hdr.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        for i in range(2, 7):
            hdr.setSectionResizeMode(i, QHeaderView.ResizeMode.Stretch)
        pl.addWidget(self._tbl)

        # Gráfico de barras (cada barra tem altura fixa; a página rola)
        self._area_bar = QWidget(); self._area_bar.setLayout(QVBoxLayout())
        self._area_bar.layout().setContentsMargins(0,0,0,0)
        pl.addWidget(self._area_bar)
        pl.addStretch()
        lay.addWidget(scroll, 1)

        self._lojas_cache = {}
        self._df_export: pd.DataFrame | None = None

    def _ajustar_altura_tabela(self):
        """Altura = cabeçalho + todas as linhas: a tabela não rola sozinha, a página é que rola."""
        t = self._tbl
        altura = t.horizontalHeader().height() + sum(t.rowHeight(r) for r in range(t.rowCount())) \
                 + 2 * t.frameWidth() + 2
        t.setFixedHeight(max(altura, t.horizontalHeader().height() + 40))

    def _limpar_canvas(self):
        lay = self._area_bar.layout()
        while lay.count():
            item = lay.takeAt(0)
            if item.widget(): item.widget().deleteLater()

    def atualizar(self, lojas):
        self._lojas_cache = lojas
        regs = sorted({reg for reg,_ in lojas.keys()})
        self._cb_reg.blockSignals(True)
        self._cb_reg.clear()
        self._cb_reg.addItem("Todas")
        self._cb_reg.addItems(regs)
        self._cb_reg.blockSignals(False)
        self._filtrar()

    def _filtrar(self):
        reg_sel = self._cb_reg.currentText()
        self._tbl.setRowCount(0)
        self._limpar_canvas()

        rows = []
        for (reg, nome), d in sorted(self._lojas_cache.items(), key=lambda x: (x[0][0], _ordem_loja(x[0][1]))):
            if reg_sel != "Todas" and reg != reg_sel: continue
            dv   = d.get("dias_validos", 0)
            fin  = d.get("finalizados", 0)
            pct  = 0.0 if dv == 0 else fin/dv*100
            pend = d.get("com_pend_dentro",0) + d.get("com_pend_fora",0)
            gc   = d.get("goodcard_vencidos", 0)
            rows.append({"Loja":nome,"Regional":reg,"Dias Válidos":dv,
                         "Finalizados":fin,"% Fin.":round(pct,1),"Com Pend.":pend,"GoodCard":gc})

        self._df_export = pd.DataFrame(rows)

        for row in rows:
            r = self._tbl.rowCount(); self._tbl.insertRow(r)
            pct = row["% Fin."]
            cor_pct = C["POSITIVO"] if pct >= 90 else C["ALERTA"] if pct >= 70 else C["NEGATIVO"]
            for c, (chave, aln_dir, cor) in enumerate([
                ("Loja",       False, None),
                ("Regional",   False, None),
                ("Dias Válidos",True,  None),
                ("Finalizados", True,  None),
                ("% Fin.",      True,  cor_pct),
                ("Com Pend.",   True,  C["ALERTA"] if row["Com Pend."]>0 else None),
                ("GoodCard",    True,  C["NEGATIVO"] if row["GoodCard"]>0 else None),
            ]):
                txt  = str(row[chave]) + ("%" if chave == "% Fin." else "")
                item = QTableWidgetItem(txt)
                item.setTextAlignment(Qt.AlignmentFlag.AlignVCenter |
                    (Qt.AlignmentFlag.AlignRight if aln_dir else Qt.AlignmentFlag.AlignLeft))
                if cor: item.setForeground(__import__("PyQt6.QtGui",fromlist=["QColor"]).QColor(cor))
                self._tbl.setItem(r, c, item)

        self._ajustar_altura_tabela()

        # Gráfico barras % finalizados por loja (piores primeiro)
        sel = [r for r in rows if r["Dias Válidos"] > 0]
        if self._chk_abaixo.isChecked():
            sel = [r for r in sel if r["% Fin."] < 100]
        sel.sort(key=lambda r: (r["% Fin."], r["Loja"]))
        lay = self._area_bar.layout()
        if not sel:
            msg = QLabel("Todas as lojas estão em 100% no período." if rows else "Sem dados.")
            msg.setAlignment(Qt.AlignmentFlag.AlignCenter)
            msg.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:10pt;background:transparent;border:none;")
            lay.addWidget(msg); return

        nomes = [f'{r["Loja"]} ({r["Regional"]})' for r in sel][::-1]   # pior no topo
        vals  = [r["% Fin."] for r in sel][::-1]
        cores = [C["POSITIVO"] if v>=90 else C["ALERTA"] if v>=70 else C["NEGATIVO"] for v in vals]
        fig, ax = plt.subplots(figsize=(10, len(nomes)*0.36 + 1.4))
        barras = ax.barh(nomes, vals, color=cores, edgecolor=GRID, height=0.65)
        ax.set_xlim(0, 112)
        ax.axvline(100, color=GRID, linewidth=1, linestyle="--")
        ax.set_title("% Finalizados por Loja" + (" — abaixo de 100%" if self._chk_abaixo.isChecked() else ""))
        ax.set_xlabel("%"); ax.tick_params(axis="y", labelsize=9)
        ax.grid(False); ax.grid(True, axis="x", color=GRID, alpha=0.5, linewidth=0.6)
        for bar, v in zip(barras, vals):
            ax.text(v+1, bar.get_y()+bar.get_height()/2, f"{v:.1f}%",
                    va="center", fontsize=9, color=FG)
        cv = _canvas(fig)
        cv.setMinimumHeight(int(fig.get_figheight()*fig.dpi))
        lay.addWidget(cv)

    def _exportar(self):
        if self._df_export is None or self._df_export.empty:
            QMessageBox.information(self, "Exportar", "Sem dados para exportar."); return
        path, _ = QFileDialog.getSaveFileName(self,"Exportar XLSX","analise_lojas.xlsx","Excel (*.xlsx)")
        if not path: return
        try:
            u = get_current_user() or {}
            exportar_excel(path, {"Lojas": self._df_export}, titulo="Análise mensal — Lojas",
                           usuario=u.get("nome") or u.get("username"))
            QMessageBox.information(self, "Sucesso", f"Exportado:\n{path}")
        except Exception as e:
            log.exception("Erro em %s", __name__)
            QMessageBox.critical(self, "Erro", str(e))
