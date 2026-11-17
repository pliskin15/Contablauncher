"""
ui_qt/livro_fiscal.py — Livro Fiscal de Saída em PyQt6, no padrão das conciliações do Prisma.

Duas ferramentas, como no painel antigo (agora em guias internas), com regras em livro_fiscal_regras.py:
    Livro × Relatórios     — livro (PDF) × cupons, notas à vista e a prazo (PDFs), pelo número do documento
    Livro × Contabilidade  — NFC-e e NF-e por dia, livro (PDF) × razão (Excel)
O resultado, que antes saía como texto corrido, passa a aparecer em indicadores e tabelas.
"""
from __future__ import annotations

from typing import Callable

from PyQt6.QtCore import QTimer, pyqtSignal
from PyQt6.QtWidgets import QComboBox, QGroupBox, QHBoxLayout, QMessageBox, QSplitter, QTabWidget, QVBoxLayout, QWidget
from PyQt6.QtCore import Qt

import livro_fiscal_regras as regras
from compartilhado.conciliacao.tela_base import SeletorArquivo
from compartilhado.conciliacao.tela_comum import _ajustar_colunas, _btn, _cell, _label_secao, _tabela
from ui_qt.comum import DIREITA, Indicador, Tarefa, brl, cabecalho, texto_mudo

PDF = "PDF (*.pdf);;Todos (*.*)"
TOL = 0.01


def _st(dif: float) -> str:
    return "conciliado" if abs(dif) < TOL else "pendente"


class _Base(QWidget):
    """Arquivos + Executar em segundo plano + painel de resultado."""

    def __init__(self, analisar: Callable, parent=None):
        super().__init__(parent)
        self._analisar = analisar
        self._tarefa: Tarefa | None = None
        self.raiz = QVBoxLayout(self)
        self.raiz.setContentsMargins(0, 12, 0, 0)
        self.raiz.setSpacing(10)
        self.grp = QGroupBox("Arquivos")
        self.gl = QVBoxLayout(self.grp)
        self.gl.setContentsMargins(14, 16, 14, 12)
        self.gl.setSpacing(6)
        self.raiz.addWidget(self.grp)
        self.arqs: list[SeletorArquivo] = []

    def _arquivo(self, rotulo: str, dica: str, filtro: str = PDF) -> SeletorArquivo:
        s = SeletorArquivo(rotulo, filtro)
        s._campo.setPlaceholderText(dica)
        s._campo.textChanged.connect(self._atualizar_botoes)
        self.gl.addWidget(s)
        self.arqs.append(s)
        return s

    def _acoes(self, texto_vazio: str) -> None:
        ac = QHBoxLayout()
        self.lbl_status = texto_mudo(texto_vazio)
        ac.addWidget(self.lbl_status, 1)
        self.btn_exec = _btn("Executar", largura=120)
        self.btn_exec.clicked.connect(self.executar)
        ac.addWidget(self.btn_exec)
        self.gl.addLayout(ac)

    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def _atualizar_botoes(self, *_):
        pronto = all(a.texto() for a in self.arqs)
        self.btn_exec.setEnabled(pronto and not self.ocupado())
        self.btn_exec.setToolTip("" if pronto else "Selecione todos os arquivos")

    def executar(self) -> None:
        if not self.btn_exec.isEnabled():
            return
        caminhos = [a.texto() for a in self.arqs]
        self.btn_exec.setText("Executando…")
        self.lbl_status.setText("Lendo os arquivos…")
        t = Tarefa(lambda: self._analisar(*caminhos), self)
        t.pronto.connect(self.mostrar)
        t.falhou.connect(lambda m: (self.lbl_status.setText("Erro ao executar."), QMessageBox.critical(self, "Livro Fiscal", m)))
        t.finished.connect(self._fim)
        self._tarefa = t
        t.start()
        self._atualizar_botoes()

    def _fim(self) -> None:
        self.btn_exec.setText("Executar")
        self._tarefa = None
        QTimer.singleShot(0, self._atualizar_botoes)

    def mostrar(self, r: dict) -> None:
        raise NotImplementedError


class PainelRelatorios(_Base):
    def __init__(self, parent=None):
        super().__init__(regras.analisar_relatorios, parent)
        self.grp.setTitle("Arquivos (PDF)")
        self._arquivo("Livro fiscal", "Livro Fiscal de Saída")
        self._arquivo("Cupons", "Relatório de cupons (NFC-e)")
        self._arquivo("Notas à vista", "Relatório de notas à vista")
        self._arquivo("Notas a prazo", "Relatório de notas a prazo")
        self._acoes("Confere o livro com os relatórios, documento a documento (número da nota/cupom).")
        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {"so_livro": Indicador("Só no livro", "Documento do livro que não está em nenhum relatório"),
                    "dif": Indicador("Diferenças de valor"), "total": Indicador("Soma das diferenças"),
                    "geral": Indicador("Diferença geral", "Total do livro − total dos relatórios")}
        for w in self.ind.values():
            kp.addWidget(w, 1)
        self.raiz.addLayout(kp)
        corpo = QSplitter(Qt.Orientation.Horizontal)
        corpo.setChildrenCollapsible(False)
        esq = QWidget()
        el = QVBoxLayout(esq)
        el.setContentsMargins(0, 0, 0, 0)
        el.addWidget(_label_secao("Comparativo por tipo"))
        self.tab_tipos = _tabela(["Tipo", "Livro", "Relatórios", "Diferença"])
        el.addWidget(self.tab_tipos, 1)
        corpo.addWidget(esq)
        self.abas = QTabWidget()
        self.tab_dif = _tabela(["Situação", "Série", "Número", "Livro", "Relatório", "Diferença"])
        self.tab_good = _tabela(["Série", "Número", "Valor"])
        self.abas.addTab(self.tab_dif, "Divergências")
        self.abas.addTab(self.tab_good, "Notas GoodCard (à vista)")
        corpo.addWidget(self.abas)
        corpo.setSizes([420, 800])
        self.raiz.addWidget(corpo, 1)
        self._atualizar_botoes()

    def mostrar(self, r: dict) -> None:
        ndif = len(r["diferencas"])
        self.ind["so_livro"].definir(len(r["so_no_livro"]), ruim=bool(r["so_no_livro"]))
        self.ind["dif"].definir(ndif, ruim=bool(ndif))
        self.ind["total"].definir(brl(r["total_difs"]), ruim=r["total_difs"] > 0)
        self.ind["geral"].definir(brl(r["geral"]["dif"]), ruim=abs(r["geral"]["dif"]) >= TOL)
        tipos = [("NFC-e", r["por_tipo"]["NFCE"]), ("NF-e", r["por_tipo"]["NFS"]), ("Total", r["geral"])]
        t = self.tab_tipos
        t.setRowCount(3)
        for i, (nome, v) in enumerate(tipos):
            for c, x in enumerate([nome, brl(v["livro"]), brl(v["relatorio"]), brl(v["dif"])]):
                t.setItem(i, c, _cell(x, _st(v["dif"]), negrito=(c == 3 or i == 2), alinhamento=DIREITA if c else None))
        _ajustar_colunas(t)
        linhas = [("Só no livro", x["serie"], x["numero"], brl(x["valor"]), "—", brl(x["valor"]), "parcial")
                  for x in r["so_no_livro"]]
        linhas += [("Valor diferente", x["serie"], x["numero"], brl(x["livro"]), brl(x["relatorio"]), brl(x["dif"]),
                    "pendente") for x in r["diferencas"]]
        t = self.tab_dif
        t.setRowCount(len(linhas))
        for i, (*vals, st) in enumerate(linhas):
            for c, x in enumerate(vals):
                t.setItem(i, c, _cell(str(x), st, negrito=(c == 0), alinhamento=DIREITA if c >= 3 else None))
        _ajustar_colunas(t)
        self.abas.setTabText(0, f"Divergências ({len(linhas)})")
        t = self.tab_good
        t.setRowCount(len(r["notas_good"]))
        for i, g in enumerate(r["notas_good"]):
            for c, x in enumerate([g["serie"], g["numero"], brl(g["valor"])]):
                t.setItem(i, c, _cell(x, "parcial", alinhamento=DIREITA if c == 2 else None))
        _ajustar_colunas(t)
        self.abas.setTabText(1, f"Notas GoodCard ({len(r['notas_good'])})")
        c = r["contagem"]
        self.lbl_status.setText(f"Lidos: {c['livro']} lançamento(s) no livro, {c['cupons']} cupom(ns), {c['vista']} nota(s) "
                                f"à vista, {c['prazo']} a prazo · {r['em_ambos']} documento(s) nos dois lados.")


class PainelContabilidade(_Base):
    def __init__(self, parent=None):
        super().__init__(regras.analisar_contabilidade, parent)
        self.arq_pdf = self._arquivo("Livro fiscal", "Livro Fiscal de Saída (PDF)")
        self.arq_excel = self._arquivo("Contabilidade", "Razão em Excel (sem cabeçalho)", "Excel (*.xlsx *.xls);;Todos (*.*)")
        self._acoes("Confere, dia a dia, NFC-e e NF-e do livro com a contabilidade.")
        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {"livro": Indicador("Livro (período)"), "contab": Indicador("Contabilidade (período)"),
                    "dif": Indicador("Diferença"), "div": Indicador("Divergências (dia × tipo)")}
        for w in self.ind.values():
            kp.addWidget(w, 1)
        self.raiz.addLayout(kp)
        fl = QHBoxLayout()
        fl.addWidget(_label_secao("Dia a dia"))
        self.lbl_tot = texto_mudo()
        fl.addWidget(self.lbl_tot, 1)
        self.cb_mostrar = QComboBox()
        self.cb_mostrar.addItems(["Todos os dias", "Só dias com divergência"])
        self.cb_mostrar.currentIndexChanged.connect(self._preencher)
        fl.addWidget(self.cb_mostrar)
        self.raiz.addLayout(fl)
        self.tabela = _tabela(["Dia", "Livro NFC-e", "Contab. NFC-e", "Dif. NFC-e", "Livro NF-e", "Contab. NF-e",
                               "Dif. NF-e", "Situação"])
        self.raiz.addWidget(self.tabela, 1)
        self.res: dict | None = None
        self._atualizar_botoes()

    def mostrar(self, r: dict) -> None:
        self.res = r
        t = r["totais"]
        tl, tc = t["livro_nfce"] + t["livro_nfs"], t["cont_nfce"] + t["cont_nfs"]
        self.ind["livro"].definir(brl(tl))
        self.ind["contab"].definir(brl(tc))
        self.ind["dif"].definir(brl(tl - tc), ruim=abs(tl - tc) >= TOL)
        self.ind["div"].definir(len(r["divergencias"]), ruim=bool(r["divergencias"]))
        self.lbl_tot.setText(f"NFC-e: livro {brl(t['livro_nfce'])} × contab. {brl(t['cont_nfce'])}   ·   "
                             f"NF-e: livro {brl(t['livro_nfs'])} × contab. {brl(t['cont_nfs'])}")
        if r["divergencias"] and self.cb_mostrar.currentIndex() == 0:
            self.cb_mostrar.setCurrentIndex(1)               # abre nas divergências
        else:
            self._preencher()
        self.lbl_status.setText("Nenhuma divergência encontrada." if not r["divergencias"] else
                                f"{len(r['divergencias'])} divergência(s) em {len({d['dia'] for d in r['divergencias']})} dia(s).")

    def _preencher(self, *_):
        if not self.res:
            return
        so_div = self.cb_mostrar.currentIndex() == 1
        dias = []
        for d in self.res["dias"]:
            d1, d2 = d["livro_nfce"] - d["cont_nfce"], d["livro_nfs"] - d["cont_nfs"]
            ok = abs(d1) <= TOL and abs(d2) <= TOL
            if not (so_div and ok):
                dias.append((d, d1, d2, ok))
        t = self.tabela
        t.setRowCount(len(dias))
        for i, (d, d1, d2, ok) in enumerate(dias):
            st = "conciliado" if ok else "pendente"
            vals = [d["dia"], brl(d["livro_nfce"]), brl(d["cont_nfce"]), brl(d1), brl(d["livro_nfs"]), brl(d["cont_nfs"]),
                    brl(d2), "OK" if ok else "Divergência"]
            for c, x in enumerate(vals):
                t.setItem(i, c, _cell(x, st, negrito=(c == 7 or (c in (3, 6) and abs(d1 if c == 3 else d2) > TOL)),
                                      alinhamento=DIREITA if 0 < c < 7 else None))
        _ajustar_colunas(t)


class TelaLivroFiscal(QWidget):
    voltar = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(6)
        raiz.addLayout(cabecalho("Livro Fiscal Saída", "Livro × relatórios de cupons e notas, e livro × contabilidade, "
                                 "dia a dia", self.voltar.emit))
        self.abas = QTabWidget()
        self.relatorios = PainelRelatorios()
        self.contabilidade = PainelContabilidade()
        self.abas.addTab(self.relatorios, "Livro × Relatórios")
        self.abas.addTab(self.contabilidade, "Livro × Contabilidade")
        raiz.addWidget(self.abas, 1)
