"""
ui_qt/adiantamentos.py — Adiantamentos em PyQt6, no padrão das conciliações do Prisma.

Duas ferramentas, como no painel antigo (agora em guias internas):
    Balancete × Financeiro    — regras em adiantamento/regras_balancete.py
                                (comparação por fornecedor + conciliação Débito × Crédito por centro de custo)
    Balancete × Adiantamento  — regras em adiantamento/regras_adiantamento.py
                                (cruzamento por Cód. CC, gera a análise em Excel)
"""
from __future__ import annotations

import os
from datetime import datetime
from typing import Callable

from PyQt6.QtCore import QTimer, pyqtSignal
from PyQt6.QtWidgets import (
    QComboBox, QDialog, QDoubleSpinBox, QFileDialog, QGroupBox, QHBoxLayout, QLabel, QLineEdit, QMessageBox,
    QPushButton, QTabWidget, QVBoxLayout, QWidget,
)

from adiantamento import regras_adiantamento as ra
from adiantamento import regras_balancete as rb
from compartilhado.conciliacao.tela_base import SeletorArquivo
from compartilhado.conciliacao.tela_comum import _ajustar_colunas, _btn, _cell, _label_secao, _tabela
from ui_qt.comum import DIREITA, Indicador, Tarefa, abrir_no_windows, brl, cabecalho, rotulo, texto_mudo

EXCEL = "Excel (*.xlsx *.xlsm);;Todos (*.*)"

# status → cor das conciliações do Prisma
COR_BF = {"OK": "conciliado", "Divergente": "pendente", "Só no Balancete": "parcial", "Só no Financeiro": "outra_conta"}
COR_BA = {ra.ST_OK: "conciliado", ra.ST_DIF: "pendente", ra.ST_AMBIGUO: "parcial", ra.ST_SEM_BAL: "ignorado",
          ra.ST_SO_BAL: "outra_conta"}
ROTULO_BA = {ra.ST_OK: "Confere", ra.ST_DIF: "Divergente", ra.ST_AMBIGUO: "Ambíguo (várias filiais)",
             ra.ST_SEM_BAL: "Não encontrado no balancete", ra.ST_SO_BAL: "Só no balancete"}


def _txt(v) -> str:
    if v is None:
        return ""
    try:
        import pandas as pd
        if pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    return str(v)


def _ordenavel(tabela, ao_ordenar) -> None:
    h = tabela.horizontalHeader()
    h.setSectionsClickable(True)
    h.sectionClicked.connect(ao_ordenar)
    h.setToolTip("Clique no título da coluna para ordenar")


def _chave_ordem(v):
    """Números antes, depois texto; None vai para o fim."""
    if v is None:
        return (2, 0, "")
    if isinstance(v, (int, float)):
        return (0, v, "")
    return (1, 0, str(v).lower())


# ─────────────────────────────────────────────────────────────────────────────
# Débito × Crédito (janela de resultado)
# ─────────────────────────────────────────────────────────────────────────────
def dialogo_deb_cred(conciliados: list, nao_conciliados: list, total: int, sugestao: str, parent=None) -> QDialog:
    dlg = QDialog(parent)
    dlg.setWindowTitle("Conciliação Débito × Crédito — Prisma")
    dlg.resize(1180, 680)
    lay = QVBoxLayout(dlg)
    lay.setContentsMargins(24, 20, 24, 18)
    lay.setSpacing(8)
    t = QLabel("Conciliação Débito × Crédito")
    t.setObjectName("tela_titulo")
    lay.addWidget(t)
    lay.addWidget(texto_mudo(f"{len(conciliados)} par(es) conciliado(s) · {len(nao_conciliados)} de {total} "
                             "lançamento(s) sem par. O débito só baixa contra crédito de mesmo valor no mesmo "
                             "centro de custo."))
    abas = QTabWidget()
    ta = _tabela(["Cód. CC", "Fornecedor", "Valor", "Data déb.", "Histórico débito", "Data créd.",
                  "Histórico crédito"])
    ta.setRowCount(len(conciliados))
    for i, r in enumerate(conciliados):
        vals = [r["centro_cod"], r["centro_nome"], brl(r["valor"]), r["data_debito"], r["historico_debito"],
                r["data_credito"], r["historico_credito"]]
        for c, v in enumerate(vals):
            ta.setItem(i, c, _cell(_txt(v), "conciliado", alinhamento=DIREITA if c == 2 else None))
    _ajustar_colunas(ta, largura_max=320)
    tb = _tabela(["Tipo", "Data", "Cód. CC", "Fornecedor (centro de custo)", "Valor", "Histórico"])
    tb.setRowCount(len(nao_conciliados))
    for i, r in enumerate(nao_conciliados):
        deb = r["tipo"] == "DÉBITO"
        st = "pendente" if deb else "parcial"
        vals = ["Débito" if deb else "Crédito", r["data"], r["centro_cod"], r["centro_nome"],
                brl(r["debito"] if deb else r["credito"]), r["historico"]]
        for c, v in enumerate(vals):
            tb.setItem(i, c, _cell(_txt(v), st, negrito=(c == 0), alinhamento=DIREITA if c == 4 else None))
    _ajustar_colunas(tb, largura_max=360)
    abas.addTab(tb, f"Sem par ({len(nao_conciliados)})")
    abas.addTab(ta, f"Conciliados ({len(conciliados)})")
    lay.addWidget(abas, 1)

    rod = QHBoxLayout()
    rod.addStretch(1)
    exp = QPushButton("Exportar Excel (2 abas)")
    exp.setObjectName("btn_secundario")

    def exportar():
        p, _ = QFileDialog.getSaveFileName(dlg, "Salvar conciliação", sugestao, "Excel (*.xlsx)")
        if not p:
            return
        try:
            rb.exportar_conciliacao_xlsx(conciliados, nao_conciliados, p)
        except PermissionError:
            QMessageBox.critical(dlg, "Exportar", "Não foi possível gravar. O arquivo está aberto no Excel?")
            return
        if QMessageBox.question(dlg, "Exportar", "Arquivo salvo.\nDeseja abrir?") == QMessageBox.StandardButton.Yes:
            abrir_no_windows(dlg, p, "Exportar")

    exp.clicked.connect(exportar)
    fechar = QPushButton("Fechar")
    fechar.setDefault(True)
    fechar.clicked.connect(dlg.accept)
    rod.addWidget(exp)
    rod.addWidget(fechar)
    lay.addLayout(rod)
    dlg.abas, dlg.tab_conciliados, dlg.tab_sem_par = abas, ta, tb
    return dlg


# ─────────────────────────────────────────────────────────────────────────────
# Guia 1 — Balancete × Financeiro
# ─────────────────────────────────────────────────────────────────────────────
class PainelBalanceteFinanceiro(QWidget):
    COLUNAS = ["Emp.", "Cód.", "Fornecedor", "Balancete", "Financeiro", "Diferença", "Situação"]
    CHAVES = ["emp", "cod", "nome", "bal", "fin", "dif", "status"]

    def __init__(self, comparar: Callable | None = None, conciliar: Callable | None = None, parent=None):
        super().__init__(parent)
        self._comparar = comparar or rb.carregar_comparacao
        self._conciliar = conciliar or rb.conciliar_arquivo
        self._tarefa: Tarefa | None = None
        self.res: list[dict] = []
        self._ordem = (None, False)
        self.dialogo = None
        self._montar()

    def _montar(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(0, 12, 0, 0)
        raiz.setSpacing(10)
        grp = QGroupBox("Arquivo")
        gl = QVBoxLayout(grp)
        gl.setContentsMargins(14, 16, 14, 12)
        gl.setSpacing(6)
        self.arq = SeletorArquivo("Arquivo", EXCEL)
        self.arq._campo.setPlaceholderText("Planilha com as abas Balancete e Financeiro (lançamentos na 1ª aba)")
        self.arq._campo.textChanged.connect(self._arquivo_mudou)
        gl.addWidget(self.arq)
        op = QHBoxLayout()
        op.setSpacing(8)
        op.addSpacing(124)
        op.addWidget(rotulo("Tolerância"))
        self.tol = QDoubleSpinBox()
        self.tol.setPrefix("R$ ")
        self.tol.setDecimals(2)
        self.tol.setSingleStep(0.01)
        self.tol.setRange(0, 1_000_000)
        self.tol.setValue(rb.TOLERANCIA_PADRAO)
        self.tol.setFixedHeight(34)
        self.tol.setButtonSymbols(QDoubleSpinBox.ButtonSymbols.NoButtons)
        self.tol.setFixedWidth(110)
        self.tol.setToolTip("Diferença aceita para considerar o fornecedor OK (vale também para Débito × Crédito)")
        self.tol.editingFinished.connect(lambda: self.comparar() if self.res else None)
        op.addWidget(self.tol)
        self.lbl_status = texto_mudo("Escolha a planilha: a comparação roda assim que o arquivo é escolhido.")
        op.addWidget(self.lbl_status, 1)
        self.btn_csv = _btn("Exportar CSV", largura=120)
        self.btn_csv.setObjectName("btn_secundario")
        self.btn_csv.clicked.connect(self._exportar_csv)
        self.btn_debcred = _btn("Conciliar Déb × Créd", largura=170)
        self.btn_debcred.setObjectName("btn_secundario")
        self.btn_debcred.setToolTip("Débito × crédito de mesmo valor no mesmo centro de custo (1ª aba do arquivo)")
        self.btn_debcred.clicked.connect(self.conciliar_deb_cred)
        self.btn_comparar = _btn("Comparar", largura=120)
        self.btn_comparar.clicked.connect(self.comparar)
        for b in (self.btn_csv, self.btn_debcred, self.btn_comparar):
            op.addWidget(b)
        gl.addLayout(op)
        raiz.addWidget(grp)

        self.painel = QWidget()
        pl = QVBoxLayout(self.painel)
        pl.setContentsMargins(0, 0, 0, 0)
        pl.setSpacing(10)
        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {"total": Indicador("Fornecedores"), "OK": Indicador("OK"),
                    "Divergente": Indicador("Divergentes"), "Só no Balancete": Indicador("Só no Balancete"),
                    "Só no Financeiro": Indicador("Só no Financeiro")}
        for w in self.ind.values():
            kp.addWidget(w, 1)
        pl.addLayout(kp)
        fl = QHBoxLayout()
        fl.addWidget(_label_secao("Fornecedores"))
        fl.addStretch(1)
        self.cb_status = QComboBox()
        self.cb_status.addItem("Todas as situações", None)
        for st in rb.STATUS:
            self.cb_status.addItem(st, st)
        self.cb_status.currentIndexChanged.connect(self._preencher)
        fl.addWidget(self.cb_status)
        self.busca = QLineEdit()
        self.busca.setPlaceholderText("Buscar código, empresa ou nome…")
        self.busca.setClearButtonEnabled(True)
        self.busca.setFixedHeight(34)
        self.busca.setMinimumWidth(260)
        self.busca.textChanged.connect(self._preencher)
        fl.addWidget(self.busca)
        pl.addLayout(fl)
        self.tabela = _tabela(self.COLUNAS)
        self.tabela.setToolTip("Duplo clique: detalhes do fornecedor")
        self.tabela.itemDoubleClicked.connect(lambda it: self._detalhe(it.row()))
        _ordenavel(self.tabela, self._ordenar)
        pl.addWidget(self.tabela, 1)
        raiz.addWidget(self.painel, 1)
        self.lbl_vazio = texto_mudo("Compara o saldo do Balancete com a soma do saldo atual do Financeiro, "
                                    "fornecedor a fornecedor.\nEscolha a planilha para começar.", centro=True)
        raiz.addWidget(self.lbl_vazio, 1)
        self.painel.hide()
        self._atualizar_botoes()

    # ── estado ──
    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def _atualizar_botoes(self, *_):
        tem = bool(self.arq.texto()) and not self.ocupado()
        self.btn_comparar.setEnabled(tem)
        self.btn_debcred.setEnabled(tem)
        self.btn_csv.setEnabled(bool(self.res) and not self.ocupado())

    def _arquivo_mudou(self, txt: str) -> None:
        self._atualizar_botoes()
        if txt.strip() and os.path.isfile(txt.strip()):
            self.comparar()

    def _rodar(self, fn, pronto, msg: str) -> None:
        self.lbl_status.setText(msg)
        t = Tarefa(fn, self)
        t.pronto.connect(pronto)
        t.falhou.connect(self._falhou)
        t.finished.connect(self._fim)
        self._tarefa = t
        t.start()
        self._atualizar_botoes()

    def _fim(self) -> None:
        self._tarefa = None
        QTimer.singleShot(0, self._atualizar_botoes)

    def _falhou(self, msg: str) -> None:
        self.lbl_status.setText(f"Erro: {msg}")
        QMessageBox.critical(self, "Adiantamentos", msg)

    # ── comparação ──
    def comparar(self) -> None:
        if self.ocupado() or not self.arq.texto():
            return
        p, tol = self.arq.texto(), self.tol.value()
        self._rodar(lambda: self._comparar(p, tol), self._comparado, "Carregando o arquivo…")

    def _comparado(self, res: list) -> None:
        self.res = res
        c = rb.contagem(res)
        self.ind["total"].definir(c["total"])
        self.ind["OK"].definir(c["OK"])
        self.ind["Divergente"].definir(c["Divergente"], ruim=bool(c["Divergente"]))
        self.ind["Só no Balancete"].definir(c["Só no Balancete"])
        self.ind["Só no Financeiro"].definir(c["Só no Financeiro"])
        self._preencher()
        self.painel.show()
        self.lbl_vazio.hide()
        self.lbl_status.setText(f"{len(res)} fornecedor(es) analisado(s).")

    def _ordenar(self, col: int) -> None:
        atual, desc = self._ordem
        self._ordem = (col, not desc if atual == col else False)
        self._preencher()

    def _visiveis(self) -> list[dict]:
        st = self.cb_status.currentData()
        b = self.busca.text().strip().lower()
        rows = [r for r in self.res if (not st or r["status"] == st)
                and (not b or b in str(r["cod"]).lower() or b in r["nome"].lower() or b in str(r["emp"]))]
        col, desc = self._ordem
        if col is not None:
            k = self.CHAVES[col]
            rows.sort(key=lambda r: _chave_ordem(r[k]), reverse=desc)
        return rows

    def _preencher(self, *_):
        rows = self._visiveis()
        self._linhas = rows
        t = self.tabela
        t.setRowCount(len(rows))
        for i, r in enumerate(rows):
            stc = COR_BF[r["status"]]
            vals = [r["emp"], r["cod"], r["nome"], brl(r["bal"]), brl(r["fin"]), brl(r["dif"]), r["status"]]
            for c, v in enumerate(vals):
                t.setItem(i, c, _cell(_txt(v), stc, negrito=(c == 6), alinhamento=DIREITA if 3 <= c <= 5 else None))
        _ajustar_colunas(t, largura_max=340)
        if self.res:
            self.lbl_status.setText(f"Exibindo {len(rows)} de {len(self.res)} fornecedores.")

    def _detalhe(self, linha: int) -> None:
        r = self._linhas[linha]
        QMessageBox.information(self, f"Fornecedor {r['emp']}-{r['cod']}",
                                f"Empresa:  {r['emp']}\nCódigo:  {r['cod']}\nNome:  {r['nome'] or '—'}\n\n"
                                f"Balancete:  {brl(r['bal'])}\nFinanceiro:  {brl(r['fin'])}\n"
                                f"Diferença:  {brl(r['dif'])}\n\nSituação:  {r['status']}")

    def _exportar_csv(self) -> None:
        if not self.res:
            return
        sug = os.path.join(os.path.dirname(self.arq.texto()), "balancete_x_financeiro.csv")
        p, _ = QFileDialog.getSaveFileName(self, "Salvar CSV", sug, "CSV (*.csv)")
        if not p:
            return
        try:
            rb.exportar_csv(self.res, p)
        except PermissionError:
            QMessageBox.critical(self, "Exportar CSV", "Não foi possível gravar. O arquivo está aberto no Excel?")
            return
        self.lbl_status.setText(f"CSV salvo em {p}")

    # ── débito × crédito ──
    def conciliar_deb_cred(self) -> None:
        if self.ocupado() or not self.arq.texto():
            return
        p, tol = self.arq.texto(), self.tol.value()
        self._rodar(lambda: self._conciliar(p, tol), self._conciliado, "Conciliando débitos e créditos…")

    def _conciliado(self, res) -> None:
        conc, nao, total = res
        self.lbl_status.setText(f"Conciliação concluída — {len(conc)} par(es) conciliado(s), "
                                f"{len(nao)} de {total} lançamentos sem par.")
        sug = os.path.join(os.path.dirname(self.arq.texto()), "conciliacao_debito_credito.xlsx")
        self.dialogo = dialogo_deb_cred(conc, nao, total, sug, self)
        self.dialogo.open()


# ─────────────────────────────────────────────────────────────────────────────
# Guia 2 — Balancete × Adiantamento
# ─────────────────────────────────────────────────────────────────────────────
class PainelBalanceteAdiantamento(QWidget):
    log = pyqtSignal(str)
    COLUNAS = ["Cód. CC", "C. Custo (balancete)", "Fornecedor (adiantamento)", "Linhas", "Adiantamento",
               "Saldo balancete", "Diferença", "Situação", "Observação"]

    def __init__(self, processar: Callable | None = None, pedir_saida: Callable[[str], str] | None = None,
                 parent=None):
        super().__init__(parent)
        self._processar = processar or ra.processa
        self._pedir_saida = pedir_saida or self._dialogo_saida
        self._tarefa: Tarefa | None = None
        self._saida = ""
        self.linhas: list[dict] = []
        self.log.connect(lambda m: self.lbl_status.setText(m.strip()))
        self._montar()

    def _montar(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(0, 12, 0, 0)
        raiz.setSpacing(10)
        grp = QGroupBox("Arquivos")
        gl = QVBoxLayout(grp)
        gl.setContentsMargins(14, 16, 14, 12)
        gl.setSpacing(6)
        self.arq_ad = SeletorArquivo("Adiantamento", EXCEL)
        self.arq_ad._campo.setPlaceholderText(f"Planilha de adiantamento — aba '{ra.ABA_ADIANTAMENTO}', "
                                              f"linhas '{ra.STATUS_ALVO}'")
        self.arq_bal = SeletorArquivo("Balancete", "Excel (*.xls *.xlsx);;Todos (*.*)")
        self.arq_bal._campo.setPlaceholderText("Balancete do Protheus — conta ADIANTAMENTOS A FORN. DIVERSOS")
        for a in (self.arq_ad, self.arq_bal):
            a._campo.textChanged.connect(self._atualizar_botoes)
            gl.addWidget(a)
        ac = QHBoxLayout()
        self.lbl_status = texto_mudo("Escolha os dois arquivos e clique em Gerar análise.")
        ac.addWidget(self.lbl_status, 1)
        self.btn_pasta = _btn("Abrir pasta", largura=110)
        self.btn_pasta.setObjectName("btn_secundario")
        self.btn_pasta.clicked.connect(lambda: abrir_no_windows(self, os.path.dirname(self._saida), "Adiantamentos"))
        self.btn_abrir = _btn("Abrir análise", largura=120)
        self.btn_abrir.setObjectName("btn_secundario")
        self.btn_abrir.clicked.connect(lambda: abrir_no_windows(self, self._saida, "Adiantamentos"))
        self.btn_gerar = _btn("Gerar análise", largura=140)
        self.btn_gerar.clicked.connect(self.gerar)
        for b in (self.btn_pasta, self.btn_abrir, self.btn_gerar):
            ac.addWidget(b)
        gl.addLayout(ac)
        raiz.addWidget(grp)

        self.painel = QWidget()
        pl = QVBoxLayout(self.painel)
        pl.setContentsMargins(0, 0, 0, 0)
        pl.setSpacing(10)
        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {ra.ST_OK: Indicador("Confere"), ra.ST_DIF: Indicador("Divergentes"),
                    ra.ST_AMBIGUO: Indicador("Ambíguos", "Código em várias filiais e o nome não decidiu"),
                    ra.ST_SEM_BAL: Indicador("Sem balancete", "Em aberto no adiantamento, sem CC no balancete"),
                    ra.ST_SO_BAL: Indicador("Só no balancete", "Saldo no balancete sem nada em aberto")}
        for w in self.ind.values():
            kp.addWidget(w, 1)
        pl.addLayout(kp)
        fl = QHBoxLayout()
        fl.addWidget(_label_secao("Análise por centro de custo"))
        fl.addStretch(1)
        self.cb_status = QComboBox()
        self.cb_status.addItem("Todas as situações", None)
        for st, rot in ROTULO_BA.items():
            self.cb_status.addItem(rot, st)
        self.cb_status.currentIndexChanged.connect(self._preencher)
        fl.addWidget(self.cb_status)
        self.busca = QLineEdit()
        self.busca.setPlaceholderText("Buscar código ou fornecedor…")
        self.busca.setClearButtonEnabled(True)
        self.busca.setFixedHeight(34)
        self.busca.setMinimumWidth(240)
        self.busca.textChanged.connect(self._preencher)
        fl.addWidget(self.busca)
        pl.addLayout(fl)
        self.tabela = _tabela(self.COLUNAS)
        pl.addWidget(self.tabela, 1)
        raiz.addWidget(self.painel, 1)
        self.lbl_vazio = texto_mudo("Cruza o que está em aberto na planilha de adiantamento com o saldo do "
                                    "balancete, por Cód. CC.\nO Excel da análise continua sendo gerado; o "
                                    "resultado aparece também aqui.", centro=True)
        raiz.addWidget(self.lbl_vazio, 1)
        self.painel.hide()
        self._atualizar_botoes()

    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def _atualizar_botoes(self, *_):
        prontos = bool(self.arq_ad.texto() and self.arq_bal.texto())
        self.btn_gerar.setEnabled(prontos and not self.ocupado())
        self.btn_gerar.setToolTip("" if prontos else "Escolha a planilha de adiantamento e o balancete")
        tem = bool(self._saida and os.path.exists(self._saida))
        self.btn_abrir.setVisible(tem)
        self.btn_pasta.setVisible(tem)

    def _dialogo_saida(self, sugestao: str) -> str:
        p, _ = QFileDialog.getSaveFileName(self, "Salvar análise", sugestao, "Excel (*.xlsx)")
        return p

    def gerar(self) -> None:
        if not self.btn_gerar.isEnabled():
            return
        ad, bal = self.arq_ad.texto(), self.arq_bal.texto()
        nome = f"analise_balancete_adiantamento_{datetime.now():%Y%m%d_%H%M}.xlsx"
        saida = self._pedir_saida(os.path.join(os.path.dirname(ad), nome))
        if not saida:
            return
        self.btn_gerar.setText("Gerando…")
        t = Tarefa(lambda: self._processar(ad, bal, saida, log=self.log.emit), self)
        t.pronto.connect(lambda res, saida=saida: self._pronto(res, saida))
        t.falhou.connect(self._falhou)
        t.finished.connect(self._fim)
        self._tarefa = t
        t.start()
        self._atualizar_botoes()

    def _fim(self) -> None:
        self.btn_gerar.setText("Gerar análise")
        self._tarefa = None
        QTimer.singleShot(0, self._atualizar_botoes)

    def _falhou(self, msg: str) -> None:
        if "Permission denied" in msg or "Errno 13" in msg:
            msg = "Não foi possível gravar o arquivo de saída.\nFeche-o no Excel e tente de novo."
        self.lbl_status.setText("Erro ao gerar a análise.")
        QMessageBox.critical(self, "Adiantamentos", msg)

    def _pronto(self, res, saida: str) -> None:
        df, so_bal = res
        self._saida = saida
        linhas = [{**r, "status": r["status"]} for r in df.to_dict("records")]
        linhas += [{"cod_cc": "", "c_custo": r["c_custo"], "fornecedor_adiant": r["fornecedor_bal"],
                    "qtd_linhas": None, "valor_adiantamento": None, "saldo_balancete": r["saldo_balancete"],
                    "diferenca": r["dif"], "status": ra.ST_SO_BAL, "obs": "Saldo no balancete sem nada em aberto"}
                   for r in so_bal.to_dict("records")]
        self.linhas = linhas
        for st, w in self.ind.items():
            n = sum(1 for r in linhas if r["status"] == st)
            w.definir(n, ruim=bool(n) and st in (ra.ST_DIF, ra.ST_SEM_BAL))
        self._preencher()
        self.painel.show()
        self.lbl_vazio.hide()
        self.lbl_status.setText(f"Análise salva em {saida}")

    def _preencher(self, *_):
        st = self.cb_status.currentData()
        b = self.busca.text().strip().lower()
        rows = [r for r in self.linhas if (not st or r["status"] == st)
                and (not b or b in f"{r['cod_cc']} {r['c_custo']} {r['fornecedor_adiant']} "
                                   f"{r.get('fornecedor_bal', '')}".lower())]
        t = self.tabela
        t.setRowCount(len(rows))
        for i, r in enumerate(rows):
            stc = COR_BA[r["status"]]
            vals = [r["cod_cc"], r["c_custo"], r["fornecedor_adiant"], _txt(r["qtd_linhas"]),
                    brl(r["valor_adiantamento"]), brl(r["saldo_balancete"]), brl(r["diferenca"]),
                    ROTULO_BA[r["status"]], r["obs"]]
            for c, v in enumerate(vals):
                it = _cell(_txt(v), stc, negrito=(c == 7), alinhamento=DIREITA if 3 <= c <= 6 else None)
                if c == 8:
                    it.setToolTip(_txt(v))
                t.setItem(i, c, it)
        _ajustar_colunas(t, largura_max=300)


# ─────────────────────────────────────────────────────────────────────────────
# Tela (as duas ferramentas em guias)
# ─────────────────────────────────────────────────────────────────────────────
class TelaAdiantamentos(QWidget):
    voltar = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(6)
        raiz.addLayout(cabecalho("Adiantamentos", "Balancete × Financeiro e Balancete × Adiantamento",
                                 self.voltar.emit))
        self.abas = QTabWidget()
        self.bal_fin = PainelBalanceteFinanceiro()
        self.bal_ad = PainelBalanceteAdiantamento()
        self.abas.addTab(self.bal_fin, "Balancete × Financeiro")
        self.abas.addTab(self.bal_ad, "Balancete × Adiantamento")
        raiz.addWidget(self.abas, 1)
