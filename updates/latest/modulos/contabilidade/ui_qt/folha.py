"""
ui_qt/folha.py — Folha de Pagamento x Contábil em PyQt6, no padrão do Prisma.

Regras: folha_regras.py (as mesmas da tela antiga, fopag_v2.py). O que muda (só apresentação):
    - os quatro arquivos (base, Folha Analítica em PDF, Razão e PemazaWeb) ficam num quadro só, cada um com o
      que foi lido; os botões de comparar só ficam ativos quando os arquivos necessários estão carregados;
    - PDF e Razão são lidos em segundo plano;
    - ao importar o PemazaWeb com um Razão já carregado, o Razão é relido sozinho (antes era preciso
      importá-lo de novo para aplicar o de-para);
    - duplo clique numa conta da "Visão por conta" a analisa; as abas mostram as contagens por status.
"""
from __future__ import annotations

import os

from PyQt6.QtCore import pyqtSignal
from PyQt6.QtWidgets import (QComboBox, QFileDialog, QGridLayout, QGroupBox, QHBoxLayout, QLabel, QLineEdit,
                             QMessageBox, QTabWidget, QVBoxLayout, QWidget)

import folha_regras as R
from compartilhado.conciliacao.tela_comum import _ajustar_colunas, _btn, _cell, _tabela
from ui_qt.comum import DIREITA, Indicador, Tarefa, cabecalho, texto_mudo

CONTA_PADRAO = "214.04.001"
COLS_CONTAS = ["Conta", "Total débito", "Total crédito", "Saldo (déb − créd)", "Qtd. lançamentos"]
COLS_LANC = ["Data", "Débito", "Crédito", "Valor", "Descrição", "Cód. evento"]
COLS_DIV = ["Cód. evento", "Descrição", "Conta débito", "Conta crédito", "Valor na base", "Valor no PDF",
            "Diferença", "Status"]
COLS_3V = ["Cód. evento", "Descrição", "Lado", "Valor base", "Valor PDF", "Valor razão", "Histórico (razão)",
           "Cód. conta partida", "Rubrica PemazaWeb", "Seq. razão", "Status"]


def _cor_status(status: str) -> str:
    if status == "OK":
        return "conciliado"
    if status == "DIVERGENTE":
        return "pendente"
    return "parcial"


def _v(x) -> str:
    return R.fmt(x) if x is not None else "—"


class TelaFolha(QWidget):
    voltar = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.df = None
        self.pdf_records = None
        self.razao_path = None
        self.pemazaweb_path = None
        self.razao_por_filial: dict = {}
        self.df_razao = None
        self.visao: list[dict] = []
        self.divergencias: list[dict] | None = None
        self.tres_vias: list[dict] | None = None
        self._tarefa: Tarefa | None = None
        self._montar()
        self._botoes()

    # ------------------------------------------------------------------ montagem
    def _montar(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(10)
        raiz.addLayout(cabecalho("Folha de Pagamento x Contábil", "Saldo da conta, base × Folha Analítica (PDF) por "
                                 "código de evento e base × PDF × Razão", self.voltar.emit))

        arq = QGroupBox("Arquivos")
        g = QGridLayout(arq)
        g.setContentsMargins(14, 16, 14, 12)
        g.setHorizontalSpacing(10)
        g.setVerticalSpacing(6)
        self.lbl = {}
        linhas = [("base", "Base exportada (.xlsx)", self.importar_base, "Nenhum arquivo importado"),
                  ("pdf", "Folha Analítica (PDF)", self.importar_pdf, "Nenhum PDF importado"),
                  ("razao", "Razão Modelo I (.xlsx/.ods)", self.importar_razao, "Nenhum razão importado"),
                  ("pema", "PemazaWeb (.xlsx)", self.importar_pemazaweb,
                   "Opcional — de-para de rubricas no Razão")]
        for i, (k, rot, fn, vazio) in enumerate(linhas):
            r = QLabel(rot)
            r.setObjectName("label_sec")
            g.addWidget(r, i, 0)
            b = _btn("Importar…", largura=110)
            b.setObjectName("btn_secundario")
            b.clicked.connect(fn)
            g.addWidget(b, i, 1)
            self.lbl[k] = texto_mudo(vazio)
            g.addWidget(self.lbl[k], i, 2)
        self.lbl_filial = texto_mudo("Filial")
        self.cmb_filial = QComboBox()
        self.cmb_filial.setMinimumWidth(220)
        self.cmb_filial.currentTextChanged.connect(self._aplicar_filial)
        g.addWidget(self.lbl_filial, 2, 3)
        g.addWidget(self.cmb_filial, 2, 4)
        self.lbl_filial.hide()
        self.cmb_filial.hide()
        g.setColumnStretch(2, 1)
        raiz.addWidget(arq)

        acoes = QHBoxLayout()
        acoes.setSpacing(8)
        acoes.addWidget(texto_mudo("Conta a analisar"))
        self.conta = QLineEdit(CONTA_PADRAO)
        self.conta.setFixedWidth(140)
        self.conta.returnPressed.connect(self.calcular)
        acoes.addWidget(self.conta)
        self.btn_calcular = _btn("Calcular", largura=100)
        self.btn_calcular.clicked.connect(self.calcular)
        self.btn_pdf = _btn("Comparar com o PDF")
        self.btn_pdf.setObjectName("btn_secundario")
        self.btn_pdf.clicked.connect(self.comparar_pdf)
        self.btn_3v = _btn("Comparar 3 vias (base × PDF × razão)")
        self.btn_3v.setObjectName("btn_secundario")
        self.btn_3v.clicked.connect(self.comparar_tres_vias)
        for b in (self.btn_calcular, self.btn_pdf, self.btn_3v):
            acoes.addWidget(b)
        acoes.addStretch(1)
        self.btn_txt = _btn("Exportar TXT Folha")
        self.btn_txt.setObjectName("btn_secundario")
        self.btn_txt.clicked.connect(self.exportar_txt)
        self.btn_xlsx = _btn("Exportar Excel")
        self.btn_xlsx.setObjectName("btn_secundario")
        self.btn_xlsx.setToolTip("Visão por conta, divergências × PDF e comparação 3 vias (as que foram geradas)")
        self.btn_xlsx.clicked.connect(self.exportar_excel)
        acoes.addWidget(self.btn_txt)
        acoes.addWidget(self.btn_xlsx)
        raiz.addLayout(acoes)

        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {"conta": Indicador("Conta"), "debito": Indicador("Total débito"),
                    "credito": Indicador("Total crédito"), "saldo": Indicador("Saldo (débito − crédito)", grande=True)}
        for k, i in self.ind.items():
            kp.addWidget(i, 2 if k == "saldo" else 1)
        raiz.addLayout(kp)
        self.lbl_status = texto_mudo("Importe a base exportada para começar.")
        raiz.addWidget(self.lbl_status)

        self.abas = QTabWidget()
        self.tab_contas = _tabela(COLS_CONTAS)
        self.tab_contas.doubleClicked.connect(self._analisar_conta_da_linha)
        self.tab_lanc = _tabela(COLS_LANC)
        self.tab_div = _tabela(COLS_DIV)
        self.tab_3v = _tabela(COLS_3V)
        self.abas.addTab(self.tab_contas, "Visão por conta")
        self.abas.addTab(self.tab_lanc, "Lançamentos da conta")
        self.abas.addTab(self.tab_div, "Divergências × PDF")
        self.abas.addTab(self.tab_3v, "Comparação 3 vias")
        raiz.addWidget(self.abas, 1)

    # ------------------------------------------------------------------ estado
    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def _botoes(self) -> None:
        livre = not self.ocupado()
        tem_base = self.df is not None
        self.btn_calcular.setEnabled(livre and tem_base)
        self.btn_txt.setEnabled(livre and tem_base)
        self.btn_xlsx.setEnabled(livre and bool(self.visao))
        self.btn_pdf.setEnabled(livre and tem_base and bool(self.pdf_records))
        self.btn_3v.setEnabled(livre and tem_base and bool(self.pdf_records) and self.df_razao is not None)
        dica = []
        if not tem_base:
            dica.append("a base")
        if not self.pdf_records:
            dica.append("o PDF")
        self.btn_pdf.setToolTip("" if self.btn_pdf.isEnabled() else "Importe " + " e ".join(dica[:2]))
        if self.df_razao is None:
            dica.append("o Razão")
        self.btn_3v.setToolTip("" if self.btn_3v.isEnabled() else "Importe " + ", ".join(dica))

    def _rodar(self, fn, ao_pronto, aviso: str) -> None:
        if self.ocupado():
            return
        self.lbl_status.setText(aviso)
        t = Tarefa(fn, self)
        t.pronto.connect(ao_pronto)
        t.falhou.connect(self._falhou)
        t.finished.connect(self._fim)
        self._tarefa = t
        t.start()
        self._botoes()

    def _fim(self) -> None:
        self._tarefa = None
        self._botoes()

    def _falhou(self, msg: str) -> None:
        self.lbl_status.setText("Não foi possível ler o arquivo.")
        QMessageBox.critical(self, "Folha x Contábil", f"Não foi possível ler o arquivo:\n{msg}")

    def _conta(self) -> str | None:
        conta = self.conta.text().strip()
        if not conta:
            QMessageBox.warning(self, "Atenção", "Informe a conta que deseja analisar.")
            return None
        return conta

    # ------------------------------------------------------------------ importações
    def importar_base(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Selecione a base exportada", "", "Arquivos Excel (*.xlsx *.xls)")
        if not path:
            return
        try:
            df = R.ler_base(path)
        except ValueError as e:
            QMessageBox.critical(self, "Colunas não encontradas", str(e))
            return
        except Exception as e:                       # noqa: BLE001
            QMessageBox.critical(self, "Erro ao importar", f"Não foi possível ler o arquivo:\n{e}")
            return
        self.df = df
        self.divergencias = self.tres_vias = None
        self.lbl["base"].setText(f"{os.path.basename(path)}  ({len(df)} lançamentos)")
        self.calcular()                              # calcula com a conta já preenchida

    def importar_pdf(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Selecione a Folha Analítica (PDF)", "", "Arquivos PDF (*.pdf)")
        if path:
            self._rodar(lambda: R.parse_folha_analitica(path), lambda recs: self._pdf_lido(path, recs),
                        "Lendo a Folha Analítica…")

    def _pdf_lido(self, path: str, records: list[dict]) -> None:
        if not records:
            self.lbl_status.setText("")
            QMessageBox.warning(self, "Nenhum lançamento encontrado",
                                "Não consegui reconhecer o layout esperado (Cod/Descrição/N.F./Ref/Valor) neste PDF. "
                                "Verifique se é uma Folha Analítica no formato padrão.")
            return
        self.pdf_records = records
        qtd = sum(1 for r in records if not r["is_base"])
        self.lbl["pdf"].setText(f"{os.path.basename(path)}  ({qtd} eventos, {len(records) - qtd} bases)")
        self.lbl_status.setText("PDF importado. Clique em Comparar com o PDF para gerar o de-para.")

    def importar_razao(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Selecione o Razão (Modelo I)", "", "Planilhas (*.xlsx *.xls *.ods)")
        if path:
            self._ler_razao(path)

    def _ler_razao(self, path: str, manter: str | None = None) -> None:
        pema = self.pemazaweb_path
        self._rodar(lambda: R.ler_razao(path, pema), lambda r: self._razao_lido(path, r, manter), "Lendo o Razão…")

    def _razao_lido(self, path: str, resultado, manter: str | None) -> None:
        por_filial, erros = resultado
        if not por_filial:
            self.lbl_status.setText("")
            detalhe = "\n".join(erros)
            QMessageBox.warning(self, "Nenhum lançamento encontrado",
                                "Não encontrei linhas de lançamento no formato esperado (Razão Modelo I) em nenhuma "
                                "planilha do arquivo." + (f"\n\nDetalhes:\n{detalhe}" if detalhe else ""))
            return
        self.razao_por_filial, self.razao_path = por_filial, path
        filiais = list(por_filial)
        opcoes = filiais + [R.OPCAO_TOTAL] if len(filiais) > 1 else filiais
        self.cmb_filial.blockSignals(True)
        self.cmb_filial.clear()
        self.cmb_filial.addItems(opcoes)
        self.cmb_filial.setCurrentText(manter if manter in opcoes else opcoes[-1])   # várias: TOTAL por padrão
        self.cmb_filial.blockSignals(False)
        self.lbl_filial.setVisible(len(filiais) > 1)
        self.cmb_filial.setVisible(len(filiais) > 1)
        self._aplicar_filial()

    def _aplicar_filial(self, *_) -> None:
        if not self.razao_por_filial:
            return
        sel = self.cmb_filial.currentText()
        df_r = R.razao_da_filial(self.razao_por_filial, sel)
        if df_r is None:
            return
        self.df_razao = df_r
        desc = f"TOTAL — {len(self.razao_por_filial)} filial(is)" if sel.startswith("TOTAL") else f"Filial: {sel}"
        self.lbl["razao"].setText(f"{os.path.basename(self.razao_path)} — {desc}  ({len(df_r)} lançamento(s))")
        self.lbl_status.setText("Razão importado. Clique em Comparar 3 vias para gerar o de-para.")
        self._botoes()

    def importar_pemazaweb(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Selecione o arquivo com a aba PemazaWeb", "",
                                              "Arquivos Excel (*.xlsx *.xls)")
        if not path:
            return
        try:
            mapa = R.carregar_mapeamento_pemazaweb(path)
        except Exception as e:                       # noqa: BLE001
            QMessageBox.critical(self, "Erro ao importar PemazaWeb", f"Não foi possível ler o arquivo:\n{e}")
            return
        if not mapa:
            QMessageBox.warning(self, "Aba não encontrada",
                                "Não encontrei a aba 'PemazaWeb' no arquivo selecionado ou ela está vazia.\n"
                                "Verifique o nome da aba e as colunas CONTAS, DÉBITO e CRÉDITO.")
            return
        self.pemazaweb_path = path
        self.lbl["pema"].setText(f"{os.path.basename(path)}  ({len(mapa)} código(s) mapeados)")
        if self.razao_path:                          # aplica o de-para no Razão já carregado
            self._ler_razao(self.razao_path, self.cmb_filial.currentText())
        else:
            self.lbl_status.setText("PemazaWeb importado. Ele será aplicado ao importar o Razão.")

    # ------------------------------------------------------------------ cálculo e comparações
    def calcular(self) -> None:
        if self.df is None:
            QMessageBox.warning(self, "Atenção", "Importe uma base antes de calcular.")
            return
        conta = self._conta()
        if conta is None:
            return
        r = R.resumo_conta(self.df, conta)
        self.ind["conta"].definir(conta if r["encontrada"] else f"{conta} (não encontrada)", ruim=not r["encontrada"])
        self.ind["debito"].definir(R.fmt(r["debito"]))
        self.ind["credito"].definir(R.fmt(r["credito"]))
        self.ind["saldo"].definir(R.fmt(r["saldo"]), ruim=r["saldo"] < 0)

        t = self.tab_lanc
        t.setRowCount(len(r["lancamentos"]))
        for i, l in enumerate(r["lancamentos"]):
            vals = [l["data"], l["debito"], l["credito"], R.fmt(l["valor"]), l["descricao"], l["cod_evento"]]
            for c, v in enumerate(vals):
                t.setItem(i, c, _cell("" if v is None else v, "ignorado", alinhamento=DIREITA if c == 3 else None))
        _ajustar_colunas(t, largura_max=360)

        self.visao = R.visao_por_conta(self.df)
        t = self.tab_contas
        t.setRowCount(len(self.visao))
        alvo = None
        for i, d in enumerate(self.visao):
            saldo = d["Saldo (Débito - Crédito)"]
            st = "conciliado" if saldo >= 0 else "pendente"
            vals = [d["Conta"], R.fmt(d["Total Débito"]), R.fmt(d["Total Crédito"]), R.fmt(saldo),
                    d["Qtd. Lançamentos"]]
            for c, v in enumerate(vals):
                t.setItem(i, c, _cell(v, st if c == 3 else "ignorado", negrito=c == 3 or d["Conta"] == conta,
                                      alinhamento=DIREITA if c else None))
            if d["Conta"] == conta:
                alvo = i
        _ajustar_colunas(t)
        if alvo is not None:
            t.selectRow(alvo)
            t.scrollToItem(t.item(alvo, 0))
        n = len(r["lancamentos"])
        self.abas.setTabText(1, f"Lançamentos da conta ({n})")
        self.lbl_status.setText(f"Cálculo realizado para a conta {conta} — {n} lançamento(s) encontrado(s)."
                                if r["encontrada"] else
                                f"Atenção: a conta '{conta}' não foi encontrada na base importada.")
        self._botoes()

    def _analisar_conta_da_linha(self, indice) -> None:
        it = self.tab_contas.item(indice.row(), 0)
        if it:
            self.conta.setText(it.text())
            self.calcular()
            self.abas.setCurrentIndex(1)

    def comparar_pdf(self) -> None:
        if self.df is None or not self.pdf_records:
            return
        try:
            self.divergencias = R.comparar_pdf(self.df, self.pdf_records)
        except R.SemCodEvento as e:
            QMessageBox.critical(self, "Coluna não encontrada", str(e))
            return
        t = self.tab_div
        t.setRowCount(len(self.divergencias))
        for i, d in enumerate(self.divergencias):
            st = _cor_status(d["Status"])
            vals = [d["Cód. Evento"], d["Descrição"], d["Conta Débito"] or "—", d["Conta Crédito"] or "—",
                    _v(d["Valor na Base"]), _v(d["Valor no PDF"]), R.fmt(d["Diferença"]), d["Status"]]
            for c, v in enumerate(vals):
                t.setItem(i, c, _cell(v, st if c == 7 else "ignorado", negrito=c == 7,
                                      alinhamento=DIREITA if c in (4, 5, 6) else None))
        _ajustar_colunas(t, largura_max=300)
        cont = {s: sum(1 for d in self.divergencias if d["Status"] == s)
                for s in ("OK", "DIVERGENTE", "SÓ NA BASE (XLSX)", "SÓ NO PDF")}
        self.abas.setTabText(2, f"Divergências × PDF ({cont['DIVERGENTE'] + cont['SÓ NA BASE (XLSX)'] + cont['SÓ NO PDF']})")
        self.abas.setCurrentIndex(2)
        self.lbl_status.setText(f"Comparação concluída — {cont['OK']} OK · {cont['DIVERGENTE']} divergente(s) · "
                                f"{cont['SÓ NA BASE (XLSX)']} só na base · {cont['SÓ NO PDF']} só no PDF.")

    def comparar_tres_vias(self) -> None:
        if self.df is None or not self.pdf_records or self.df_razao is None:
            return
        conta = self._conta()
        if conta is None:
            return
        try:
            self.tres_vias = R.comparar_tres_vias(self.df, self.pdf_records, self.df_razao, conta,
                                                  self.pemazaweb_path)
        except R.SemCodEvento as e:
            QMessageBox.critical(self, "Coluna não encontrada", str(e))
            return
        t = self.tab_3v
        t.setRowCount(len(self.tres_vias))
        for i, d in enumerate(self.tres_vias):
            st = _cor_status(d["Status"])
            seq = d.get("Seq. Razão")
            vals = [d["Cód. Evento"], d["Descrição"], d["Lado"], _v(d["Valor Base"]), _v(d["Valor PDF"]),
                    _v(d["Valor Razão"]), d["Histórico (Razão)"] or "—", d.get("Cód. Conta Partida") or "—",
                    d.get("Rubrica PemazaWeb") or "—", seq if seq is not None else "—", d["Status"]]
            for c, v in enumerate(vals):
                it = _cell(v, st if c == 10 else "ignorado", negrito=c == 10,
                           alinhamento=DIREITA if c in (3, 4, 5) else None)
                if c == 10 and d.get("Método Match"):
                    it.setToolTip(f"Casado pelo razão por: {d['Método Match']}")
                t.setItem(i, c, it)
        _ajustar_colunas(t, largura_max=300)
        n_ok = sum(1 for d in self.tres_vias if d["Status"] == "OK")
        n_div = sum(1 for d in self.tres_vias if d["Status"] == "DIVERGENTE")
        n_par = len(self.tres_vias) - n_ok - n_div
        self.abas.setTabText(3, f"Comparação 3 vias ({n_div + n_par})")
        self.abas.setCurrentIndex(3)
        self.lbl_status.setText(f"Comparação 3 vias concluída para a conta {conta} — {n_ok} OK · {n_div} "
                                f"divergente(s) · {n_par} parcial(is)/só em uma fonte.")

    # ------------------------------------------------------------------ exportações
    def exportar_txt(self) -> None:
        if self.df is None:
            return
        path, _ = QFileDialog.getSaveFileName(self, "Salvar TXT da Folha", "FOLHA.txt", "Arquivo de texto (*.txt)")
        if not path:
            return
        try:
            n = R.gravar_txt_folha(self.df, path)
        except Exception as e:                       # noqa: BLE001
            QMessageBox.critical(self, "Erro ao exportar TXT", str(e))
            return
        self.lbl_status.setText(f"TXT exportado com sucesso — {n} linha(s).")
        QMessageBox.information(self, "Exportado", f"Arquivo TXT salvo em:\n{path}\n\n{n} linha(s) gerada(s).")

    def exportar_excel(self) -> None:
        if not self.visao:
            QMessageBox.warning(self, "Atenção", "Calcule a análise antes de exportar.")
            return
        path, _ = QFileDialog.getSaveFileName(self, "Salvar visão por conta", "visao_por_conta.xlsx",
                                              "Arquivo Excel (*.xlsx)")
        if not path:
            return
        try:
            R.exportar_excel(path, self.visao, self.divergencias, self.tres_vias)
        except Exception as e:                       # noqa: BLE001
            QMessageBox.critical(self, "Erro ao exportar", f"{e}\n\nSe o arquivo estiver aberto no Excel, feche-o.")
            return
        QMessageBox.information(self, "Exportado", f"Arquivo salvo em:\n{path}")
