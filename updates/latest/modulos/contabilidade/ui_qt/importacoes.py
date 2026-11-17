"""
ui_qt/importacoes.py — Leitor de DI (BAP/Padrão) das Importações em PyQt6, no padrão do Prisma.

Regras: importacao_regras.py (as mesmas da tela antiga, core/app.py). O que muda (só apresentação):
    - dados da DI, despesas e produtos ficam numa coluna à esquerda; o resultado, à direita;
    - o resultado ganha indicadores (valor da nota, ICMS, outros, diferença de frete), a tabela de itens
      com o rateio e a prévia da planilha que será exportada, além do texto "Informações-chave";
    - a leitura do PDF roda em segundo plano (a janela não congela);
    - MVA (comum) e a coluna MVA dos produtos ficam bloqueados quando não são usados pelo cálculo
      (MVA comum: só BAP fora de Roraima; MVA por produto: Padrão e BAP Roraima).
"""
from __future__ import annotations

from datetime import datetime

from PyQt6.QtCore import Qt, QTimer, pyqtSignal
from PyQt6.QtWidgets import (QButtonGroup, QFileDialog, QFormLayout, QGroupBox, QHBoxLayout, QLineEdit, QMessageBox,
                             QPlainTextEdit, QPushButton, QScrollArea, QSplitter, QTableWidget, QTableWidgetItem,
                             QTabWidget, QVBoxLayout, QWidget)

import importacao_regras as regras
from compartilhado.conciliacao.tela_base import SeletorArquivo
from compartilhado.conciliacao.tela_comum import _ajustar_colunas, _btn, _cell, _tabela
from ui_qt.comum import DIREITA, Indicador, Tarefa, brl, cabecalho, texto_mudo

COLS_ITENS = [("adicao", "Adição", None), ("produto_codigo", "Produto", None), ("qtde_item", "Qtde", "n"),
              ("mva_percent", "MVA %", "n"), ("peso_kg", "Peso kg", "n"), ("peso_perc", "Peso %", "n"),
              ("fob_item", "FOB", "r"), ("frete_pdf_item", "Frete DI", "r"), ("seguro_item", "Seguro", "r"),
              ("siscomex_item", "Siscomex", "r"), ("base_icms_item", "Base ICMS", "r"), ("icms_item", "ICMS-ST", "r"),
              ("diferenca_frete_item", "Dif. frete", "r"), ("outros_item", "Outros", "r"), ("vtn_item", "VTN", "r"),
              ("preco_unit_rs", "Preço unit.", "r"), ("custo_unit_rs", "Custo unit.", "r")]


def _num(v) -> str:
    return regras.fmt_num(v) if isinstance(v, (int, float)) else "-"


class TelaImportacoes(QWidget):
    voltar = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self._tarefa: Tarefa | None = None
        self._dados: dict | None = None
        self._montar()
        self._regras_mva()

    # ------------------------------------------------------------------ montagem
    def _montar(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(10)
        raiz.addLayout(cabecalho("Importações", "Leitor de DI (BAP/Padrão) — rateio por item e tabela de produtos "
                                 "(INPUT) em XLSX", self.voltar.emit))
        div = QSplitter(Qt.Orientation.Horizontal)
        div.setChildrenCollapsible(False)
        div.addWidget(self._montar_entrada())
        div.addWidget(self._montar_resultado())
        div.setStretchFactor(0, 0)
        div.setStretchFactor(1, 1)
        div.setSizes([540, 820])
        raiz.addWidget(div, 1)

    def _segmentado(self, opcoes, ao_mudar) -> tuple[QHBoxLayout, QButtonGroup]:
        lay = QHBoxLayout()
        lay.setSpacing(6)
        grupo = QButtonGroup(self)
        for i, txt in enumerate(opcoes):
            b = QPushButton(txt)
            b.setObjectName("btn_secundario")
            b.setCheckable(True)
            b.setFixedHeight(32)
            b.setChecked(i == 0)
            grupo.addButton(b)
            lay.addWidget(b)
        lay.addStretch(1)
        grupo.buttonToggled.connect(lambda _b, marcado: marcado and ao_mudar())
        return lay, grupo

    def _montar_entrada(self) -> QWidget:
        conteudo = QWidget()
        col = QVBoxLayout(conteudo)
        col.setContentsMargins(0, 0, 8, 0)
        col.setSpacing(10)

        di = QGroupBox("Declaração de importação")
        f = QFormLayout(di)
        f.setContentsMargins(14, 16, 14, 12)
        f.setVerticalSpacing(6)
        self.data = QLineEdit(datetime.now().strftime("%d/%m/%Y"))
        self.data.setPlaceholderText("dd/mm/aaaa")
        self.di = QLineEdit()
        self.fornecedor = QLineEdit()
        self.exportador = QLineEdit()
        lay_tipo, self.grupo_tipo = self._segmentado(["Padrão", "BAP"], self._regras_mva)
        lay_modelo, self.grupo_modelo = self._segmentado(regras.ESTADOS, self._regras_mva)
        self.arq_pdf = SeletorArquivo("PDF da DI", "PDF (*.pdf)")
        self.arq_pdf._campo.setPlaceholderText("Extrato da DI em PDF")
        self.arq_pdf._campo.textChanged.connect(self._botoes)
        self.arq_invoice = SeletorArquivo("Invoice", "Excel (*.xlsx *.xls);;Todos (*.*)")
        self.arq_invoice._campo.setPlaceholderText("Opcional — colunas Cod. Produto / Peso")
        f.addRow("Data", self.data)
        f.addRow("DI", self.di)
        f.addRow("Fornecedor (cód.)", self.fornecedor)
        f.addRow("Exportador (cód.)", self.exportador)
        f.addRow("Tipo", lay_tipo)
        f.addRow("Modelo (estado)", lay_modelo)
        f.addRow(self.arq_pdf)
        f.addRow(self.arq_invoice)
        col.addWidget(di)

        desp = QGroupBox("Despesas")
        fd = QFormLayout(desp)
        fd.setContentsMargins(14, 16, 14, 12)
        fd.setVerticalSpacing(6)
        self.frete = QLineEdit("0,00")
        self.armazenagem = QLineEdit("0,00")
        self.despachante = QLineEdit("0,00")
        for e in (self.frete, self.armazenagem, self.despachante):
            e.setAlignment(DIREITA)
        fd.addRow("Frete internacional (R$)", self.frete)
        fd.addRow("Armazenagem (R$)", self.armazenagem)
        fd.addRow("Despachante (R$)", self.despachante)
        col.addWidget(desp)

        prod = QGroupBox("Produtos")
        pl = QVBoxLayout(prod)
        pl.setContentsMargins(14, 16, 14, 12)
        pl.setSpacing(6)
        mva = QHBoxLayout()
        self.mva_comum = QLineEdit("0")
        self.mva_comum.setAlignment(DIREITA)
        self.mva_comum.setMaximumWidth(90)
        mva.addWidget(texto_mudo("MVA (comum) %"))
        mva.addWidget(self.mva_comum)
        self.lbl_mva = texto_mudo("")
        mva.addWidget(self.lbl_mva, 1)
        pl.addLayout(mva)
        self.tab_prod = QTableWidget(0, 2)
        self.tab_prod.setHorizontalHeaderLabels(["Código", "MVA (%)"])
        self.tab_prod.horizontalHeader().setStretchLastSection(True)
        self.tab_prod.setColumnWidth(0, 200)
        self.tab_prod.verticalHeader().setDefaultSectionSize(30)
        self.tab_prod.setMinimumHeight(170)
        pl.addWidget(self.tab_prod)
        bp = QHBoxLayout()
        b_add = _btn("+ Linha")
        b_rem = _btn("Remover linha")
        for b in (b_add, b_rem):
            b.setObjectName("btn_secundario")
            bp.addWidget(b)
        bp.addStretch(1)
        b_add.clicked.connect(lambda: self._linhas_produto(self.tab_prod.rowCount() + 1))
        b_rem.clicked.connect(self._remover_produto)
        pl.addLayout(bp)
        pl.addWidget(texto_mudo("Padrão: as linhas aumentam até o nº de produtos (MM/N/POL.) do PDF. "
                                "BAP: os códigos vêm do PDF, um por item de descrição."))
        col.addWidget(prod)
        self._linhas_produto(1)

        acoes = QHBoxLayout()
        self.btn_executar = _btn("Executar", largura=130)
        self.btn_executar.clicked.connect(self.executar)
        self.btn_exportar = _btn("Exportar XLSX", largura=130)
        self.btn_exportar.setObjectName("btn_secundario")
        self.btn_exportar.clicked.connect(self.exportar)
        acoes.addWidget(self.btn_executar)
        acoes.addWidget(self.btn_exportar)
        acoes.addStretch(1)
        col.addLayout(acoes)
        col.addStretch(1)

        rolagem = QScrollArea()
        rolagem.setWidgetResizable(True)
        rolagem.setFrameShape(QScrollArea.Shape.NoFrame)
        rolagem.setWidget(conteudo)
        rolagem.setMinimumWidth(500)
        self._botoes()
        return rolagem

    def _montar_resultado(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(8, 0, 0, 0)
        lay.setSpacing(10)
        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {"nota": Indicador("Valor total da nota", grande=True),
                    "icms": Indicador("ICMS pago (ST)"),
                    "outros": Indicador("Outros", "PIS + COFINS + Siscomex + Inmetro + armazenagem + despachante + "
                                                  "FTI + transporte"),
                    "dif": Indicador("Diferença de frete", "Frete internacional informado − frete+acréscimo da DI"),
                    "itens": Indicador("Itens")}
        for k, i in self.ind.items():
            kp.addWidget(i, 2 if k == "nota" else 1)
        lay.addLayout(kp)
        self.lbl_status = texto_mudo("Selecione o PDF da DI, informe DI, fornecedor, exportador e modelo e clique em "
                                     "Executar. Depois, Exportar XLSX.")
        lay.addWidget(self.lbl_status)
        self.abas = QTabWidget()
        self.tab_itens = _tabela([t for _, t, _ in COLS_ITENS])
        self.tab_export = _tabela(regras.COLUNAS_EXPORTACAO)
        self.txt = QPlainTextEdit()
        self.txt.setReadOnly(True)
        self.abas.addTab(self.tab_itens, "Itens e rateio")
        self.abas.addTab(self.tab_export, "Tabela de produtos (exportação)")
        self.abas.addTab(self.txt, "Informações-chave")
        lay.addWidget(self.abas, 1)
        return w

    # ------------------------------------------------------------------ produtos / tipo / modelo
    def tipo(self) -> str:
        return self.grupo_tipo.checkedButton().text()

    def modelo(self) -> str:
        return self.grupo_modelo.checkedButton().text()

    def _linhas_produto(self, n: int) -> None:
        while self.tab_prod.rowCount() < n:
            r = self.tab_prod.rowCount()
            self.tab_prod.insertRow(r)
            self.tab_prod.setItem(r, 0, QTableWidgetItem(""))
            self.tab_prod.setItem(r, 1, QTableWidgetItem(""))
        self._regras_mva()

    def _remover_produto(self) -> None:
        if self.tab_prod.rowCount() <= 1:
            return
        r = self.tab_prod.currentRow()
        self.tab_prod.removeRow(r if r >= 0 else self.tab_prod.rowCount() - 1)

    def produtos(self) -> list[dict]:
        def txt(r, c):
            it = self.tab_prod.item(r, c)
            return it.text() if it else ""
        return [{"codigo": txt(r, 0), "mva": txt(r, 1)} for r in range(self.tab_prod.rowCount())]

    def _regras_mva(self) -> None:
        """BAP fora de Roraima: MVA comum para todos (MVA por produto bloqueado); senão, MVA por produto."""
        comum = self.tipo() == "BAP" and self.modelo() != "Roraima"
        self.mva_comum.setEnabled(comum)
        self.lbl_mva.setText("usado em todos os produtos" if comum else "usado só no BAP fora de Roraima")
        for r in range(self.tab_prod.rowCount()):
            it = self.tab_prod.item(r, 1)
            if it is None:
                continue
            flags = it.flags()
            if comum:
                it.setFlags(flags & ~Qt.ItemFlag.ItemIsEditable & ~Qt.ItemFlag.ItemIsEnabled)
            else:
                it.setFlags(flags | Qt.ItemFlag.ItemIsEditable | Qt.ItemFlag.ItemIsEnabled)
        self.tab_prod.viewport().update()

    # ------------------------------------------------------------------ execução
    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def _botoes(self, *_) -> None:
        self.btn_executar.setEnabled(not self.ocupado())
        self.btn_exportar.setEnabled(self._dados is not None and not self.ocupado())

    def entrada(self) -> dict:
        return {"data": self.data.text(), "di": self.di.text(), "tipo": self.tipo(), "modelo_estado": self.modelo(),
                "pdf_path": self.arq_pdf.texto(), "invoice_path": self.arq_invoice.texto(),
                "produtos": self.produtos(), "frete_internacional": self.frete.text(),
                "armazenagem": self.armazenagem.text(), "despachante": self.despachante.text(),
                "fornecedor_codigo": self.fornecedor.text(), "exportador_codigo": self.exportador.text(),
                "mva_comum": self.mva_comum.text()}

    def executar(self) -> None:
        if self.ocupado():
            return
        if self.arq_pdf.texto() and not regras.PDF_OK:
            QMessageBox.warning(self, "Importações", "A biblioteca de leitura de PDF (pypdf) não está instalada: "
                                                     "o PDF não será lido.")
        entrada = self.entrada()
        self.btn_executar.setText("Lendo a DI…")
        self.lbl_status.setText("Lendo o PDF e calculando o rateio…")
        t = Tarefa(lambda: regras.calcular(entrada), self)
        t.pronto.connect(self._pronto)
        t.falhou.connect(lambda msg: QMessageBox.critical(self, "Importações", msg))
        t.finished.connect(self._fim)
        self._tarefa = t
        t.start()
        self._botoes()

    def _fim(self) -> None:
        self.btn_executar.setText("Executar")
        self._tarefa = None
        QTimer.singleShot(0, self._botoes)

    def _pronto(self, r) -> None:
        dados, tela = r
        if tela["linhas_minimas"]:
            self._linhas_produto(tela["linhas_minimas"])
        if tela["codigos"]:
            self._linhas_produto(len(tela["codigos"]))
            for i, cod in enumerate(tela["codigos"]):
                self.tab_prod.item(i, 0).setText(cod)
        for aviso in tela["avisos"]:
            QMessageBox.warning(self, "Invoice", aviso)
        if tela["erro"]:
            QMessageBox.critical(self, "Erro ao ler PDF", tela["erro"])
        self._dados = dados
        self._mostrar(dados)

    def _mostrar(self, d: dict) -> None:
        itens = d.get("itens_detalhe") or []
        self.ind["nota"].definir(brl(d.get("valor_total_nota")))
        self.ind["icms"].definir(brl(d.get("icms_pago")))
        self.ind["outros"].definir(brl(d.get("outros")))
        dif = d.get("diferenca_frete")
        self.ind["dif"].definir(brl(dif), ruim=isinstance(dif, float) and dif < 0)
        self.ind["itens"].definir(len(itens))

        t = self.tab_itens
        t.setRowCount(len(itens))
        for i, it in enumerate(itens):
            for c, (k, _, tipo) in enumerate(COLS_ITENS):
                v = it.get(k)
                if tipo == "r":
                    t.setItem(i, c, _cell(brl(v), "ignorado", alinhamento=DIREITA))
                elif tipo == "n":
                    t.setItem(i, c, _cell(_num(v), "ignorado", alinhamento=DIREITA))
                else:
                    t.setItem(i, c, _cell("" if v is None else v, "ignorado"))
        _ajustar_colunas(t, largura_max=180)
        self._previa_exportacao()

        self.txt.setPlainText("\n".join(regras.resumo(d, self.mva_comum.text(), self.arq_invoice.texto())))
        partes = [f"Rateio por {d.get('criterio_rateio', '—')}"] if itens else ["Nenhum item calculado — confira o PDF"]
        if d.get("invoice_usada"):
            nao = d.get("invoice_nao_encontrados") or []
            partes.append("invoice aplicada" + (f" (sem peso na invoice: {', '.join(nao)})" if nao else ""))
        elif self.arq_invoice.texto():
            partes.append("invoice sem produto cruzado — peso proporcional")
        if d.get("taxa_usd"):
            partes.append(f"US$ {_num(d.get('taxa_usd'))} em {d.get('taxa_usd_data', '-')}")
        self.lbl_status.setText("  ·  ".join(partes))
        self.abas.setCurrentIndex(0 if itens else 2)

    def _previa_exportacao(self) -> None:
        if self._dados is None:
            return
        linhas = regras.linhas_exportacao(self._dados, self.mva_comum.text())
        t = self.tab_export
        t.setRowCount(len(linhas))
        for i, row in enumerate(linhas):
            for c, v in enumerate(row):
                t.setItem(i, c, _cell(v, "ignorado", alinhamento=DIREITA if c in (3, 4, 5, 6, 7) else None))
        _ajustar_colunas(t, largura_max=200)

    def exportar(self) -> None:
        if self._dados is None:
            QMessageBox.information(self, "Sem conteúdo", "Execute a leitura antes de exportar.")
            return
        linhas = regras.linhas_exportacao(self._dados, self.mva_comum.text())    # MVA comum da hora de exportar
        csv = not regras.PANDAS_OK
        caminho, _ = QFileDialog.getSaveFileName(self, "Salvar como", regras.nome_exportacao(csv),
                                                 "CSV (*.csv)" if csv else "Planilha Excel (*.xlsx)")
        if not caminho:
            return
        try:
            regras.gravar_exportacao(linhas, caminho)
        except Exception as e:                       # noqa: BLE001 — a mensagem vai para o usuário
            QMessageBox.critical(self, "Erro ao exportar", "Erro ao gerar o arquivo. Se ele estiver aberto no Excel, "
                                                           f"feche-o e tente de novo.\n\n{e}")
            return
        self._previa_exportacao()
        QMessageBox.information(self, "Exportação concluída", f"Arquivo salvo em:\n{caminho}")
