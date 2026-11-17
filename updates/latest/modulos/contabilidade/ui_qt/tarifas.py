"""
ui_qt/tarifas.py — Robô de Busca em PyQt6, no padrão das telas do Prisma.

Regras: tarifas_regras.py (as mesmas da tela antiga). Varre uma pasta (com subpastas), lê os Excel, acha
Data/Histórico/Valor pelo cabeçalho e exporta para CSV as linhas cujo Histórico atende aos termos de busca.
A tela mostra, enquanto varre, cada arquivo lido (linhas, sem cabeçalho, erro) e, no fim, as linhas
encontradas. Termos, modo e pastas ficam salvos para a próxima vez (mesma configuração da tela antiga).
"""
from __future__ import annotations

import os

from PyQt6.QtCore import Qt, QTimer, pyqtSignal
from PyQt6.QtWidgets import (
    QComboBox, QFileDialog, QGroupBox, QHBoxLayout, QLineEdit, QListWidget, QMessageBox, QProgressBar,
    QTabWidget, QVBoxLayout, QWidget,
)

import tarifas_regras as regras
from compartilhado.conciliacao.tela_base import SeletorArquivo
from compartilhado.conciliacao.tela_comum import _ajustar_colunas, _btn, _cell, _label_secao, _tabela
from ui_qt.comum import DIREITA, Indicador, Tarefa, abrir_no_windows, cabecalho, rotulo, texto_mudo

COR_SITUACAO = {"ok": "conciliado", "sem_cabecalho": "parcial", "erro": "pendente"}
ROTULO_SITUACAO = {"ok": "Lido", "sem_cabecalho": "Sem cabeçalho reconhecido", "erro": "Erro"}


class SeletorPasta(SeletorArquivo):
    def _selecionar(self):
        p = QFileDialog.getExistingDirectory(self, "Pasta com os arquivos Excel", self.texto())
        if p:
            self._campo.setText(p)


class SeletorSaida(SeletorArquivo):
    def _selecionar(self):
        p, _ = QFileDialog.getSaveFileName(self, "Salvar CSV como", self.texto() or "tarifas.csv", "CSV (*.csv)")
        if p:
            self._campo.setText(p)


class TelaRoboBusca(QWidget):
    voltar = pyqtSignal()
    _arquivo_lido = pyqtSignal(str, int, str, str)     # vindo da varredura (outra thread)
    _avanco = pyqtSignal(int, int)

    def __init__(self, parent=None):
        super().__init__(parent)
        self._tarefa: Tarefa | None = None
        self._parar = False
        self._saida = ""
        self._cont = {"arquivos": 0, "linhas": 0, "sem": 0, "erros": 0}
        self._arquivo_lido.connect(self._ao_arquivo)
        self._avanco.connect(self._ao_avanco)
        self._montar()
        self._carregar_cfg()

    # ── layout ──
    def _montar(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(10)
        raiz.addLayout(cabecalho("Robô de Busca", "Varre uma pasta de Excel e exporta para CSV Data, Histórico e Valor "
                                 "das linhas que atendem à busca", self.voltar.emit))

        topo = QHBoxLayout()
        topo.setSpacing(10)
        busca = QGroupBox("Busca no Histórico")
        bl = QVBoxLayout(busca)
        bl.setContentsMargins(14, 16, 14, 12)
        bl.setSpacing(6)
        m = QHBoxLayout()
        m.addWidget(rotulo("Modo"))
        self.cb_modo = QComboBox()
        self.cb_modo.addItems(list(regras.MODOS))
        m.addWidget(self.cb_modo)
        m.addStretch(1)
        bl.addLayout(m)
        self.lista = QListWidget()
        self.lista.setMaximumHeight(130)
        self.lista.setToolTip("Termos de busca — selecione e use Remover (ou a tecla Delete)")
        bl.addWidget(self.lista)
        add = QHBoxLayout()
        self.novo = QLineEdit()
        self.novo.setPlaceholderText("Novo termo (Enter para adicionar)")
        self.novo.setFixedHeight(34)
        self.novo.returnPressed.connect(self.adicionar)
        add.addWidget(self.novo, 1)
        for txt, fn in (("Adicionar", self.adicionar), ("Remover", self.remover), ("Restaurar padrão", self.restaurar)):
            b = _btn(txt)
            b.setObjectName("btn_secundario")
            b.clicked.connect(fn)
            add.addWidget(b)
        bl.addLayout(add)
        topo.addWidget(busca, 1)

        arqs = QGroupBox("Pastas")
        al = QVBoxLayout(arqs)
        al.setContentsMargins(14, 16, 14, 12)
        al.setSpacing(6)
        self.pasta = SeletorPasta("Origem")
        self.pasta._campo.setPlaceholderText("Pasta com os Excel (as subpastas também são lidas)")
        self.saida = SeletorSaida("Salvar CSV em")
        self.saida._campo.setPlaceholderText("Vazio = tarifas_<data e hora>.csv dentro da pasta de origem")
        for s in (self.pasta, self.saida):
            s._campo.textChanged.connect(self._atualizar_botoes)
            al.addWidget(s)
        al.addStretch(1)
        ac = QHBoxLayout()
        self.barra = QProgressBar()
        self.barra.setTextVisible(True)
        self.barra.setFormat("%v de %m arquivo(s)")
        self.barra.setFixedHeight(22)
        self.barra.hide()
        ac.addWidget(self.barra, 1)
        ac.addStretch(0)                     # com a barra escondida, os botões ficam à direita sem esticar
        sp = self.barra.sizePolicy()
        sp.setRetainSizeWhenHidden(True)
        self.barra.setSizePolicy(sp)
        self.btn_parar = _btn("Parar", largura=90)
        self.btn_parar.setObjectName("btn_secundario")
        self.btn_parar.clicked.connect(self.parar)
        self.btn_parar.hide()
        self.btn_extrair = _btn("Extrair", largura=120)
        self.btn_extrair.clicked.connect(self.extrair)
        ac.addWidget(self.btn_parar)
        ac.addWidget(self.btn_extrair)
        al.addLayout(ac)
        topo.addWidget(arqs, 1)
        raiz.addLayout(topo)

        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {"arquivos": Indicador("Arquivos lidos"), "linhas": Indicador("Linhas exportadas"),
                    "sem": Indicador("Sem cabeçalho", "Excel em que Data/Histórico/Valor não foram reconhecidos"),
                    "erros": Indicador("Com erro", "Arquivos que não puderam ser abertos")}
        for w in self.ind.values():
            kp.addWidget(w, 1)
        raiz.addLayout(kp)

        res = QHBoxLayout()
        res.addWidget(_label_secao("Resultado"))
        self.lbl_status = texto_mudo("Escolha a pasta de origem e clique em Extrair.")
        res.addWidget(self.lbl_status, 1)
        self.btn_pendencias = _btn("Ver pendências", largura=130)
        self.btn_pasta = _btn("Abrir pasta", largura=110)
        self.btn_abrir = _btn("Abrir CSV", largura=110)
        self.btn_pendencias.clicked.connect(lambda: abrir_no_windows(self, regras.caminho_pendencias(self._saida), "Robô de Busca"))
        self.btn_pasta.clicked.connect(lambda: abrir_no_windows(self, os.path.dirname(self._saida), "Robô de Busca"))
        self.btn_abrir.clicked.connect(lambda: abrir_no_windows(self, self._saida, "Robô de Busca"))
        for b in (self.btn_pendencias, self.btn_pasta, self.btn_abrir):
            b.setObjectName("btn_secundario")
            b.hide()
            res.addWidget(b)
        raiz.addLayout(res)

        self.abas = QTabWidget()
        self.tab_arquivos = _tabela(["Arquivo", "Linhas", "Situação", "Detalhe"])
        self.tab_linhas = _tabela(["Data", "Histórico", "Valor", "Arquivo", "Aba"])
        self.abas.addTab(self.tab_arquivos, "Arquivos")
        self.abas.addTab(self.tab_linhas, "Linhas encontradas")
        raiz.addWidget(self.abas, 1)
        self._atualizar_botoes()

    # ── configuração salva ──
    def _carregar_cfg(self) -> None:
        cfg = regras.carregar_cfg()
        self.lista.clear()
        self.lista.addItems(cfg["termos"])
        self.cb_modo.setCurrentText(cfg.get("modo", "Começa com"))
        self.pasta._campo.setText(cfg.get("pasta", ""))
        self.saida._campo.setText(cfg.get("saida", ""))

    def termos(self) -> list[str]:
        return [self.lista.item(i).text() for i in range(self.lista.count())]

    def adicionar(self) -> None:
        t = regras.normalizar_termo(self.novo.text())
        if t and t not in [x.upper() for x in self.termos()]:
            self.lista.addItem(t)
        self.novo.clear()
        self._atualizar_botoes()

    def remover(self) -> None:
        for it in self.lista.selectedItems() or ([self.lista.currentItem()] if self.lista.currentItem() else []):
            self.lista.takeItem(self.lista.row(it))
        self._atualizar_botoes()

    def keyPressEvent(self, ev):
        if ev.key() == Qt.Key.Key_Delete and self.lista.hasFocus():
            self.remover()
        else:
            super().keyPressEvent(ev)

    def restaurar(self) -> None:
        self.lista.clear()
        self.lista.addItems(regras.PREFIXOS_PADRAO)
        self.cb_modo.setCurrentText("Começa com")
        self._atualizar_botoes()

    # ── extração ──
    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def _atualizar_botoes(self, *_):
        pronto = bool(self.termos()) and os.path.isdir(self.pasta.texto())
        self.btn_extrair.setEnabled(pronto and not self.ocupado())
        self.btn_extrair.setToolTip("" if pronto else "Informe ao menos um termo e uma pasta de origem válida")

    def extrair(self) -> None:
        if not self.btn_extrair.isEnabled():
            return
        termos, pasta = self.termos(), self.pasta.texto()
        saida = self.saida.texto() or regras.saida_padrao(pasta)
        self.saida._campo.setText(saida)
        modo = self.cb_modo.currentText()
        regras.salvar_cfg({"termos": termos, "modo": modo, "pasta": pasta, "saida": saida})
        self._saida, self._parar = saida, False
        self._cont = {"arquivos": 0, "linhas": 0, "sem": 0, "erros": 0}
        self._mostrar_contagem()
        self.tab_arquivos.setRowCount(0)
        self.tab_linhas.setRowCount(0)
        self.abas.setCurrentWidget(self.tab_arquivos)
        for b in (self.btn_pendencias, self.btn_pasta, self.btn_abrir):
            b.hide()
        self.barra.setRange(0, 0)
        self.barra.show()
        self.btn_parar.show()
        self.btn_parar.setEnabled(True)
        self.btn_extrair.setText("Extraindo…")
        self.lbl_status.setText(f"Buscando: {modo.lower()} {', '.join(termos)}")

        def trabalho():
            return regras.extrair(pasta, saida, termos, regras.MODOS[modo], lambda m: None,
                                  lambda: self._parar, self._avanco.emit, self._arquivo_lido.emit)

        t = Tarefa(trabalho, self)
        t.pronto.connect(self._concluido)
        t.falhou.connect(self._falhou)
        t.finished.connect(self._fim)
        self._tarefa = t
        t.start()
        self._atualizar_botoes()

    def parar(self) -> None:
        self._parar = True
        self.btn_parar.setEnabled(False)
        self.lbl_status.setText("Parando no próximo arquivo…")

    def _ao_avanco(self, feitos: int, total: int) -> None:
        self.barra.setRange(0, max(total, 1))
        self.barra.setValue(feitos)

    def _ao_arquivo(self, rel: str, qtd: int, situacao: str, erro: str) -> None:
        self._cont["arquivos"] += 1
        self._cont["linhas"] += qtd
        self._cont["sem"] += situacao == "sem_cabecalho"
        self._cont["erros"] += situacao == "erro"
        self._mostrar_contagem()
        t = self.tab_arquivos
        r = t.rowCount()
        t.insertRow(r)
        st = COR_SITUACAO[situacao]
        for c, v in enumerate([rel, str(qtd), ROTULO_SITUACAO[situacao], erro]):
            it = _cell(v, st, negrito=(c == 2), alinhamento=DIREITA if c == 1 else None)
            if c in (0, 3):
                it.setToolTip(v)
            t.setItem(r, c, it)
        if r < 50 or r % 25 == 0:
            _ajustar_colunas(t, largura_max=420)
        t.scrollToBottom()

    def _mostrar_contagem(self) -> None:
        c = self._cont
        self.ind["arquivos"].definir(c["arquivos"])
        self.ind["linhas"].definir(c["linhas"])
        self.ind["sem"].definir(c["sem"], ruim=bool(c["sem"]))
        self.ind["erros"].definir(c["erros"], ruim=bool(c["erros"]))

    def _fim(self) -> None:
        self._tarefa = None
        self.btn_extrair.setText("Extrair")
        self.btn_parar.hide()
        self.barra.hide()
        QTimer.singleShot(0, self._atualizar_botoes)

    def _falhou(self, msg: str) -> None:
        self.lbl_status.setText("Erro na extração.")
        if "Permission denied" in msg or "Errno 13" in msg:
            msg = "Não foi possível gravar o CSV. Ele está aberto no Excel?\n\n" + msg
        QMessageBox.critical(self, "Robô de Busca", msg)

    def _concluido(self, res) -> None:
        total, sem, erros = res
        _ajustar_colunas(self.tab_arquivos, largura_max=420)
        try:
            linhas = regras.ler_csv(self._saida)
        except OSError:
            linhas = []
        t = self.tab_linhas
        t.setRowCount(len(linhas))
        for i, row in enumerate(linhas):
            for c, v in enumerate(row[:5]):
                it = _cell(v, "ignorado", alinhamento=DIREITA if c == 2 else None)
                if c == 1:
                    it.setToolTip(v)
                t.setItem(i, c, it)
        _ajustar_colunas(t, largura_max=420)
        self.abas.setTabText(1, f"Linhas encontradas ({total})" if len(linhas) >= total
                             else f"Linhas encontradas (primeiras {len(linhas)} de {total})")
        if total:
            self.abas.setCurrentWidget(t)
        parou = " (interrompido)" if self._parar else ""
        self.lbl_status.setText(f"{total} linha(s) exportada(s){parou} em {self._saida}"
                                + (f" — {len(sem)} sem cabeçalho e {len(erros)} com erro: veja as pendências."
                                   if sem or erros else ""))
        self.btn_abrir.setVisible(os.path.exists(self._saida))
        self.btn_pasta.setVisible(os.path.exists(self._saida))
        self.btn_pendencias.setVisible(os.path.exists(regras.caminho_pendencias(self._saida)) and bool(sem or erros))
