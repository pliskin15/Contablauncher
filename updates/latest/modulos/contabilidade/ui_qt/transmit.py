"""
ui_qt/transmit.py — Conversor NF-e (Banco Geral → Modelo ICMS Unificado) em PyQt6, no padrão do Prisma.

Regras: transmit_regras.py (as mesmas da tela antiga). A tela passa a mostrar, depois de converter, os
números (linhas, colunas, CSTs), os CNPJs de destino sem UF na tabela e uma prévia das primeiras linhas do
modelo gerado, além dos botões para abrir a planilha ou a pasta.
"""
from __future__ import annotations

import os

from PyQt6.QtCore import QTimer, pyqtSignal
from PyQt6.QtWidgets import QFileDialog, QGroupBox, QHBoxLayout, QListWidget, QMessageBox, QTabWidget, QVBoxLayout, QWidget

import transmit_regras as regras
from compartilhado.conciliacao.tela_base import SeletorArquivo
from compartilhado.conciliacao.tela_comum import _ajustar_colunas, _btn, _cell, _tabela
from ui_qt.comum import Indicador, Tarefa, abrir_no_windows, cabecalho, texto_mudo

EXCEL = "Excel (*.xlsx *.xlsm);;Todos (*.*)"
PREVIA = ["Num NF", "Série NF", "Data Emissão", "CNPJ Dest", "UF Destinatário", "CFOP", "Descrição Prod",
          "Vlr Total Item", "CST ICMS", "Vlr BC ICMS", "Alíquota ICMS", "Vlr ICMS"]


class SeletorSaida(SeletorArquivo):
    def _selecionar(self):
        p, _ = QFileDialog.getSaveFileName(self, "Salvar modelo", self.texto() or "modelo.xlsx", "Excel (*.xlsx)")
        if p:
            self._campo.setText(p)


class TelaConversor(QWidget):
    voltar = pyqtSignal()
    _log = pyqtSignal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self._tarefa: Tarefa | None = None
        self._log.connect(self._ao_log)
        self._montar()
        padrao = regras._achar_tabela_cnpj()
        if padrao:
            self.arq_cnpj._campo.setText(padrao)
            self.lbl_cnpj.setText("Tabela de CNPJ padrão do sistema carregada.")

    def _montar(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(10)
        raiz.addLayout(cabecalho("Conversor NF-e", "Banco Geral → Modelo ICMS Unificado (campos de ICMS pelo grupo de "
                                 "CST de cada linha)", self.voltar.emit))
        grp = QGroupBox("Arquivos")
        gl = QVBoxLayout(grp)
        gl.setContentsMargins(14, 16, 14, 12)
        gl.setSpacing(6)
        self.arq_entrada = SeletorArquivo("Banco geral", EXCEL)
        self.arq_entrada._campo.setPlaceholderText("Excel exportado do banco geral de NF-e")
        self.arq_entrada._campo.textChanged.connect(self._entrada_mudou)
        self.arq_cnpj = SeletorArquivo("Tabela de CNPJ", EXCEL)
        self.arq_cnpj._campo.setPlaceholderText("Opcional — sem ela, UF Destinatário fica vazio")
        self.arq_saida = SeletorSaida("Salvar em")
        self.arq_saida._campo.setPlaceholderText("Sugerido ao escolher o banco geral: <nome>_modelo.xlsx")
        for a in (self.arq_entrada, self.arq_cnpj, self.arq_saida):
            a._campo.textChanged.connect(self._atualizar_botoes)
            gl.addWidget(a)
        ac = QHBoxLayout()
        self.lbl_cnpj = texto_mudo("")
        ac.addWidget(self.lbl_cnpj, 1)
        self.btn_pasta = _btn("Abrir pasta", largura=110)
        self.btn_abrir = _btn("Abrir planilha", largura=120)
        self.btn_pasta.clicked.connect(lambda: abrir_no_windows(self, os.path.dirname(self.arq_saida.texto()), "Conversor"))
        self.btn_abrir.clicked.connect(lambda: abrir_no_windows(self, self.arq_saida.texto(), "Conversor"))
        for b in (self.btn_pasta, self.btn_abrir):
            b.setObjectName("btn_secundario")
            b.hide()
            ac.addWidget(b)
        self.btn_converter = _btn("Converter", largura=130)
        self.btn_converter.clicked.connect(self.converter)
        ac.addWidget(self.btn_converter)
        gl.addLayout(ac)
        raiz.addWidget(grp)

        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {"linhas": Indicador("Linhas"), "colunas": Indicador("Colunas originais"),
                    "csts": Indicador("CSTs detectados"), "sem_uf": Indicador("CNPJs sem UF", "CNPJ de destino que "
                                                                               "não está na tabela de CNPJ")}
        for w in self.ind.values():
            kp.addWidget(w, 1)
        raiz.addLayout(kp)
        self.lbl_status = texto_mudo("Escolha o banco geral e clique em Converter.")
        raiz.addWidget(self.lbl_status)

        self.abas = QTabWidget()
        self.tab_previa = _tabela(PREVIA)
        self.lst_sem_uf = QListWidget()
        self.lst_log = QListWidget()
        self.abas.addTab(self.tab_previa, "Prévia do modelo")
        self.abas.addTab(self.lst_sem_uf, "CNPJs sem UF")
        self.abas.addTab(self.lst_log, "Registro")
        raiz.addWidget(self.abas, 1)
        self._atualizar_botoes()

    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def _entrada_mudou(self, txt: str) -> None:
        if txt.strip():
            self.arq_saida._campo.setText(regras.saida_sugerida(txt.strip()))

    def _atualizar_botoes(self, *_):
        pronto = bool(self.arq_entrada.texto() and self.arq_saida.texto())
        self.btn_converter.setEnabled(pronto and not self.ocupado())
        self.btn_converter.setToolTip("" if pronto else "Escolha o banco geral (e onde salvar)")

    def _ao_log(self, msg: str) -> None:
        self.lst_log.addItem(msg)
        self.lst_log.scrollToBottom()
        self.lbl_status.setText(msg)

    def converter(self) -> None:
        if not self.btn_converter.isEnabled():
            return
        ent, sai, cnpj = self.arq_entrada.texto(), self.arq_saida.texto(), self.arq_cnpj.texto() or None
        if os.path.abspath(ent) == os.path.abspath(sai):
            QMessageBox.warning(self, "Conversor", "Escolha um arquivo de saída diferente do banco geral.")
            return
        self.lst_log.clear()
        self.lst_sem_uf.clear()
        self.tab_previa.setRowCount(0)
        for b in (self.btn_abrir, self.btn_pasta):
            b.hide()
        self.btn_converter.setText("Convertendo…")
        t = Tarefa(lambda: regras.converter(ent, sai, cnpj, self._log.emit), self)
        t.pronto.connect(self._pronto)
        t.falhou.connect(self._falhou)
        t.finished.connect(self._fim)
        self._tarefa = t
        t.start()
        self._atualizar_botoes()

    def _fim(self) -> None:
        self.btn_converter.setText("Converter")
        self._tarefa = None
        QTimer.singleShot(0, self._atualizar_botoes)

    def _falhou(self, msg: str) -> None:
        self._ao_log(f"ERRO: {msg}")
        if "Permission denied" in msg or "Errno 13" in msg:
            msg = "Não foi possível gravar a planilha. Ela está aberta no Excel?\n\n" + msg
        QMessageBox.critical(self, "Conversor", msg)

    def _pronto(self, r: dict) -> None:
        self.ind["linhas"].definir(f"{r['linhas']:,}".replace(",", "."))
        self.ind["colunas"].definir(r["colunas"])
        self.ind["csts"].definir(len(r["csts"]))
        sem = r["sem_uf"]
        self.ind["sem_uf"].definir(len(sem) if r["com_tabela"] else "—", ruim=bool(sem))
        self.lst_sem_uf.addItems(sem if sem else ["Nenhum." if r["com_tabela"] else
                                                  "Sem tabela de CNPJ: UF Destinatário ficou vazio."])
        self.abas.setTabText(1, f"CNPJs sem UF ({len(sem)})" if sem else "CNPJs sem UF")
        df = r["previa"]
        t = self.tab_previa
        t.setRowCount(len(df))
        for i, row in enumerate(df.to_dict("records")):
            for c, col in enumerate(PREVIA):
                v = row.get(col)
                txt = "" if v is None or (isinstance(v, float) and v != v) else str(v)
                t.setItem(i, c, _cell(txt, "ignorado"))
        _ajustar_colunas(t, largura_max=280)
        self.abas.setTabText(0, f"Prévia do modelo (primeiras {len(df)} linhas)" if r["linhas"] > len(df)
                             else "Prévia do modelo")
        self.abas.setCurrentIndex(1 if sem else 0)
        self.btn_abrir.show()
        self.btn_pasta.show()
        self.lbl_status.setText(f"Conversão concluída — {r['saida']}  ·  CSTs: {', '.join(r['csts']) or 'nenhum'}")
