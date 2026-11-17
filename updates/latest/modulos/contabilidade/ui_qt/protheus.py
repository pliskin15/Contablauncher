"""
ui_qt/protheus.py — Gerador TXT de lançamentos contábeis para o Protheus, em PyQt6 no padrão do Prisma.

Regras: protheus/txt_layout.py (layout, validação) e protheus/lote.py (rascunho, ler/gravar TXT), as mesmas
da tela antiga (protheus/painel.py); a planilha de lançamentos em massa é protheus/excel_massa.py.

O que muda em relação à tela antiga (só apresentação):
    - o formulário é organizado em colunas Débito × Crédito, e os campos que o LP escolhido manda deixar
      vazios aparecem bloqueados com a explicação no próprio campo;
    - número de lançamentos e total ficam em indicadores no topo, junto do botão Gerar TXT;
    - Editar/Duplicar/Excluir só ficam ativos com linhas selecionadas.
"""
from __future__ import annotations

from datetime import datetime
from decimal import Decimal
from pathlib import Path

from PyQt6.QtCore import Qt, QTimer, pyqtSignal
from PyQt6.QtGui import QKeySequence, QShortcut
from PyQt6.QtWidgets import (QAbstractItemView, QButtonGroup, QFileDialog, QGridLayout, QGroupBox, QHBoxLayout,
                             QLabel, QLineEdit, QMessageBox, QPushButton, QVBoxLayout, QWidget)

from compartilhado.conciliacao.tela_comum import _ajustar_colunas, _btn, _cell, _tabela
from protheus import excel_massa, lote
from protheus.txt_layout import (CAMPOS, CONTA_VAZIA, FILIAL_VAZIA, ITEM_VAZIO, LIMPAR_APOS_ADD, LPS, TAM, fmt_brl,
                                 ultimo_dia_mes_anterior, validar)
from ui_qt.comum import DIREITA, Indicador, abrir_no_windows, cabecalho, texto_mudo

ROTULOS = {k: r for k, r, _ in CAMPOS}
COLUNAS = [("n", "#"), ("lp", "LP"), ("data", "Data"), ("conta_deb", "Déb"), ("conta_cred", "Créd"),
           ("valor", "Valor"), ("historico", "Histórico"), ("filial_deb", "Fil Déb"), ("filial_cred", "Fil Créd"),
           ("cc_deb", "CC Déb"), ("cc_cred", "CC Créd"), ("item_deb", "Item Déb"), ("item_cred", "Item Créd")]
DICA_LP = {"101": "Contas e filiais dos dois lados obrigatórias",
           "102": "Conta, filial e item de CRÉDITO ficam vazios",
           "103": "Conta, filial e item de DÉBITO ficam vazios"}
TXT = "Arquivo texto (*.txt);;Todos (*.*)"
TXT_ADICIONAR = "Adicionar (Enter)"


class TelaGeradorTXT(QWidget):
    voltar = pyqtSignal()

    def __init__(self, rascunho: Path | None = None, parent=None):
        super().__init__(parent)
        self.rascunho = rascunho or lote.caminho_rascunho()
        self.lancamentos: list[dict] = []
        self.editando: int | None = None
        self.campos: dict[str, QLineEdit] = {}
        self._carregando = False
        self._timer_rascunho = QTimer(self, singleShot=True, interval=600)
        self._timer_rascunho.timeout.connect(self._salvar_rascunho)
        self._montar()
        self._carregar_rascunho()
        if not self.campos["data"].text():
            self.campos["data"].setText(ultimo_dia_mes_anterior())

    # ------------------------------------------------------------------ montagem
    def _montar(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(10)
        raiz.addLayout(cabecalho("Gerador TXT Protheus", "Lançamentos contábeis em lote (lançamento padrão) — "
                                 "a lista fica salva entre aberturas", self.voltar.emit))

        topo = QHBoxLayout()
        topo.setSpacing(8)
        for txt, fn, dica in (("Baixar modelo Excel", self.baixar_modelo, "Planilha para preencher muitos lançamentos"),
                              ("Importar Excel…", self.importar_excel, "Carrega a planilha do modelo já preenchida"),
                              ("Abrir TXT…", self.abrir_txt, "Carrega um TXT já gerado para conferir ou corrigir")):
            b = _btn(txt)
            b.setObjectName("btn_secundario")
            b.setToolTip(dica)
            b.clicked.connect(fn)
            topo.addWidget(b)
        topo.addStretch(1)
        self.ind_qtd = Indicador("Lançamentos")
        self.ind_total = Indicador("Total")
        topo.addWidget(self.ind_qtd)
        topo.addWidget(self.ind_total)
        self.btn_gerar = _btn("Gerar TXT", largura=130)
        self.btn_gerar.clicked.connect(self.gerar_txt)
        topo.addWidget(self.btn_gerar, 0, Qt.AlignmentFlag.AlignVCenter)
        raiz.addLayout(topo)

        raiz.addWidget(self._montar_form())

        acoes = QHBoxLayout()
        acoes.setSpacing(8)
        self.btn_editar = _btn("Editar")
        self.btn_duplicar = _btn("Duplicar")
        self.btn_excluir = _btn("Excluir")
        self.btn_limpar_tudo = _btn("Limpar tudo", perigo=True)
        for b, fn in ((self.btn_editar, self.editar), (self.btn_duplicar, self.duplicar),
                      (self.btn_excluir, self.excluir), (self.btn_limpar_tudo, self.limpar_tudo)):
            if b is not self.btn_limpar_tudo:
                b.setObjectName("btn_secundario")
            b.clicked.connect(fn)
            acoes.addWidget(b)
        acoes.addWidget(texto_mudo("Selecione linhas para editar, duplicar ou excluir — duplo clique edita, "
                                   "Delete exclui."), 1)
        raiz.addLayout(acoes)

        self.tabela = _tabela([t for _, t in COLUNAS], multisel=True)
        self.tabela.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tabela.doubleClicked.connect(lambda _i: self.editar())
        self.tabela.itemSelectionChanged.connect(self._botoes_lista)
        atalho = QShortcut(QKeySequence(Qt.Key.Key_Delete), self.tabela)
        atalho.setContext(Qt.ShortcutContext.WidgetShortcut)
        atalho.activated.connect(self.excluir)
        raiz.addWidget(self.tabela, 1)

    def _campo(self, chave: str, placeholder: str = "") -> QLineEdit:
        e = QLineEdit()
        e.setPlaceholderText(placeholder)
        e.returnPressed.connect(self.adicionar)
        e.textChanged.connect(self._form_mudou)
        self.campos[chave] = e
        return e

    def _montar_form(self) -> QGroupBox:
        grp = QGroupBox("Lançamento")
        g = QGridLayout(grp)
        g.setContentsMargins(14, 16, 14, 12)
        g.setHorizontalSpacing(12)
        g.setVerticalSpacing(6)

        # Lançamento padrão (posições 001-003): escolha obrigatória, sem valor automático
        g.addWidget(QLabel("Lançamento padrão"), 0, 0)
        lp_box = QHBoxLayout()
        lp_box.setSpacing(6)
        self.grupo_lp = QButtonGroup(self)
        self.grupo_lp.setExclusive(True)
        self.botoes_lp: dict[str, QPushButton] = {}
        for lp in LPS:
            b = QPushButton(lp)
            b.setObjectName("btn_secundario")
            b.setCheckable(True)
            b.setFixedSize(64, 32)
            b.setToolTip(DICA_LP[lp])
            self.grupo_lp.addButton(b)
            self.botoes_lp[lp] = b
            lp_box.addWidget(b)
        self.lbl_lp = texto_mudo("Escolha o lançamento padrão.")
        lp_box.addSpacing(8)
        lp_box.addWidget(self.lbl_lp, 1)
        g.addLayout(lp_box, 0, 1, 1, 7)
        self.grupo_lp.buttonToggled.connect(self._lp_mudou)

        # linha 1: data, valor e histórico
        g.addWidget(QLabel("Data"), 1, 0)
        data = self._campo("data", "DD/MM/AAAA")
        data.setMaximumWidth(130)
        g.addWidget(data, 1, 1)
        g.addWidget(QLabel("Valor (R$)"), 1, 2, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        valor = self._campo("valor", "0,00")
        valor.setAlignment(DIREITA)
        valor.setMaximumWidth(150)
        g.addWidget(valor, 1, 3)
        hist = QHBoxLayout()
        hist.setSpacing(8)
        hist.addWidget(QLabel("Histórico"))
        hist.addWidget(self._campo("historico", "Convertido para maiúsculas e sem acento ao adicionar"), 1)
        self.lbl_hist = QLabel("0/100")
        self.lbl_hist.setObjectName("tela_sub")
        self.lbl_hist.setMinimumWidth(52)
        hist.addWidget(self.lbl_hist)
        g.addLayout(hist, 1, 4, 1, 4)
        self.campos["historico"].textChanged.connect(self._contar_hist)

        # matriz Débito × Crédito: conta, filial, centro de custo e item contábil
        colunas = (("Conta", "conta", "8 dígitos"), ("Filial", "filial", "7 caracteres"),
                   ("C. Custo", "cc", "opcional"), ("Item contábil", "item", "opcional (Cli/Forn)"))
        # posições: Conta (1-3), Filial (4-5), C. Custo (6), Item (7)
        spans = ((1, 3), (4, 2), (6, 1), (7, 1))
        for (rot, _, _), (col, span) in zip(colunas, spans):
            lb = QLabel(rot)
            lb.setObjectName("label_sec")
            g.addWidget(lb, 2, col, 1, span)
        for lin, (lado, suf) in enumerate((("Débito", "deb"), ("Crédito", "cred")), start=3):
            g.addWidget(QLabel(lado), lin, 0)
            for (_, base, ph), (col, span) in zip(colunas, spans):
                g.addWidget(self._campo(f"{base}_{suf}", ph), lin, col, 1, span)
        for col in (1, 3, 4, 6, 7):
            g.setColumnStretch(col, 1)
        # filial crédito acompanha a de débito enquanto não for preenchida
        self.campos["filial_deb"].editingFinished.connect(self._copiar_filial)

        bts = QHBoxLayout()
        bts.setSpacing(8)
        self.btn_add = _btn(TXT_ADICIONAR, largura=150)
        self.btn_add.clicked.connect(self.adicionar)
        self.btn_cancelar = _btn("Cancelar edição")
        self.btn_cancelar.setObjectName("btn_secundario")
        self.btn_cancelar.clicked.connect(self.cancelar_edicao)
        self.btn_cancelar.hide()
        b_limpar = _btn("Limpar campos")
        b_limpar.setObjectName("btn_secundario")
        b_limpar.clicked.connect(self.limpar_form)
        bts.addWidget(self.btn_add)
        bts.addWidget(self.btn_cancelar)
        bts.addWidget(b_limpar)
        bts.addStretch(1)
        g.addLayout(bts, 5, 0, 1, 8)
        return grp

    # ------------------------------------------------------------------ formulário
    def lp(self) -> str:
        b = self.grupo_lp.checkedButton()
        return b.text() if b else ""

    def _definir_lp(self, lp: str) -> None:
        b = self.botoes_lp.get(lp)
        if b:
            b.setChecked(True)
        else:                                        # nenhum: a escolha continua obrigatória
            self.grupo_lp.setExclusive(False)
            for x in self.botoes_lp.values():
                x.setChecked(False)
            self.grupo_lp.setExclusive(True)
            self._aplicar_lp()

    def _lp_mudou(self, _botao, marcado: bool) -> None:
        if marcado:
            self._aplicar_lp()
            self._form_mudou()

    def _aplicar_lp(self) -> None:
        """101: contas e filiais dos dois lados obrigatórias |
        102: conta, filial e item de CRÉDITO vazios | 103: conta, filial e item de DÉBITO vazios."""
        lp = self.lp()
        vazios = (CONTA_VAZIA.get(lp), FILIAL_VAZIA.get(lp), ITEM_VAZIO.get(lp))
        for k in ("conta_deb", "conta_cred", "filial_deb", "filial_cred", "item_deb", "item_cred"):
            e = self.campos[k]
            if k in vazios:
                e.clear()
                e.setEnabled(False)
                e.setPlaceholderText(f"vazio no LP {lp}")
            else:
                e.setEnabled(True)
                e.setPlaceholderText({"conta": "8 dígitos", "filial": "7 caracteres"}.get(
                    k.split("_")[0], "opcional (Cli/Forn)"))
        self.lbl_lp.setText(DICA_LP.get(lp, "Escolha o lançamento padrão."))

    def _foco_conta(self) -> None:
        """Foco na primeira conta que aceita digitação (a bloqueada do LP escolhido é pulada)."""
        k = "conta_cred" if CONTA_VAZIA.get(self.lp()) == "conta_deb" else "conta_deb"
        self.campos[k].setFocus()

    def _contar_hist(self, txt: str) -> None:
        n = len(txt)
        self.lbl_hist.setText(f"{n}/100")
        self.lbl_hist.setObjectName("valor_negativo" if n > 100 else "tela_sub")
        self.lbl_hist.style().unpolish(self.lbl_hist)
        self.lbl_hist.style().polish(self.lbl_hist)

    def _copiar_filial(self) -> None:
        if FILIAL_VAZIA.get(self.lp()) == "filial_cred":
            return                                   # LP 102: a filial crédito deve ficar vazia
        if not self.campos["filial_cred"].text().strip():
            self.campos["filial_cred"].setText(self.campos["filial_deb"].text().upper())

    def _ler_form(self) -> dict:
        d = {k: e.text() for k, e in self.campos.items()}
        d["lp"] = self.lp()
        return d

    def limpar_form(self) -> None:
        for k in LIMPAR_APOS_ADD:
            self.campos[k].clear()
        self._foco_conta()

    def cancelar_edicao(self) -> None:
        self.editando = None
        self.btn_add.setText(TXT_ADICIONAR)
        self.btn_cancelar.hide()
        self.limpar_form()

    # ------------------------------------------------------------------ lista
    def adicionar(self) -> None:
        try:
            d = validar(self._ler_form())
        except ValueError as e:
            QMessageBox.warning(self, "Validação", str(e))
            return
        if self.editando is not None:
            self.lancamentos[self.editando] = d
            self.editando = None
            self.btn_add.setText(TXT_ADICIONAR)
            self.btn_cancelar.hide()
        else:
            self.lancamentos.append(d)
        self._atualizar()
        self.tabela.scrollToBottom()
        self.limpar_form()

    def _selecionados(self) -> list[int]:
        return sorted(i.row() for i in self.tabela.selectionModel().selectedRows())

    def editar(self) -> None:
        sel = self._selecionados()
        if not sel:
            return
        idx = sel[0]
        d = self.lancamentos[idx]
        self._carregando = True
        self._definir_lp(d["lp"])
        for k in TAM:
            if k != "lp":
                self.campos[k].setText(fmt_brl(Decimal(d[k])) if k == "valor" else d[k])
        self._carregando = False
        self.editando = idx
        self.btn_add.setText(f"Salvar alteração (linha {idx + 1})")
        self.btn_cancelar.show()
        self._foco_conta()

    def duplicar(self) -> None:
        for idx in self._selecionados():
            self.lancamentos.append(dict(self.lancamentos[idx]))
        self._atualizar()

    def excluir(self) -> None:
        sel = self._selecionados()
        if not sel:
            return
        if QMessageBox.question(self, "Excluir", f"Excluir {len(sel)} lançamento(s)?") != QMessageBox.StandardButton.Yes:
            return
        for idx in reversed(sel):
            del self.lancamentos[idx]
        self.cancelar_edicao()
        self._atualizar()

    def limpar_tudo(self) -> None:
        if self.lancamentos and QMessageBox.question(
                self, "Limpar tudo", "Apagar todos os lançamentos da lista?") == QMessageBox.StandardButton.Yes:
            self.lancamentos.clear()
            self.cancelar_edicao()
            self._atualizar()

    def _substituir(self, titulo: str) -> bool:
        return QMessageBox.question(self, titulo, "Substituir a lista atual?\n(Não = acrescentar ao final)") \
            == QMessageBox.StandardButton.Yes

    # ------------------------------------------------------------------ arquivos
    def abrir_txt(self) -> None:
        caminho, _ = QFileDialog.getOpenFileName(self, "Abrir TXT", "", TXT)
        if not caminho:
            return
        try:
            novos, erros = lote.ler_txt(caminho)
        except OSError as e:
            QMessageBox.critical(self, "Abrir TXT", f"Não foi possível ler o arquivo.\n\n{e}")
            return
        if novos and self.lancamentos and self._substituir("Abrir TXT"):
            self.lancamentos.clear()
        self.lancamentos.extend(novos)
        self._atualizar()
        msg = f"{len(novos)} lançamento(s) carregado(s)."
        if erros:
            msg += "\n\nIgnorados:\n" + "\n".join(erros[:15])
        QMessageBox.information(self, "Abrir TXT", msg)

    def baixar_modelo(self) -> None:
        caminho, _ = QFileDialog.getSaveFileName(self, "Salvar modelo de planilha",
                                                 "Modelo_Lancamentos_Protheus.xlsx", "Excel (*.xlsx)")
        if not caminho:
            return
        try:
            excel_massa.gerar_modelo(caminho)
        except OSError as e:
            QMessageBox.critical(self, "Modelo Excel", "Não foi possível gravar o arquivo.\nSe ele estiver aberto no "
                                                       f"Excel, feche-o e tente de novo.\n\n{e}")
            return
        if QMessageBox.question(self, "Modelo Excel", f"Modelo salvo em:\n{caminho}\n\nAbrir agora?") \
                == QMessageBox.StandardButton.Yes:
            abrir_no_windows(self, caminho, "Modelo Excel")

    def importar_excel(self) -> None:
        caminho, _ = QFileDialog.getOpenFileName(self, "Selecione a planilha preenchida", "",
                                                 "Excel (*.xlsx *.xlsm);;Todos (*.*)")
        if not caminho:
            return
        try:
            novos, erros = excel_massa.ler_planilha(caminho)
        except ValueError as e:
            QMessageBox.warning(self, "Importar Excel", str(e))
            return
        except Exception as e:                       # noqa: BLE001 — a mensagem vai para o usuário
            QMessageBox.critical(self, "Importar Excel", "Não foi possível ler a planilha.\nSe ela estiver aberta, "
                                                         f"feche-a e tente de novo.\n\n{e}")
            return
        if not novos:
            msg = "Nenhum lançamento válido na planilha."
            if erros:
                msg += "\n\nIgnorados:\n" + "\n".join(erros[:15])
            QMessageBox.warning(self, "Importar Excel", msg)
            return
        if self.lancamentos and self._substituir("Importar Excel"):
            self.lancamentos.clear()
        self.lancamentos.extend(novos)
        self.cancelar_edicao()
        self._atualizar()
        msg = f"{len(novos)} lançamento(s) importado(s).\nTotal: R$ {fmt_brl(lote.total(novos))}"
        if erros:
            msg += f"\n\n{len(erros)} linha(s) ignorada(s) por erro:\n" + "\n".join(erros[:15])
            if len(erros) > 15:
                msg += f"\n… e mais {len(erros) - 15}."
        (QMessageBox.warning if erros else QMessageBox.information)(self, "Importar Excel", msg)

    def gerar_txt(self) -> None:
        if not self.lancamentos:
            QMessageBox.warning(self, "Gerar TXT", "Nenhum lançamento na lista.")
            return
        problema = lote.caractere_invalido(self.lancamentos)
        if problema:
            QMessageBox.warning(self, "Gerar TXT", problema)
            return
        caminho, _ = QFileDialog.getSaveFileName(self, "Gerar TXT", f"IMPORTAR_{datetime.now():%Y%m%d_%H%M}.txt",
                                                 "Arquivo texto (*.txt)")
        if not caminho:
            return
        try:
            n = lote.gravar_txt(self.lancamentos, caminho)
        except OSError as e:
            QMessageBox.critical(self, "Gerar TXT", "Não foi possível gravar o arquivo.\nSe ele estiver aberto em "
                                                    f"outro programa, feche-o e tente de novo.\n\n{e}")
            return
        QMessageBox.information(self, "Gerar TXT", f"Arquivo gerado com {n} linha(s).\n"
                                                   f"Total: R$ {fmt_brl(lote.total(self.lancamentos))}\n\n{caminho}")

    # ------------------------------------------------------------------ grade, totais e rascunho
    def _atualizar(self) -> None:
        t = self.tabela
        t.setRowCount(len(self.lancamentos))
        for i, d in enumerate(self.lancamentos):
            for c, (k, _) in enumerate(COLUNAS):
                if k == "n":
                    t.setItem(i, c, _cell(i + 1, "ignorado", alinhamento=DIREITA))
                elif k == "valor":
                    t.setItem(i, c, _cell(fmt_brl(Decimal(d[k])), "ignorado", alinhamento=DIREITA))
                else:
                    t.setItem(i, c, _cell(d[k], "ignorado"))
        _ajustar_colunas(t, largura_max=320)
        self.ind_qtd.definir(len(self.lancamentos))
        self.ind_total.definir(f"R$ {fmt_brl(lote.total(self.lancamentos))}")
        self.btn_gerar.setEnabled(bool(self.lancamentos))
        self.btn_limpar_tudo.setEnabled(bool(self.lancamentos))
        self._botoes_lista()
        self._salvar_rascunho()

    def _botoes_lista(self) -> None:
        sel = bool(self.tabela.selectionModel().selectedRows())
        for b in (self.btn_editar, self.btn_duplicar, self.btn_excluir):
            b.setEnabled(sel)

    def _form_mudou(self, *_) -> None:
        if not self._carregando:
            self._timer_rascunho.start()

    def _salvar_rascunho(self) -> None:
        self._timer_rascunho.stop()
        lote.salvar_rascunho(self.rascunho, self.lancamentos, self._ler_form())

    def _carregar_rascunho(self) -> None:
        self._carregando = True
        self.lancamentos, form = lote.carregar_rascunho(self.rascunho)
        for k, v in form.items():
            if k == "lp":
                continue
            self.campos[k].setText(v)
        self._definir_lp(form.get("lp", ""))
        self._aplicar_lp()          # a conta que deve ficar vazia no LP restaurado é limpa e bloqueada
        self._carregando = False
        self._atualizar()

    def closeEvent(self, ev) -> None:                # noqa: N802
        self._salvar_rascunho()
        super().closeEvent(ev)

    def hideEvent(self, ev) -> None:                 # noqa: N802 — a guia fechada esconde a tela antes de destruir
        if self._timer_rascunho.isActive():
            self._salvar_rascunho()
        super().hideEvent(ev)
