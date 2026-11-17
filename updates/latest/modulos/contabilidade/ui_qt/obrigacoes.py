"""
ui_qt/obrigacoes.py — Controle de Obrigações Fiscais em PyQt6, no padrão das telas do Prisma.

Regras: obrigacoes/regras.py (situações, filtros, pontualidade, resumo, dashboard, CSV), obrigacoes/repo.py
(Supabase, compartilhado entre os PCs, com auditoria de quem alterou) e obrigacoes/excel_responsaveis.py —
as mesmas da tela antiga. Quem altera vem do login do app.

Telas: menu em cartões (Dashboard + uma por obrigação), página da obrigação (filtros, tabela com seleção,
edição individual e em lote, histórico, retificação, comprovante, CSV) e Dashboard. Atualiza a cada 20 s.
"""
from __future__ import annotations

import os
import tempfile
from pathlib import Path

from PyQt6.QtCore import Qt, QTimer, pyqtSignal
from PyQt6.QtWidgets import (
    QAbstractItemView, QComboBox, QDialog, QFileDialog, QFormLayout, QFrame, QGridLayout, QHBoxLayout, QLabel,
    QLineEdit, QListWidget, QMessageBox, QProgressBar, QPushButton, QScrollArea, QStackedWidget, QVBoxLayout, QWidget,
)

from compartilhado.conciliacao.tela_comum import ROW_INDEX_ROLE, _ajustar_colunas, _btn, _cell, _label_secao, _tabela
from obrigacoes import regras as rg
from plataforma.ui.cards import CardTela
from ui_qt.comum import Indicador, rotulo, texto_mudo

COR_SIT = {"Concluída": "conciliado", "Em andamento": "parcial", "Pendente": "pendente", "Não aplicável": "ignorado"}
G_DASH, G_OBRIG = "", ""           # glifos Segoe (gráfico / documento)


def _erro(parent, e: Exception, titulo="Controle de obrigações") -> None:
    QMessageBox.critical(parent, titulo, str(e))


def _seguro(parent, fn, *a):
    try:
        return fn(*a)
    except Exception as e:                           # noqa: BLE001 — mensagem para o usuário
        _erro(parent, e)
        return None


class Dialogo(QDialog):
    """Diálogo padrão: título grande, corpo e rodapé com Cancelar + ação principal."""

    def __init__(self, titulo: str, parent=None, largura=560, altura=None):
        super().__init__(parent)
        self.setWindowTitle(f"{titulo} — Prisma")
        self.resize(largura, altura or 300)
        self.lay = QVBoxLayout(self)
        self.lay.setContentsMargins(24, 20, 24, 18)
        self.lay.setSpacing(8)
        t = QLabel(titulo)
        t.setObjectName("tela_titulo")
        t.setWordWrap(True)
        self.lay.addWidget(t)

    def rodape(self, texto_ok: str | None, ao_ok, extra: list[QPushButton] | None = None) -> None:
        rod = QHBoxLayout()
        for b in extra or []:
            rod.addWidget(b)
        rod.addStretch(1)
        c = QPushButton("Cancelar" if texto_ok else "Fechar")
        c.setObjectName("btn_secundario")
        c.clicked.connect(self.reject)
        rod.addWidget(c)
        if texto_ok:
            ok = QPushButton(texto_ok)
            ok.setDefault(True)
            ok.clicked.connect(ao_ok)
            rod.addWidget(ok)
        self.lay.addSpacing(6)
        self.lay.addLayout(rod)


def dialogo_formulario(parent, titulo: str, campos: list[tuple[str, str]], ao_salvar, padroes: dict | None = None):
    """Campos (chave, rótulo). 'state' vira lista de situações; 'attachment' escolhe um arquivo."""
    dlg = Dialogo(titulo, parent, largura=620)
    padroes = padroes or {}
    form = QFormLayout()
    form.setLabelAlignment(Qt.AlignmentFlag.AlignRight)
    form.setHorizontalSpacing(14)
    form.setVerticalSpacing(8)
    widgets = {}
    for chave, rot in campos:
        if chave == "state":
            w = QComboBox()
            w.addItems(rg.EDIT_STATES)
            w.setCurrentText(rg.status_group(str(padroes.get(chave, ""))) or rg.EDIT_STATES[0])
        elif chave == "attachment":
            w = QWidget()
            h = QHBoxLayout(w)
            h.setContentsMargins(0, 0, 0, 0)
            ed = QLineEdit()
            ed.setReadOnly(True)
            ed.setPlaceholderText("Nenhum arquivo — mantém o comprovante atual")
            b = QPushButton("Escolher…")
            b.setObjectName("btn_secundario")
            b.clicked.connect(lambda _=False, ed=ed: ed.setText(QFileDialog.getOpenFileName(dlg, "Comprovante")[0] or ed.text()))
            lim = QPushButton("Limpar")
            lim.setObjectName("btn_secundario")
            lim.clicked.connect(ed.clear)
            h.addWidget(ed, 1)
            h.addWidget(b)
            h.addWidget(lim)
            w.texto = ed.text                     # type: ignore[attr-defined]
        else:
            w = QLineEdit(str(padroes.get(chave, "") or ""))
        w.setMinimumHeight(32)
        widgets[chave] = w
        form.addRow(rotulo(rot), w)
    dlg.lay.addLayout(form)
    erro = QLabel()
    erro.setObjectName("valor_negativo")
    erro.setWordWrap(True)
    erro.hide()
    dlg.lay.addWidget(erro)

    def valores():
        out = {}
        for k, w in widgets.items():
            out[k] = (w.currentText() if isinstance(w, QComboBox) else w.texto() if k == "attachment" else w.text()).strip()
        return out

    def salvar():
        try:
            ao_salvar(valores())
        except Exception as e:                       # noqa: BLE001
            erro.setText(str(e))
            erro.show()
            return
        dlg.accept()

    dlg.rodape("Salvar", salvar)
    dlg.widgets = widgets                          # type: ignore[attr-defined]
    return dlg


class TelaObrigacoes(QWidget):
    voltar = pyqtSignal()

    def __init__(self, usuario: dict | None = None, repo=None, parent=None):
        super().__init__(parent)
        if repo is None:
            from obrigacoes.repo import RepoObrigacoes
            repo = RepoObrigacoes(usuario)
        self.repo = repo
        self.actor = (self.repo.usuario or {}).get("username", "")
        self.pagina = "Menu"
        self.rows: list[dict] = []
        self._todas: list[dict] = []
        self.obrigacoes = self.repo.obrigacoes()
        self._montar()
        self.ir_para("Menu")
        self.timer = QTimer(self)
        self.timer.setInterval(20000)
        self.timer.timeout.connect(self._poll)
        self.timer.start()

    # ── layout ──
    def _montar(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(10)
        topo = QHBoxLayout()
        topo.setSpacing(8)
        self.btn_menu = _btn("‹  Obrigações", largura=130)
        self.btn_menu.setObjectName("btn_secundario")
        self.btn_menu.clicked.connect(lambda: self.ir_para("Menu"))
        topo.addWidget(self.btn_menu, 0, Qt.AlignmentFlag.AlignTop)
        tt = QVBoxLayout()
        tt.setSpacing(2)
        self.titulo = QLabel("Controle de Obrigações")
        self.titulo.setObjectName("tela_titulo")
        self.sub = texto_mudo("Prazos, etapas e entregas fiscais por filial — compartilhado entre os PCs (Supabase)")
        tt.addWidget(self.titulo)
        tt.addWidget(self.sub)
        topo.addLayout(tt, 1)
        topo.addWidget(rotulo("Competência"), 0, Qt.AlignmentFlag.AlignTop)
        self.cb_comp = QComboBox()
        self.cb_comp.setEditable(True)
        self.cb_comp.setMinimumWidth(120)
        self.cb_comp.setToolTip("AAAA-MM — escolha uma competência gerada ou digite outra")
        self.cb_comp.activated.connect(lambda *_: self.atualizar())
        self.cb_comp.lineEdit().returnPressed.connect(self.atualizar)
        topo.addWidget(self.cb_comp, 0, Qt.AlignmentFlag.AlignTop)
        b = _btn("Atualizar", largura=100)
        b.setObjectName("btn_secundario")
        b.clicked.connect(self.atualizar)
        topo.addWidget(b, 0, Qt.AlignmentFlag.AlignTop)
        vb = _btn("Voltar", largura=90)
        vb.setObjectName("btn_secundario")
        vb.setToolTip("Voltar ao início")
        vb.clicked.connect(self.voltar)
        topo.addWidget(vb, 0, Qt.AlignmentFlag.AlignTop)
        raiz.addLayout(topo)
        self._carregar_competencias(self.repo.competencia_padrao())

        self.pilha = QStackedWidget()
        self.pag_menu = self._pagina_menu()
        self.pag_obrig = self._pagina_obrigacao()
        self.pag_dash = self._pagina_dashboard()
        for p in (self.pag_menu, self.pag_obrig, self.pag_dash):
            self.pilha.addWidget(p)
        raiz.addWidget(self.pilha, 1)
        self.lbl_relogio = texto_mudo()
        raiz.addWidget(self.lbl_relogio)

    def _carregar_competencias(self, atual: str | None = None) -> None:
        atual = atual or self.cb_comp.currentText()
        self.cb_comp.blockSignals(True)
        self.cb_comp.clear()
        self.cb_comp.addItems(self.repo.competencias())
        self.cb_comp.setCurrentText(atual)
        self.cb_comp.blockSignals(False)

    def competencia(self) -> str:
        return self.cb_comp.currentText().strip()

    def _pagina_menu(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(10)
        area = QScrollArea()
        area.setWidgetResizable(True)
        area.setFrameShape(QFrame.Shape.NoFrame)
        corpo = QWidget()
        self.grade_cards = QGridLayout(corpo)
        self.grade_cards.setContentsMargins(0, 0, 4, 0)
        self.grade_cards.setSpacing(12)
        self.cards: dict[str, CardTela] = {}
        itens = [("Dashboard", "Indicadores do mês, pendências e entregas. Atualiza a cada 20 s.", G_DASH)]
        itens += [(n, rg.descricao(n), G_OBRIG) for n in self.obrigacoes]
        for i, (nome, desc, glifo) in enumerate(itens):
            c = CardTela(glifo, nome, desc)
            c.clicked.connect(lambda n=nome: self.ir_para(n))
            self.cards[nome] = c
            self.grade_cards.addWidget(c, i // 3, i % 3)
        for col in range(3):
            self.grade_cards.setColumnStretch(col, 1)
        self.grade_cards.setRowStretch(len(itens) // 3 + 1, 1)
        area.setWidget(corpo)
        lay.addWidget(area, 1)
        rod = QHBoxLayout()
        for txt, fn in (("Ver cadastros", self.cadastros), ("Cadastrar rotina", self.nova_rotina),
                        ("Backup", self.backup)):
            b = _btn(txt)
            b.setObjectName("btn_secundario")
            b.clicked.connect(lambda _=False, fn=fn: _seguro(self, fn))
            rod.addWidget(b)
        rod.addStretch(1)
        g = _btn("Gerar competência", largura=170)
        g.clicked.connect(lambda: _seguro(self, self.gerar))
        rod.addWidget(g)
        lay.addLayout(rod)
        return w

    def _pagina_obrigacao(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(8)
        f = QHBoxLayout()
        f.setSpacing(8)
        self.cb_sit = QComboBox()
        self.cb_sit.addItems(["Todas", *rg.EDIT_STATES])
        self.cb_uf = QComboBox()
        self.cb_etapa = QComboBox()
        self.ed_resp = QLineEdit()
        self.ed_resp.setPlaceholderText("Responsável")
        self.ed_busca = QLineEdit()
        self.ed_busca.setPlaceholderText("Buscar filial, CNPJ ou texto…")
        self.ed_busca.setClearButtonEnabled(True)
        for rot, wid in (("Situação", self.cb_sit), ("UF", self.cb_uf), ("Etapa", self.cb_etapa)):
            f.addWidget(rotulo(rot))
            wid.setMinimumWidth(130)
            wid.currentIndexChanged.connect(self._filtrar)
            f.addWidget(wid)
        for ed in (self.ed_resp, self.ed_busca):
            ed.setFixedHeight(34)
            ed.textChanged.connect(self._filtrar)
        self.ed_busca.setMinimumWidth(220)
        f.addWidget(self.ed_resp)
        f.addWidget(self.ed_busca, 1)
        lim = _btn("Limpar filtros")
        lim.setObjectName("btn_secundario")
        lim.clicked.connect(self.limpar_filtros)
        f.addWidget(lim)
        lay.addLayout(f)
        ac = QHBoxLayout()
        ac.setSpacing(6)
        self.lbl_info = QLabel()
        self.lbl_info.setObjectName("grupo_titulo")
        ac.addWidget(self.lbl_info, 1)
        for txt, fn, prim in (("Histórico", self.historico, False), ("Retificação", self.retificar, False),
                              ("Abrir comprovante", self.abrir_comprovante, False), ("Exportar CSV", self.exportar, False),
                              ("Editar etapa", self.editar, False), ("Atualizar em lote…", self.escolher_filiais, True)):
            b = _btn(txt)
            if not prim:
                b.setObjectName("btn_secundario")
            b.clicked.connect(lambda _=False, fn=fn: _seguro(self, fn))
            ac.addWidget(b)
        lay.addLayout(ac)
        self.tabela = _tabela(["Filial", "CNPJ", "UF", "Etapa", "Responsável", "Prazo interno", "Situação", "Conclusão",
                               "Recibo", "Pontualidade"], multisel=True)
        self.tabela.itemSelectionChanged.connect(self._info)
        self.tabela.itemDoubleClicked.connect(lambda *_: _seguro(self, self.editar))
        self.tabela.setToolTip("Selecione uma etapa (duplo clique edita) ou várias com Ctrl/Shift para o lote")
        lay.addWidget(self.tabela, 1)
        return w

    def _pagina_dashboard(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(10)
        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {"obrig": Indicador("Obrigações concluídas (por CNPJ)"), "pct": Indicador("Conclusão"),
                    "etapas": Indicador("Etapas concluídas"), "atraso": Indicador("Etapas vencidas")}
        for x in self.ind.values():
            kp.addWidget(x, 1)
        lay.addLayout(kp)
        lay.addWidget(texto_mudo("Obrigações por CNPJ · TXT e entrega SPED são acompanhados separadamente. "
                                 "Duplo clique abre a obrigação."))
        self.tab_dash = _tabela(["Obrigação", "Previstas", "Concluídas", "Abertas", "Etapas vencidas", "A conferir",
                                 "Conclusão"])
        self.tab_dash.itemDoubleClicked.connect(lambda it: self.ir_para(self.tab_dash.item(it.row(), 0).text()))
        lay.addWidget(self.tab_dash, 1)
        return w

    # ── navegação e dados ──
    def ir_para(self, nome: str) -> None:
        self.pagina = nome
        self.btn_menu.setVisible(nome != "Menu")
        if nome == "Menu":
            self.titulo.setText("Controle de Obrigações")
            self.sub.setText("Prazos, etapas e entregas fiscais por filial — compartilhado entre os PCs (Supabase)")
            self.pilha.setCurrentWidget(self.pag_menu)
        elif nome == "Dashboard":
            self.titulo.setText("Dashboard")
            self.sub.setText("Indicadores da competência")
            self.pilha.setCurrentWidget(self.pag_dash)
        else:
            self.titulo.setText(nome)
            self.sub.setText(rg.descricao(nome))
            for w in (self.cb_sit, self.ed_resp, self.ed_busca):
                w.blockSignals(True)
            self.cb_sit.setCurrentIndex(0)
            self.ed_resp.clear()
            self.ed_busca.clear()
            for w in (self.cb_sit, self.ed_resp, self.ed_busca):
                w.blockSignals(False)
            self._uf_etapa_reset = True
            self.tabela.clearSelection()
            self.pilha.setCurrentWidget(self.pag_obrig)
        _seguro(self, self.atualizar)

    def atualizar(self) -> None:
        if self.pagina == "Menu":
            self.lbl_relogio.setText("")
            return
        rg.month(self.competencia())
        self._todas = self.repo.tasks(self.competencia())
        if self.pagina == "Dashboard":
            self._desenhar_dashboard()
        else:
            escopo = [r for r in self._todas if r["obligation"] == self.pagina]
            for cb, valores, todos in ((self.cb_uf, sorted({r["uf"].strip().upper() for r in escopo if len(r["uf"].strip()) == 2}), "Todos"),
                                       (self.cb_etapa, sorted({r["stage"] for r in escopo}), "Todas")):
                atual = cb.currentText() if not getattr(self, "_uf_etapa_reset", False) else todos
                cb.blockSignals(True)
                cb.clear()
                cb.addItems([todos, *valores])
                cb.setCurrentText(atual if atual in valores else todos)
                cb.blockSignals(False)
            self._uf_etapa_reset = False
            self._filtrar()
        self.lbl_relogio.setText("Atualizado " + rg.local_now().strftime("%H:%M:%S") + " · Supabase")

    def _poll(self) -> None:
        if self.pagina != "Menu" and self.isVisible():
            try:
                self.atualizar()
            except Exception:                        # noqa: BLE001 — sem rede: tenta de novo em 20 s
                pass

    def limpar_filtros(self) -> None:
        for w in (self.cb_sit, self.cb_uf, self.cb_etapa, self.ed_resp, self.ed_busca):
            w.blockSignals(True)
        self.cb_sit.setCurrentIndex(0)
        self.cb_uf.setCurrentIndex(0)
        self.cb_etapa.setCurrentIndex(0)
        self.ed_resp.clear()
        self.ed_busca.clear()
        for w in (self.cb_sit, self.cb_uf, self.cb_etapa, self.ed_resp, self.ed_busca):
            w.blockSignals(False)
        self._filtrar()

    def _filtrar(self, *_):
        if self.pagina in ("Menu", "Dashboard"):
            return
        selecionados = {r["id"] for r in self.selecionadas()} if self.rows else set()
        self.rows = [r for r in self._todas if r["obligation"] == self.pagina and rg.matches_filters(
            r, self.cb_sit.currentText() or "Todas", self.cb_uf.currentText() or "Todos",
            self.cb_etapa.currentText() or "Todas", self.ed_resp.text(), self.ed_busca.text())]
        t = self.tabela
        t.blockSignals(True)
        t.clearSelection()
        t.setRowCount(len(self.rows))
        sped = self.pagina.startswith("ENTREGA SPED")
        t.horizontalHeaderItem(7).setText("Entrega SPED" if sped else "Conclusão")
        for i, r in enumerate(self.rows):
            sit = rg.status_group(r["state"])
            pont = rg.punctual(r)
            st = "pendente" if pont == "Pendente em atraso" else COR_SIT.get(sit, "pendente")
            vals = [r["branch"], r["cnpj"], r["uf"], r["stage"], r["owner"], r["due"], sit, r["done"], r["receipt"], pont]
            for c, v in enumerate(vals):
                it = _cell(str(v or ""), st, negrito=(c == 6))
                if c == 0:
                    it.setData(ROW_INDEX_ROLE, r["id"])
                t.setItem(i, c, it)
            if r["id"] in selecionados:              # mantém a seleção (várias linhas) após atualizar
                self._marcar_linha(i)
        t.blockSignals(False)
        _ajustar_colunas(t, largura_max=260)
        self._info()

    def _marcar_linha(self, linha: int) -> None:
        from PyQt6.QtCore import QItemSelectionModel
        sm = self.tabela.selectionModel()
        sm.select(self.tabela.model().index(linha, 0),
                  QItemSelectionModel.SelectionFlag.Select | QItemSelectionModel.SelectionFlag.Rows)

    def _info(self) -> None:
        n_sel = len(self.selecionadas())
        concl = sum(r["state"] == "Concluída" for r in self.rows)
        self.lbl_info.setText(f"{len(self.rows)} etapas na competência {self.competencia()}  ·  {concl} concluídas"
                              + (f"  ·  {n_sel} selecionada(s)" if n_sel else ""))

    def selecionadas(self) -> list[dict]:
        linhas = sorted({ix.row() for ix in self.tabela.selectionModel().selectedRows()}) if self.tabela.selectionModel() else []
        ids = {self.tabela.item(l, 0).data(ROW_INDEX_ROLE) for l in linhas if self.tabela.item(l, 0)}
        return [r for r in self.rows if r["id"] in ids]

    def selecionada(self) -> dict:
        sel = self.selecionadas()
        if self.pagina in ("Menu", "Dashboard") or len(sel) != 1:
            raise ValueError("Selecione uma única etapa na página da obrigação para esta ação.")
        return sel[0]

    def _desenhar_dashboard(self) -> None:
        rows = self._todas
        total, done = rg.summary(rows)
        pct = 100 * done / total if total else 0
        self.ind["obrig"].definir(f"{done} / {total}")
        self.ind["pct"].definir(f"{pct:.1f}%".replace(".", ","))
        self.ind["etapas"].definir(sum(r["state"] == "Concluída" for r in rows))
        late = sum(rg.punctual(r) == "Pendente em atraso" for r in rows)
        self.ind["atraso"].definir(late, ruim=bool(late))
        linhas = rg.linhas_dashboard(rows)
        t = self.tab_dash
        t.setRowCount(len(linhas))
        for i, l in enumerate(linhas):
            st = "conciliado" if l["pct"] >= 100 else ("pendente" if l["late"] else "parcial")
            for c, v in enumerate([l["obligation"], l["total"], l["done"], l["open"], l["late"], l["review"]]):
                t.setItem(i, c, _cell(str(v), st, negrito=(c == 0)))
            barra = QProgressBar()
            barra.setRange(0, 100)
            barra.setValue(round(l["pct"]))
            barra.setFormat(f"{l['done']}/{l['total']} · {l['pct']:.1f}%".replace(".", ","))
            barra.setFixedHeight(20)
            t.setItem(i, 6, _cell("", st))
            t.setCellWidget(i, 6, barra)
        _ajustar_colunas(t, largura_max=320)
        t.setColumnWidth(6, max(t.columnWidth(6), 220))

    # ── ações da página ──
    def editar(self) -> None:
        r = self.selecionada()
        campos = [("branch", "Filial"), ("state", "Situação"), ("done", "Conclusão (AAAA-MM-DD)"), ("due", "Prazo interno (AAAA-MM-DD)"),
                  ("legal_due", "Prazo legal (AAAA-MM-DD, opcional)"), ("owner", "Responsável"), ("receipt", "Recibo / protocolo"),
                  ("ticket", "Ticket"), ("note", "Observação / justificativa"), ("attachment", "Novo comprovante")]

        def salvar(v):
            anexo = v.pop("attachment")
            self.repo.update(r["id"], r["revision"], self.actor, v, anexo)

        dlg = dialogo_formulario(self, f"Atualizar etapa — {r['branch']} · {r['stage']}", campos, salvar, r)
        if dlg.exec():
            self.atualizar()

    def retificar(self) -> None:
        r = self.selecionada()
        dlg = dialogo_formulario(self, "Registrar retificação", [("delivered", "Entrega (AAAA-MM-DD)"),
                                                                 ("receipt", "Recibo"), ("reason", "Motivo")],
                                 lambda v: self.repo.rectify(r["id"], v["delivered"], v["receipt"], v["reason"], self.actor))
        if dlg.exec():
            self.atualizar()

    def historico(self) -> None:
        r = self.selecionada()
        dlg = Dialogo(f"Histórico — {r['branch']} · {r['stage']}", self, largura=1000, altura=560)
        t = _tabela(["Quando", "Quem", "Função", "Ação", "Antes", "Depois"])
        aud = self.repo.auditoria(r["id"])
        t.setRowCount(len(aud))
        for i, a in enumerate(aud):
            for c, v in enumerate([a["at"], a["actor"], a["role"] or "função não registrada", a["action"],
                                   a["before_json"], a["after_json"]]):
                it = _cell(str(v), "ignorado")
                it.setToolTip(str(v))
                t.setItem(i, c, it)
        _ajustar_colunas(t, largura_max=300)
        dlg.lay.addWidget(t, 1)
        dlg.rodape(None, None)
        dlg.exec()

    def abrir_comprovante(self) -> None:
        r = self.selecionada()
        if not r.get("evidence"):
            raise ValueError("Esta etapa não tem comprovante anexado.")
        destino = Path(tempfile.gettempdir()) / "comprovantes_obrigacoes" / r["evidence"]
        destino.parent.mkdir(exist_ok=True)
        destino.write_bytes(self.repo.baixar_anexo(r["evidence"]))
        os.startfile(str(destino))                   # Windows

    def exportar(self) -> None:
        if not self.rows:
            raise ValueError("Nada para exportar com os filtros atuais.")
        p, _ = QFileDialog.getSaveFileName(self, "Exportar CSV", f"obrigacoes_{self.competencia()}.csv", "CSV (*.csv)")
        if p:
            rg.exportar_csv(self.rows, p)

    # ── lote ──
    def escolher_filiais(self) -> None:
        if self.pagina in ("Menu", "Dashboard"):
            raise ValueError("Abra a página de uma obrigação.")
        snapshot = [dict(r) for r in self.rows]
        if not snapshot:
            raise ValueError("Nenhuma etapa disponível com os filtros atuais.")
        dlg = Dialogo("Selecionar filiais e etapas para atualizar", self, largura=1100, altura=720)
        dlg.lay.addWidget(texto_mudo(f"Só as etapas visíveis com os filtros atuais (UF {self.cb_uf.currentText()}, "
                                     f"etapa {self.cb_etapa.currentText()}, situação {self.cb_sit.currentText()}). "
                                     "Confira estado, CNPJ e etapa antes de atualizar."))
        rapido = QHBoxLayout()
        rapido.addWidget(rotulo("Códigos de filial (ex.: 19, 7, 6)"))
        ed_cod = QLineEdit()
        ed_cod.setFixedHeight(32)
        rapido.addWidget(ed_cod, 1)
        b_cod = QPushButton("Marcar filiais")
        b_cod.setObjectName("btn_secundario")
        rapido.addWidget(b_cod)
        b_todas = QPushButton("Marcar todas")
        b_todas.setObjectName("btn_secundario")
        rapido.addWidget(b_todas)
        dlg.lay.addLayout(rapido)
        filiais = sorted({(r["branch"], r["cnpj"], r["company"], r["uf"]) for r in snapshot})
        etapas = sorted({r["stage"] for r in snapshot})
        listas = QHBoxLayout()
        lf, le = QListWidget(), QListWidget()
        for lw in (lf, le):
            lw.setSelectionMode(QAbstractItemView.SelectionMode.MultiSelection)
        lf.addItems([f"{b}  ·  {c}  ·  {n}  ·  {u}" for b, c, n, u in filiais])
        le.addItems(etapas)
        for titulo, lw, est in (("Filiais / CNPJ / empresa / UF", lf, 2), ("Etapas", le, 1)):
            box = QVBoxLayout()
            box.addWidget(_label_secao(titulo))
            box.addWidget(lw)
            listas.addLayout(box, est)
        dlg.lay.addLayout(listas, 1)
        contador = QLabel()
        contador.setObjectName("grupo_titulo")
        dlg.lay.addWidget(contador)
        previa = _tabela(["Filial", "CNPJ", "Etapa", "Situação atual"])
        dlg.lay.addWidget(previa, 1)
        escolhidas: list[dict] = []

        def recalcular():
            sf = {(filiais[lf.row(i)][0], filiais[lf.row(i)][1]) for i in lf.selectedItems()}
            se = {i.text() for i in le.selectedItems()}
            escolhidas[:] = rg.escolher_lote(snapshot, sf, se)
            previa.setRowCount(len(escolhidas))
            for i, r in enumerate(escolhidas):
                for c, v in enumerate([r["branch"], r["cnpj"], r["stage"], rg.status_group(r["state"])]):
                    previa.setItem(i, c, _cell(str(v), COR_SIT.get(rg.status_group(r["state"]), "pendente")))
            _ajustar_colunas(previa)
            contador.setText(f"{len(sf)} filiais · {len(se)} tipos de etapa · {len(escolhidas)} registros serão editados")

        def marcar_codigos():
            cods = rg.codigos_filial(ed_cod.text())
            for i, f in enumerate(filiais):
                lf.item(i).setSelected((f[0].lstrip("0") or "0") in cods)
            recalcular()

        def marcar_todas():
            lf.selectAll()
            le.selectAll()
            recalcular()

        b_cod.clicked.connect(marcar_codigos)
        ed_cod.returnPressed.connect(marcar_codigos)
        b_todas.clicked.connect(marcar_todas)
        lf.itemSelectionChanged.connect(recalcular)
        le.itemSelectionChanged.connect(recalcular)
        # começa com o que estava selecionado na página (e a etapa do filtro)
        anteriores = {r["id"] for r in self.selecionadas()}
        for i, f in enumerate(filiais):
            lf.item(i).setSelected(any(r["id"] in anteriores and (r["branch"], r["cnpj"]) == f[:2] for r in snapshot))
        for i, e in enumerate(etapas):
            le.item(i).setSelected(e == self.cb_etapa.currentText() or any(r["id"] in anteriores and r["stage"] == e
                                                                         for r in snapshot))
        recalcular()
        resultado = {}

        def seguir():
            if not escolhidas:
                QMessageBox.warning(dlg, "Lote", "Marque filiais e etapas antes de continuar.")
                return
            resultado["lote"] = [dict(r) for r in escolhidas]
            dlg.accept()

        dlg.rodape("Editar as etapas selecionadas", seguir)
        if dlg.exec() and resultado.get("lote"):
            self.lote(resultado["lote"])

    def lote(self, snapshots: list[dict]) -> int | None:
        dlg = Dialogo(f"Editar em lote — {len(snapshots)} etapas de "
                      f"{len({(r['branch'], r['cnpj']) for r in snapshots})} filiais", self, largura=1000, altura=640)
        t = _tabela(["Filial", "CNPJ", "Etapa", "Situação atual"])
        t.setRowCount(len(snapshots))
        for i, r in enumerate(snapshots):
            for c, v in enumerate([r["branch"], r["cnpj"], r["stage"], rg.status_group(r["state"])]):
                t.setItem(i, c, _cell(str(v), "ignorado"))
        _ajustar_colunas(t)
        dlg.lay.addWidget(t, 1)
        form = QFormLayout()
        form.setLabelAlignment(Qt.AlignmentFlag.AlignRight)
        cb = QComboBox()
        cb.addItems(rg.EDIT_STATES)
        cb.setCurrentText("Concluída")
        ed = {k: QLineEdit(v) for k, v in (("done", rg.today_local().isoformat()), ("owner", ""), ("ticket", ""), ("note", ""))}
        ed["owner"].setPlaceholderText("vazio = manter o de cada etapa")
        form.addRow(rotulo("Nova situação"), cb)
        for k, rot in (("done", "Data de conclusão (AAAA-MM-DD)"), ("owner", "Responsável"), ("ticket", "Ticket comum (opcional)"),
                       ("note", "Observação acrescentada a cada etapa")):
            ed[k].setMinimumHeight(32)
            form.addRow(rotulo(rot), ed[k])

        def mudou_sit(s):
            if s != "Concluída":
                ed["done"].clear()
            elif not ed["done"].text():
                ed["done"].setText(rg.today_local().isoformat())

        cb.currentTextChanged.connect(mudou_sit)
        dlg.lay.addLayout(form)
        dlg.lay.addWidget(texto_mudo("Recibos e comprovantes individuais são preservados. Nenhuma etapa fora desta lista "
                                     "será alterada."))
        res = {}

        def salvar():
            try:
                res["n"] = self.repo.update_batch(snapshots, self.actor, cb.currentText(),
                                                  **{k: e.text().strip() for k, e in ed.items()})
            except Exception as e:                   # noqa: BLE001
                _erro(dlg, e, "Lote")
                return
            dlg.accept()

        dlg.rodape("Salvar todas as etapas da lista", salvar)
        if dlg.exec():
            self.atualizar()
            QMessageBox.information(self, "Lote salvo", f"{res['n']} etapas atualizadas em uma única operação.")
            return res["n"]
        return None

    # ── menu: cadastros, geração, backup ──
    def nova_rotina(self) -> None:
        campos = [("cnpj", "CNPJ"), ("branch", "Código da filial"), ("company", "Empresa"), ("uf", "UF"),
                  ("obligation", "Obrigação"), ("stage", "Etapa"), ("owner", "Responsável"),
                  ("day", "Dia do prazo interno (1–31)"), ("offset", "Meses após a competência (0–12)")]
        dialogo_formulario(self, "Cadastro de rotina mensal", campos, self.repo.rule, {"day": 10, "offset": 1}).exec()

    def cadastros(self) -> None:
        dlg = Dialogo("Obrigações cadastradas — rotinas por filial", self, largura=1200, altura=680)
        busca = QLineEdit()
        busca.setPlaceholderText("Buscar obrigação, filial ou responsável…")
        busca.setClearButtonEnabled(True)
        busca.setFixedHeight(34)
        dlg.lay.addWidget(busca)
        cols = [("cnpj", "CNPJ"), ("branch", "Filial"), ("uf", "UF"), ("obligation", "Obrigação"), ("stage", "Etapa"),
                ("owner", "Responsável"), ("day", "Dia interno"), ("offset", "Meses após"), ("active", "Ativa")]
        t = _tabela([c[1] for c in cols])
        dlg.lay.addWidget(t, 1)
        info = texto_mudo()
        dlg.lay.addWidget(info)
        regras = self.repo.regras()
        vis: list[dict] = []

        def preencher():
            termo = busca.text().casefold()
            vis[:] = [r for r in regras if termo in " ".join(str(v) for v in r.values()).casefold()]
            t.setRowCount(len(vis))
            for i, r in enumerate(vis):
                for c, (k, _) in enumerate(cols):
                    v = ("Sim" if r[k] else "Não / prazo a conferir") if k == "active" else r[k]
                    t.setItem(i, c, _cell(str(v), "conciliado" if r["active"] else "parcial"))
            _ajustar_colunas(t, largura_max=280)
            info.setText(f"{len(vis)} rotinas. Duplo clique edita. Alterações valem para as próximas competências.")

        def editar(*_):
            linhas = t.selectionModel().selectedRows()
            if not linhas:
                return
            r = vis[linhas[0].row()]
            campos = [("cnpj", "CNPJ (chave)"), ("branch", "Filial"), ("company", "Empresa"), ("uf", "UF"),
                      ("obligation", "Obrigação (chave)"), ("stage", "Etapa (chave)"), ("owner", "Responsável"),
                      ("day", "Dia interno"), ("offset", "Meses após a competência")]
            if dialogo_formulario(dlg, "Editar cadastro", campos, self.repo.rule, r).exec():
                regras[:] = self.repo.regras()
                preencher()

        def recarregar():
            regras[:] = self.repo.regras()
            preencher()

        busca.textChanged.connect(preencher)
        t.itemDoubleClicked.connect(editar)
        b_exp = QPushButton("Exportar cadastros para Excel")
        b_exp.setObjectName("btn_secundario")
        b_exp.clicked.connect(lambda: _seguro(dlg, self.exportar_responsaveis))
        b_imp = QPushButton("Importar responsáveis do Excel")
        b_imp.setObjectName("btn_secundario")
        b_imp.clicked.connect(lambda: _seguro(dlg, self.importar_responsaveis, recarregar))
        b_ed = QPushButton("Editar selecionada")
        b_ed.setObjectName("btn_secundario")
        b_ed.clicked.connect(editar)
        dlg.lay.addWidget(texto_mudo("No Excel, edite só as colunas verdes (Responsavel, Prazo_dia, Meses_apos_competencia)."))
        dlg.rodape(None, None, extra=[b_exp, b_imp, b_ed])
        preencher()
        dlg.exec()

    def exportar_responsaveis(self) -> None:
        from obrigacoes.excel_responsaveis import export_catalog
        p, _ = QFileDialog.getSaveFileName(self, "Exportar cadastros", "Cadastros_Responsaveis.xlsx", "Excel (*.xlsx)")
        if not p:
            return
        n = export_catalog(self.repo, p)
        QMessageBox.information(self, "Excel exportado", f"{n} cadastros exportados. Edite somente as colunas verdes "
                                "(Responsavel, Prazo_dia e Meses_apos_competencia) e importe novamente.")

    def importar_responsaveis(self, ao_salvar=None, caminho: str | None = None) -> None:
        from obrigacoes.excel_responsaveis import apply_import, preview_import
        if not self.actor.strip():
            raise ValueError("Usuário não identificado. Saia e entre no sistema novamente.")
        caminho = caminho or QFileDialog.getOpenFileName(self, "Excel exportado pelo programa", "", "Excel (*.xlsx)")[0]
        if not caminho:
            return
        prev = preview_import(self.repo, caminho)
        if not prev["changes"]:
            QMessageBox.information(self, "Sem alterações", f"{prev['unchanged']} cadastros conferidos; nenhuma alteração.")
            if ao_salvar:
                ao_salvar()
            return
        dlg = Dialogo(f"Revisar alterações — {len(prev['changes'])} cadastro(s) mudam, {prev['unchanged']} sem alteração",
                      self, largura=1300, altura=650)
        dlg.lay.addWidget(texto_mudo("Só o cadastro é atualizado. Competências já geradas, entregas, prazos e comprovantes "
                                     "são preservados."))
        t = _tabela(["Filial", "CNPJ", "Obrigação", "Etapa", "Responsável atual", "Novo responsável", "Prazo (dia)",
                     "Meses após competência"])
        t.setRowCount(len(prev["changes"]))
        for i, m in enumerate(prev["changes"]):
            r = m["before"]
            dia = f"{int(r['day'])} → {m['day']}" if int(r["day"]) != m["day"] else str(m["day"])
            mes = f"{int(r['offset'])} → {m['offset']}" if int(r["offset"]) != m["offset"] else str(m["offset"])
            for c, v in enumerate([r["branch"], r["cnpj"], r["obligation"], r["stage"], r["owner"], m["owner"], dia, mes]):
                t.setItem(i, c, _cell(str(v), "parcial", negrito=(c == 5)))
        _ajustar_colunas(t, largura_max=280)
        dlg.lay.addWidget(t, 1)
        res = {}

        def salvar():
            try:
                res["n"] = apply_import(self.repo, prev, self.actor)
            except Exception as e:                   # noqa: BLE001
                _erro(dlg, e, "Importação")
                return
            dlg.accept()

        dlg.rodape("Salvar alterações do cadastro", salvar)
        if dlg.exec():
            QMessageBox.information(self, "Importação concluída", f"{res['n']} cadastros atualizados para as próximas competências.")
            if ao_salvar:
                ao_salvar()

    def gerar(self) -> None:
        if not self.actor.strip():
            raise ValueError("Usuário não identificado. Saia e entre no sistema novamente.")
        comp = self.competencia()
        rg.month(comp)
        dlg = Dialogo(f"Gerar a competência {comp}", self, largura=520)
        dlg.lay.addWidget(texto_mudo("Usa os responsáveis do cadastro (ou importe um Excel atualizado antes de gerar). "
                                     "Tarefas já existentes não têm o responsável substituído."))
        escolha = {}
        b_imp = QPushButton("Importar Excel de responsáveis e gerar")
        b_imp.setObjectName("btn_secundario")
        b_imp.clicked.connect(lambda: (escolha.update(modo="importar"), dlg.accept()))
        dlg.rodape("Gerar com os responsáveis do cadastro", lambda: (escolha.update(modo="cadastro"), dlg.accept()),
                   extra=[b_imp])
        if not dlg.exec():
            return

        def criar():
            n = self.repo.generate(comp, self.actor)
            self._carregar_competencias(comp)
            QMessageBox.information(self, "Competência", f"{n} etapas geradas com os responsáveis atuais. "
                                    "As existentes foram preservadas.")

        if escolha.get("modo") == "importar":
            self.importar_responsaveis(ao_salvar=criar)
        else:
            criar()

    def backup(self) -> None:
        p, _ = QFileDialog.getSaveFileName(self, "Backup", f"backup_obrigacoes_{rg.today_local():%Y%m%d}.json", "JSON (*.json)")
        if p:
            n = self.repo.backup_json(p)
            QMessageBox.information(self, "Backup", f"{sum(n.values())} registros gravados em {p}.\n"
                                    "Os comprovantes ficam no Supabase (bucket obrigacoes).")
