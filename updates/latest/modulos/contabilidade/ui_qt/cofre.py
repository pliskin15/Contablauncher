"""
ui_qt/cofre.py — Cofre (Prossegur e Brinks) em PyQt6, no padrão do Prisma.

Regras: cofre/prossegur_regras.py, cofre/brinks_regras.py e cofre/comum.py (as mesmas das telas antigas em
prossegur/ e brinks/); dados no Supabase (core/database.py) e memorandos (core/memorando_service.py).

Menu lateral: Prossegur e Brinks, cada um com Painel (grade lojas × dias), Depósitos e Créditos.
O que muda em relação às telas antigas (só apresentação):
    - a grade mostra o resumo do status na própria barra de filtros (com contagens) e explica cada quadrinho ao
      passar o mouse (loja, dia, depósito, crédito, memorando);
    - o detalhe abre como janela do Prisma, com os valores editáveis direto nos campos; ao salvar, o painel
      é atualizado (na Brinks antiga só refletia depois de clicar em Atualizar);
    - Depósitos e Créditos ganham filtro por loja; as consultas ao banco rodam em segundo plano.
"""
from __future__ import annotations

import os
from datetime import datetime

from PyQt6.QtCore import QPoint, QRect, QSize, Qt, QTimer, pyqtSignal
from PyQt6.QtGui import QColor, QFont, QPainter, QPen
from PyQt6.QtWidgets import (QButtonGroup, QComboBox, QDialog, QFileDialog, QFormLayout, QHBoxLayout, QLabel,
                             QLineEdit, QListWidget, QListWidgetItem, QMessageBox, QPushButton, QScrollArea,
                             QStackedWidget, QToolTip, QVBoxLayout, QWidget)

from cofre import brinks_regras, comum, prossegur_regras
from compartilhado.conciliacao.tela_comum import _ajustar_colunas, _btn, _cell, _tabela
from plataforma.ui.estilo import COLORS
from ui_qt.comum import DIREITA, Indicador, Tarefa, brl, cabecalho, texto_mudo

REGRAS = {"brinks": brinks_regras, "prossegur": prossegur_regras}
NOME = {"brinks": "Brinks", "prossegur": "Prossegur"}
COR_STATUS = {"ok": "POSITIVO", "divergente": "ALERTA", "sem_credito": "NEGATIVO", "sem_deposito": "TEXTO_DES"}
EXCEL = "Excel (*.xlsx *.xls);;Todos (*.*)"
CENTRO = Qt.AlignmentFlag.AlignCenter


def _cor(status: str) -> QColor:
    return QColor(COLORS[COR_STATUS.get(status, "TEXTO_DES")])


def _valor_txt(v) -> str:
    try:
        return f"{float(v or 0):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except (TypeError, ValueError):
        return "0,00"


# ─────────────────────────────────────────────────────────────────────────────
# Grade lojas × dias
# ─────────────────────────────────────────────────────────────────────────────
class Grade(QWidget):
    clicada = pyqtSignal(dict, str)                 # (linha, data do quadrinho)
    CHIP_W, CHIP_H, PAD_X, PAD_Y, TOPO, ESQ = 30, 20, 4, 5, 34, 96

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setMouseTracking(True)
        self.datas: list[str] = []
        self.lojas: list[str] = []
        self.celulas: dict = {}
        self.loja_uf: dict[str, str] = {}
        self._sobre: tuple[int, int] | None = None
        self.mensagem = "Carregando…"

    def definir(self, datas, lojas, celulas, loja_uf) -> None:
        self.datas, self.lojas, self.celulas, self.loja_uf = datas, lojas, celulas, loja_uf
        self.mensagem = "" if (datas and lojas) else "Nenhum dado para exibir."
        self.updateGeometry()
        self.adjustSize()
        self.update()

    def _passo(self):
        return self.CHIP_W + 2 * self.PAD_X, self.CHIP_H + 2 * self.PAD_Y

    def sizeHint(self) -> QSize:
        cw, rh = self._passo()
        if self.mensagem:
            return QSize(400, 160)
        return QSize(self.ESQ + len(self.datas) * cw + 16, self.TOPO + len(self.lojas) * rh + 12)

    minimumSizeHint = sizeHint

    def _celula_em(self, pos: QPoint) -> tuple[int, int] | None:
        if self.mensagem:
            return None
        cw, rh = self._passo()
        j, i = (pos.x() - self.ESQ) // cw, (pos.y() - self.TOPO) // rh
        if pos.x() < self.ESQ or pos.y() < self.TOPO or not (0 <= i < len(self.lojas)) or not (0 <= j < len(self.datas)):
            return None
        return i, j

    def paintEvent(self, _ev) -> None:                # noqa: N802
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        if self.mensagem:
            p.setPen(QColor(COLORS["TEXTO_SEC"]))
            p.drawText(self.rect(), CENTRO, self.mensagem)
            return
        cw, rh = self._passo()
        largura = self.ESQ + len(self.datas) * cw
        f = QFont(self.font())
        f.setPointSizeF(max(7.5, f.pointSizeF() - 1.5))
        p.setFont(f)
        hoje = datetime.now().strftime("%d/%m/%Y")
        for j, data in enumerate(self.datas):
            x = self.ESQ + j * cw
            try:
                fds = datetime.strptime(data, "%d/%m/%Y").weekday() >= 5
            except ValueError:
                fds = False
            p.setPen(QColor(COLORS["ACENTO"] if data == hoje else COLORS["TEXTO_DES" if fds else "TEXTO_SEC"]))
            p.drawText(QRect(x, 0, cw, self.TOPO - 4), CENTRO, data[:5])
        p.setPen(QPen(QColor(COLORS["BORDA"]), 1))
        p.drawLine(0, self.TOPO - 1, largura, self.TOPO - 1)
        for i, loja in enumerate(self.lojas):
            y = self.TOPO + i * rh
            if i % 2:
                p.fillRect(QRect(0, y, largura, rh), QColor(COLORS["PAINEL_ALT"]))
            uf = self.loja_uf.get(str(loja), "")
            p.setPen(QColor(COLORS["TEXTO_SEC"]))
            p.drawText(QRect(8, y, self.ESQ - 10, rh), Qt.AlignmentFlag.AlignVCenter,
                       f"L{loja}" + (f" ({uf})" if uf else ""))
            for j, data in enumerate(self.datas):
                r = QRect(self.ESQ + j * cw + self.PAD_X, y + self.PAD_Y, self.CHIP_W, self.CHIP_H)
                cel = self.celulas.get((data, loja))
                if cel is None:
                    p.setPen(QPen(QColor(COLORS["BORDA"]), 1))
                    p.setBrush(QColor(COLORS["SURFACE2"]))
                else:
                    cor = _cor(cel[1])
                    if self._sobre == (i, j):
                        cor = cor.darker(125)
                    p.setPen(Qt.PenStyle.NoPen)
                    p.setBrush(cor)
                p.drawRoundedRect(r, 4, 4)

    def mouseMoveEvent(self, ev) -> None:            # noqa: N802
        c = self._celula_em(ev.position().toPoint())
        if c != self._sobre:
            self._sobre = c
            self.update()
        cel = self.celulas.get((self.datas[c[1]], self.lojas[c[0]])) if c else None
        self.setCursor(Qt.CursorShape.PointingHandCursor if cel else Qt.CursorShape.ArrowCursor)
        if cel:
            l, st = cel
            texto = (f"<b>Loja {l['loja']} · {self.datas[c[1]]}</b><br>{comum.STATUS_LABEL[st]}<br>"
                     f"Depósito: {brl(l.get('total_deposito'))}<br>Memorando: {brl(l.get('memo_remessa'))}<br>"
                     f"Crédito: {brl(l.get('total_credito'))} em {l.get('data_credito_esperada') or '—'}")
            if l.get("observacao"):
                texto += f"<br><i>{l['observacao']}</i>"
            QToolTip.showText(ev.globalPosition().toPoint(), texto, self)
        else:
            QToolTip.hideText()

    def leaveEvent(self, _ev) -> None:               # noqa: N802
        self._sobre = None
        self.update()

    def mousePressEvent(self, ev) -> None:           # noqa: N802
        c = self._celula_em(ev.position().toPoint())
        if c and ev.button() == Qt.MouseButton.LeftButton:
            cel = self.celulas.get((self.datas[c[1]], self.lojas[c[0]]))
            if cel:
                self.clicada.emit(cel[0], self.datas[c[1]])


# ─────────────────────────────────────────────────────────────────────────────
# Detalhe (ajuste manual)
# ─────────────────────────────────────────────────────────────────────────────
class CampoValor(QLineEdit):
    """Valor em reais editável; texto inválido volta ao valor anterior (regra da tela antiga)."""
    mudou = pyqtSignal()

    def __init__(self, valor: float, parent=None):
        super().__init__(parent)
        self.valor = float(valor or 0.0)
        self.setAlignment(DIREITA)
        self.setText(_valor_txt(self.valor))
        self.editingFinished.connect(self._fim)

    def _fim(self) -> None:
        self.valor = comum.ler_valor(self.text(), self.valor)
        self.setText(_valor_txt(self.valor))
        self.mudou.emit()

    def definir(self, v: float) -> None:
        self.valor = float(v or 0.0)
        self.setText(_valor_txt(self.valor))


class ListaLancamentos(QDialog):
    def __init__(self, titulo: str, colunas: list[tuple[str, str]], linhas: list[dict], parent=None):
        super().__init__(parent)
        self.setWindowTitle(titulo)
        self.resize(760, 420)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 14, 16, 12)
        lb = QLabel(titulo)
        lb.setObjectName("grupo_titulo")
        lay.addWidget(lb)
        t = _tabela([c for _, c in colunas])
        t.setRowCount(len(linhas))
        total = 0.0
        for i, l in enumerate(linhas):
            for c, (k, _) in enumerate(colunas):
                v = l.get(k, "")
                if k == "valor":
                    total += float(v or 0)
                    t.setItem(i, c, _cell(brl(float(v or 0)), "ignorado", alinhamento=DIREITA))
                else:
                    t.setItem(i, c, _cell("" if v is None else v, "ignorado"))
        _ajustar_colunas(t, largura_max=280)
        lay.addWidget(t, 1)
        rod = QHBoxLayout()
        rod.addWidget(texto_mudo(f"{len(linhas)} lançamento(s)"))
        rod.addStretch(1)
        tot = QLabel(f"Total: {brl(total)}")
        tot.setObjectName("grupo_titulo")
        rod.addWidget(tot)
        lay.addLayout(rod)


class DetalheDialog(QDialog):
    """Detalhe de um quadrinho: depósito × memorando, depósito × crédito, status e observação."""

    def __init__(self, transportadora: str, linha: dict, data_clicada: str | None = None, parent=None):
        super().__init__(parent)
        self.t = transportadora
        self.r = REGRAS[transportadora]
        self.linha = linha
        pross = transportadora == "prossegur"
        self.data_exibida = (data_clicada or linha["data_deposito"]) if pross else linha["data_deposito"]
        self.intermediario = pross and data_clicada is not None and data_clicada != linha.get("data_deposito")
        if pross:
            dep, memo = self.r.valores_dia(linha, data_clicada)
        else:
            dep, memo = linha.get("total_deposito", 0.0), linha.get("memo_remessa") or 0.0
        self.setWindowTitle(f"Loja {linha['loja']} · {self.data_exibida}")
        self.setMinimumWidth(500)
        self._montar(dep, memo)
        if pross:
            self._recalcular()                       # a Prossegur recalcula com dep/memo do dia clicado
        else:
            self._mostrar(linha["status"], linha.get("dif_dep_memo", 0.0) or 0.0, linha.get("dif_dep_cred", 0.0) or 0.0)

    def _secao(self, f: QFormLayout, txt: str) -> None:
        lb = QLabel(txt)
        lb.setObjectName("label_sec")
        f.addRow(lb)

    def _montar(self, dep: float, memo: float) -> None:
        l = self.linha
        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 14, 18, 14)
        lay.setSpacing(10)
        topo = QHBoxLayout()
        tt = QLabel(f"Loja {l['loja']}  ·  {self.data_exibida}")
        tt.setObjectName("tela_titulo")
        topo.addWidget(tt)
        topo.addStretch(1)
        self.lbl_status = QLabel()
        topo.addWidget(self.lbl_status)
        lay.addLayout(topo)

        f = QFormLayout()
        f.setVerticalSpacing(6)
        f.setHorizontalSpacing(16)
        f.addRow("Data depósito", QLabel(self.data_exibida))
        self.data_cred = QLineEdit(l.get("data_credito_esperada", "") or "")
        self.data_cred.setPlaceholderText("DD/MM/AAAA")
        self._data_ant = self.data_cred.text()
        self.data_cred.editingFinished.connect(self._data_mudou)
        f.addRow("Data crédito esperada", self.data_cred)
        if self.t == "brinks" and l.get("grupo_size", 1) > 1:
            f.addRow(f"Depósito ({l['data_deposito']})", QLabel(brl(l["total_deposito"])))
            f.addRow(f"Total grupo ({l['grupo_size']} dias)", QLabel(brl(l.get("total_deposito_grupo", l["total_deposito"]))))

        self._secao(f, "Depósito × Memorando")
        self.dep = CampoValor(dep)
        self.memo = CampoValor(memo)
        rot_dep = "Total depósito (dia)" if self.t == "prossegur" else (
            "Total depósito" if l.get("grupo_size", 1) == 1 else f"Depósito ({l['data_deposito']})")
        if self.t == "prossegur":
            linha_dep = QHBoxLayout()
            linha_dep.addWidget(self.dep, 1)
            b = _btn("Ver lançamentos")
            b.setObjectName("btn_secundario")
            b.clicked.connect(self._ver_dia)
            linha_dep.addWidget(b)
            f.addRow(rot_dep, linha_dep)
        else:
            f.addRow(rot_dep, self.dep)
        f.addRow("Memorando (remessa)", self.memo)
        self.lbl_dif_memo = QLabel()
        f.addRow("Diferença dep × memo", self.lbl_dif_memo)

        self._secao(f, "Depósito (corte 16h) × Crédito" if self.t == "prossegur" else "Depósito × Crédito")
        if self.t == "prossegur":
            self.dep_cred = CampoValor(l.get("total_deposito_cred", l.get("total_deposito", 0.0)))
            linha_dc = QHBoxLayout()
            linha_dc.addWidget(self.dep_cred, 1)
            b = _btn("Ver depósitos do grupo")
            b.setObjectName("btn_secundario")
            b.clicked.connect(self._ver_grupo)
            linha_dc.addWidget(b)
            f.addRow("Depósito (ajust. 16h)", linha_dc)
            self.dep_cred.mudou.connect(self._recalcular)
        self.cred = CampoValor(l.get("total_credito", 0.0))
        f.addRow("Total crédito", self.cred)
        self.lbl_dif_cred = QLabel()
        f.addRow("Diferença dep × crédito", self.lbl_dif_cred)
        for c in (self.dep, self.memo, self.cred):
            c.mudou.connect(self._recalcular)
        lay.addLayout(f)

        lay.addWidget(texto_mudo("Observações"))
        self.obs = QLineEdit(l.get("observacao", "") or "")
        self.obs.setMaxLength(150)
        self.lbl_chars = texto_mudo("")
        self.obs.textChanged.connect(lambda t: self.lbl_chars.setText(f"{len(t)}/150"))
        self.lbl_chars.setText(f"{len(self.obs.text())}/150")
        lay.addWidget(self.obs)
        lay.addWidget(self.lbl_chars, 0, Qt.AlignmentFlag.AlignRight)
        bts = QHBoxLayout()
        bts.addStretch(1)
        cancelar = _btn("Cancelar")
        cancelar.setObjectName("btn_secundario")
        cancelar.clicked.connect(self.reject)
        salvar = _btn("Salvar alterações", largura=150)
        salvar.clicked.connect(self.salvar)
        bts.addWidget(cancelar)
        bts.addWidget(salvar)
        lay.addLayout(bts)

    def _mostrar(self, status: str, dif_memo: float, dif_cred: float) -> None:
        self.status, self.dif_memo, self.dif_cred = status, dif_memo, dif_cred
        self.lbl_dif_memo.setText(comum.fmt_dif(dif_memo))
        self.lbl_dif_cred.setText(comum.fmt_dif(dif_cred))
        self.lbl_status.setText(comum.STATUS_LABEL[status])
        self.lbl_status.setObjectName({"ok": "chip_ok", "sem_credito": "chip_ruim"}.get(status, "chip_neutro"))
        self.lbl_status.setStyleSheet(f"color: {COLORS[COR_STATUS[status]]}; font-weight: 600;")
        self.lbl_status.style().unpolish(self.lbl_status)
        self.lbl_status.style().polish(self.lbl_status)

    def _recalcular(self) -> None:
        if self.t == "prossegur":
            self._mostrar(*self.r.recalcular(self.dep.valor, self.dep_cred.valor, self.cred.valor, self.memo.valor,
                                             self.intermediario))
        else:
            self._mostrar(*self.r.recalcular(self.dep.valor, self.cred.valor, self.memo.valor))

    def _data_mudou(self) -> None:
        txt = self.data_cred.text().strip()
        if not comum.data_valida(txt):
            self.data_cred.setText(self._data_ant)  # mantém o valor anterior
            return
        self.data_cred.setText(txt)
        if txt != self._data_ant and self.t == "prossegur":
            self.cred.definir(self.r.credito_na_data(txt, str(self.linha["loja"])))
            self._recalcular()
        self._data_ant = txt

    def _ver_dia(self) -> None:
        loja, data = self.linha["loja"], self.linha["data_deposito"]
        ListaLancamentos(f"Lançamentos — Loja {loja} — {data}", [("data_hora", "Data / hora"), ("valor", "Valor")],
                         self.r.lancamentos_dia(loja, data), self).exec()

    def _ver_grupo(self) -> None:
        ListaLancamentos(f"Depósitos do grupo — Loja {self.linha['loja']}",
                         [("data_deposito", "Data depósito"), ("valor", "Valor")],
                         self.linha.get("depositos_ajust") or [], self).exec()

    def salvar(self) -> None:
        try:
            if self.t == "prossegur":
                self.r.salvar_ajuste(self.linha, self.data_exibida, self.dep.valor, self.dep_cred.valor,
                                     self.cred.valor, self.memo.valor, self.status, self.dif_memo, self.dif_cred,
                                     self.obs.text(), self.data_cred.text())
            else:
                self.r.salvar_ajuste(self.linha, self.dep.valor, self.cred.valor, self.memo.valor, self.status,
                                     self.dif_memo, self.dif_cred, self.obs.text(), self.data_cred.text())
        except Exception as e:                       # noqa: BLE001 — a mensagem vai para o usuário
            QMessageBox.critical(self, "Cofre", f"Não foi possível salvar o ajuste.\n\n{e}")
            return
        self.accept()


# ─────────────────────────────────────────────────────────────────────────────
# Painel de conciliação
# ─────────────────────────────────────────────────────────────────────────────
class PainelConciliacao(QWidget):
    FILTROS = [("todos", "Todos"), ("ok", "OK"), ("divergente", "Divergente"), ("sem_credito", "Sem crédito")]

    def __init__(self, transportadora: str, parent=None):
        super().__init__(parent)
        self.t = transportadora
        self.r = REGRAS[transportadora]
        self.linhas: list[dict] = []
        self.exibidas: list[dict] = []
        self._tarefa: Tarefa | None = None
        self.loja_uf = comum.loja_uf()
        self._montar()
        self.atualizar()

    def _montar(self) -> None:
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(10)
        tit = QLabel(f"Painel de conciliação — {NOME[self.t]}")
        tit.setObjectName("grupo_titulo")
        lay.addWidget(tit)
        expl = ("Depósitos (com corte das 16h) somados até igualar cada crédito; depósito × memorando dia a dia."
                if self.t == "prossegur" else
                "Depósitos agrupados pelo dia de crédito esperado (próximo dia útil); verde quando depósito, "
                "memorando e crédito batem.")
        lay.addWidget(texto_mudo(expl))

        f1 = QHBoxLayout()
        f1.setSpacing(6)
        self.btn_atualizar = _btn("Atualizar", largura=110)
        self.btn_atualizar.clicked.connect(self.atualizar)
        f1.addWidget(self.btn_atualizar)
        f1.addSpacing(10)
        self.grupo_status = QButtonGroup(self)
        self.botoes_status: dict[str, QPushButton] = {}
        for chave, rot in self.FILTROS:
            b = QPushButton(rot)
            b.setObjectName("btn_secundario")
            b.setCheckable(True)
            b.setFixedHeight(32)
            b.setChecked(chave == "todos")
            b.setProperty("chave", chave)
            self.grupo_status.addButton(b)
            self.botoes_status[chave] = b
            f1.addWidget(b)
        self.grupo_status.buttonToggled.connect(lambda _b, m: m and self.aplicar_filtro())
        f1.addSpacing(10)
        self.cmb_uf = QComboBox()
        self.cmb_uf.addItems(["Todas"] + sorted(set(self.loja_uf.values())))
        self.cmb_mes = QComboBox()
        self.cmb_mes.addItems(["Todos"] + [f"{n:02d} – {comum.MESES_PT[n]}" for n in range(1, 13)])
        self.cmb_ano = QComboBox()
        self.cmb_ano.addItem("Todos")
        for rot, cmb in (("Regional", self.cmb_uf), ("Mês", self.cmb_mes), ("Ano", self.cmb_ano)):
            f1.addWidget(texto_mudo(rot))
            cmb.currentIndexChanged.connect(self.aplicar_filtro)
            f1.addWidget(cmb)
        f1.addStretch(1)
        lay.addLayout(f1)

        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {"total": Indicador("Registros"), "ok": Indicador("OK"), "divergente": Indicador("Divergentes"),
                    "sem_credito": Indicador("Sem crédito"), "sem_deposito": Indicador("Sem depósito")}
        for i in self.ind.values():
            kp.addWidget(i, 1)
        lay.addLayout(kp)

        self.grade = Grade()
        self.grade.clicada.connect(self._abrir_detalhe)
        rol = QScrollArea()
        rol.setWidget(self.grade)
        rol.setWidgetResizable(False)
        rol.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)
        rol.setObjectName("card")
        lay.addWidget(rol, 1)

        leg = QHBoxLayout()
        leg.setSpacing(14)
        for st in comum.STATUS:
            ponto = QLabel()
            ponto.setFixedSize(12, 12)
            ponto.setStyleSheet(f"background: {COLORS[COR_STATUS[st]]}; border-radius: 3px;")
            leg.addWidget(ponto)
            leg.addWidget(texto_mudo(comum.STATUS_LABEL[st].split("  ", 1)[-1]))
        leg.addStretch(1)
        self.lbl_info = texto_mudo("Clique num quadrado para ver e ajustar")
        leg.addWidget(self.lbl_info)
        lay.addLayout(leg)

    # ------------------------------------------------------------------ dados
    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def atualizar(self) -> None:
        if self.ocupado():
            return
        self.btn_atualizar.setEnabled(False)
        self.btn_atualizar.setText("Atualizando…")
        self.grade.mensagem = "Conciliando…"
        self.grade.update()
        t = Tarefa(self.r.conciliar, self)
        t.pronto.connect(self._pronto)
        t.falhou.connect(self._falhou)
        t.finished.connect(self._fim)
        self._tarefa = t
        t.start()

    def _fim(self) -> None:
        self._tarefa = None
        self.btn_atualizar.setEnabled(True)
        self.btn_atualizar.setText("Atualizar")

    def _falhou(self, msg: str) -> None:
        self.grade.definir([], [], {}, self.loja_uf)
        self.grade.mensagem = "Não foi possível conciliar."
        QMessageBox.critical(self, f"Cofre — {NOME[self.t]}", msg)

    def _pronto(self, linhas: list[dict]) -> None:
        self.linhas = linhas
        atual = self.cmb_ano.currentText()
        self.cmb_ano.blockSignals(True)
        self.cmb_ano.clear()
        opcoes = ["Todos"] + self.r.anos(linhas)
        self.cmb_ano.addItems(opcoes)
        self.cmb_ano.setCurrentText(atual if atual in opcoes else "Todos")
        self.cmb_ano.blockSignals(False)
        self.aplicar_filtro()

    def filtros(self) -> tuple[str, str, int | None, int | None]:
        st = self.grupo_status.checkedButton().property("chave")
        mes = None if self.cmb_mes.currentIndex() <= 0 else self.cmb_mes.currentIndex()
        ano = None if self.cmb_ano.currentText() in ("", "Todos") else int(self.cmb_ano.currentText())
        return st, self.cmb_uf.currentText() or "Todas", mes, ano

    def aplicar_filtro(self, *_) -> None:
        st, uf, mes, ano = self.filtros()
        exibir = self.r.filtrar(self.linhas, st, uf, mes, ano, self.loja_uf)
        if self.t == "prossegur":
            if mes is None:                          # sem mês escolhido: mostra os dias do mês atual
                hoje = datetime.now()
                mes, ano = hoje.month, hoje.year
            extras = comum.datas_mes(mes, ano)
            contagem = comum.contar(exibir)          # Prossegur: contagem do que está filtrado
        else:
            extras = comum.datas_mes(mes, ano) if mes else None
            contagem = comum.contar(self.linhas)     # Brinks: contagem de todos os registros
        self.exibidas = exibir
        if not exibir and not extras:
            self.grade.definir([], [], {}, self.loja_uf)
        else:
            self.grade.definir(*comum.montar_grade(exibir, extras, por_grupo=self.t == "prossegur"), self.loja_uf)
        for k, i in self.ind.items():
            i.definir(contagem[k], ruim=k in ("divergente", "sem_credito") and contagem[k] > 0)
        for chave, b in self.botoes_status.items():
            rot = dict(self.FILTROS)[chave]
            b.setText(rot if chave == "todos" else f"{rot} ({contagem[chave]})")

    def _abrir_detalhe(self, linha: dict, data: str) -> None:
        try:
            dlg = DetalheDialog(self.t, linha, data if self.t == "prossegur" else None, self)
        except Exception as e:                       # noqa: BLE001 — consulta ao banco falhou
            QMessageBox.critical(self, "Cofre", f"Não foi possível abrir o detalhe.\n\n{e}")
            return
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self.atualizar()


# ─────────────────────────────────────────────────────────────────────────────
# Depósitos e Créditos
# ─────────────────────────────────────────────────────────────────────────────
class PainelTabela(QWidget):
    """Base de Depósitos/Créditos: importar planilha, tabela do banco, total e filtro por loja."""
    TITULO = ""
    COLUNAS: list[tuple[str, str]] = []
    RODAPE = ""

    def __init__(self, transportadora: str, parent=None):
        super().__init__(parent)
        self.t = transportadora
        self.r = REGRAS[transportadora]
        self.dados: list[dict] = []
        self._tarefa: Tarefa | None = None
        self._montar()
        self.carregar()

    def _montar(self) -> None:
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(10)
        tit = QLabel(f"{self.TITULO} — {NOME[self.t]}")
        tit.setObjectName("grupo_titulo")
        lay.addWidget(tit)
        bar = QHBoxLayout()
        bar.setSpacing(8)
        self.btn_importar = _btn("Importar planilha…", largura=150)
        self.btn_importar.clicked.connect(self.importar)
        bar.addWidget(self.btn_importar)
        self._botoes_extras(bar)
        self.lbl_info = texto_mudo("Dados carregados do banco")
        bar.addWidget(self.lbl_info, 1)
        self.filtro = QLineEdit()
        self.filtro.setPlaceholderText("Filtrar loja")
        self.filtro.setFixedWidth(130)
        self.filtro.textChanged.connect(self._preencher)
        bar.addWidget(self.filtro)
        self.ind_total = Indicador("Total geral")
        bar.addWidget(self.ind_total)
        lay.addLayout(bar)
        self.tabela = _tabela([c for _, c in self.COLUNAS])
        self.tabela.doubleClicked.connect(lambda i: self._duplo_clique(i.row()))
        lay.addWidget(self.tabela, 1)
        lay.addWidget(texto_mudo(self.RODAPE))

    def _botoes_extras(self, bar) -> None:
        pass

    def _buscar(self) -> list[dict]:
        raise NotImplementedError

    def _importar_arquivo(self, caminho: str):
        raise NotImplementedError

    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def _rodar(self, fn, ao_pronto) -> None:
        if self.ocupado():
            return
        self.btn_importar.setEnabled(False)
        t = Tarefa(fn, self)
        t.pronto.connect(ao_pronto)
        t.falhou.connect(self._falhou)
        t.finished.connect(self._fim)
        self._tarefa = t
        t.start()

    def _fim(self) -> None:
        self._tarefa = None
        self.btn_importar.setEnabled(True)

    def _falhou(self, msg: str) -> None:
        self.lbl_info.setText(f"⚠  {msg.splitlines()[0] if msg else 'Erro'}")
        QMessageBox.critical(self, f"{self.TITULO} — {NOME[self.t]}", msg)

    def carregar(self) -> None:
        self._rodar(self._buscar, self._carregado)

    def _carregado(self, dados: list[dict]) -> None:
        self.dados = dados
        self._preencher()

    def _visiveis(self) -> list[tuple[int, dict]]:
        f = self.filtro.text().strip().lower()
        return [(i, d) for i, d in enumerate(self.dados) if not f or f == str(d.get("loja") or "—").lower()]

    def _preencher(self, *_) -> None:
        vis = self._visiveis()
        t = self.tabela
        t.setRowCount(len(vis))
        total = 0.0
        for r, (i, d) in enumerate(vis):
            for c, (k, _) in enumerate(self.COLUNAS):
                v = d.get(k)
                if k in ("total", "debito"):
                    total += float(v or 0)
                    it = _cell(brl(v), "ignorado", alinhamento=DIREITA)
                else:
                    it = _cell("—" if v in (None, "") else v, "ignorado", alinhamento=CENTRO)
                if c == 0:
                    it.setData(Qt.ItemDataRole.UserRole, i)
                t.setItem(r, c, it)
        _ajustar_colunas(t, largura_max=260)
        self.ind_total.definir(brl(total))

    def _duplo_clique(self, linha: int) -> None:
        pass

    def importar(self) -> None:
        caminho, _ = QFileDialog.getOpenFileName(self, f"Selecionar planilha — {NOME[self.t]} {self.TITULO}", "",
                                                 self.FILTRO_ARQ)
        if caminho:
            self.lbl_info.setText("Importando…")
            self._rodar(lambda: self._importar_arquivo(caminho), self._importado)

    FILTRO_ARQ = EXCEL

    def _importado(self, r) -> None:
        if r.get("erro_colunas"):
            self.lbl_info.setText("Dados carregados do banco")
            QMessageBox.critical(self, "Colunas não encontradas", r["erro_colunas"])
            return
        if r.get("vazio"):
            self.lbl_info.setText("Dados carregados do banco")
            QMessageBox.warning(self, "Nenhum lançamento encontrado", r["vazio"])
            return
        self.lbl_info.setText(comum.mensagem_importacao(r["inseridos"], r["ignorados"], len(r.get("nao_mapeados", ()))))
        if r.get("nao_mapeados"):
            QMessageBox.warning(self, "Cofres sem mapeamento",
                                "Os seguintes nomes de cofre não foram encontrados no JSON:\n\n"
                                + "\n".join(sorted(r["nao_mapeados"])) + "\n\nVerifique o arquivo codigos_cofres.json.")
        QTimer.singleShot(0, self.carregar)


class PainelDepositos(PainelTabela):
    TITULO = "Depósitos"
    COLUNAS = [("data_corte", "Data do depósito"), ("loja", "Loja"), ("qtd", "Qtd."), ("total", "Valor total do dia")]
    RODAPE = "Duplo clique em uma linha mostra os lançamentos do dia."

    def __init__(self, transportadora: str, parent=None):
        if transportadora == "prossegur":
            self.FILTRO_ARQ = "Excel (*.xlsx *.xls);;CSV (*.csv);;Todos (*.*)"
        super().__init__(transportadora, parent)

    def _botoes_extras(self, bar) -> None:
        if self.t == "prossegur":
            b = _btn("Remapear lojas")
            b.setObjectName("btn_secundario")
            b.setToolTip("Aplica o codigos_cofres.json atual aos depósitos gravados sem loja")
            b.clicked.connect(self.remapear)
            bar.addWidget(b)

    def _buscar(self) -> list[dict]:
        from core import database as db
        return db.get_resumo_depositos_prossegur() if self.t == "prossegur" else db.get_resumo_depositos_brinks()

    def _importar_arquivo(self, caminho: str) -> dict:
        from core import database as db
        try:
            if self.t == "prossegur":
                registros, nao = self.r.ler_depositos(caminho)
            else:
                registros, nao = self.r.ler_depositos(caminho), set()
        except comum.ColunasFaltando as e:
            return {"erro_colunas": str(e)}
        ins_fn = db.insert_depositos_prossegur if self.t == "prossegur" else db.insert_depositos_brinks
        inseridos, ignorados = ins_fn(registros, os.path.basename(caminho))
        return {"inseridos": inseridos, "ignorados": ignorados, "nao_mapeados": nao}

    def remapear(self) -> None:
        def feito(n):
            if n is None:
                QMessageBox.warning(self, "Mapa vazio", "Nenhum mapeamento encontrado no JSON.\n"
                                                        "Verifique o arquivo codigos_cofres.json.")
                return
            self.lbl_info.setText(f"✔  {n} registro(s) remapeado(s)")
            QTimer.singleShot(0, self.carregar)
        self._rodar(self.r.remapear_lojas, feito)

    def _duplo_clique(self, linha: int) -> None:
        it = self.tabela.item(linha, 0)
        if it is None:
            return
        d = self.dados[it.data(Qt.ItemDataRole.UserRole)]
        from core import database as db
        try:
            if self.t == "prossegur":
                loja = d["loja"] or "—"
                lanc = db.get_lancamentos_dia_prossegur(d["data_corte"], loja)
                cols = [("data_hora", "Data / hora"), ("tipo", "Tipo"), ("valor", "Montante"),
                        ("nome_cofre", "Nome do cofre"), ("depositante", "Depositante"), ("cliente", "Cliente")]
            else:
                loja = d["loja"]
                lanc = [{**x, "data_inclusao": x.get("data_inclusao", x.get("inclusao", ""))}
                        for x in db.get_lancamentos_dia_brinks(d["data_corte"], d["nr_serial"])]
                cols = [("data_inclusao", "Data de inclusão"), ("valor", "Valor"), ("depositante", "Depositante")]
        except Exception as e:                       # noqa: BLE001
            QMessageBox.critical(self, "Depósitos", f"Não foi possível buscar os lançamentos.\n\n{e}")
            return
        ListaLancamentos(f"Depósitos {NOME[self.t]} — Loja {loja} — {d['data_corte']}", cols, lanc, self).exec()


class PainelCreditos(PainelTabela):
    TITULO = "Créditos"
    COLUNAS = [("data", "Data"), ("loja", "Loja"), ("debito", "Débito")]
    RODAPE = 'Razão Modelo I: só os lançamentos "NOSSO DEPOSITO - LOJA.XX".'

    def _buscar(self) -> list[dict]:
        from core import database as db
        return db.get_creditos_prossegur() if self.t == "prossegur" else db.get_creditos_brinks()

    def _importar_arquivo(self, caminho: str) -> dict:
        from core import database as db
        try:
            registros = comum.ler_creditos(caminho)
        except comum.ColunasFaltando as e:
            return {"erro_colunas": str(e)}
        if not registros:
            return {"vazio": 'Nenhuma linha com "NOSSO DEPOSITO - LOJA.XX" foi encontrada.'}
        ins_fn = db.insert_creditos_prossegur if self.t == "prossegur" else db.insert_creditos_brinks
        inseridos, ignorados = ins_fn(registros)
        return {"inseridos": inseridos, "ignorados": ignorados}


# ─────────────────────────────────────────────────────────────────────────────
# Tela
# ─────────────────────────────────────────────────────────────────────────────
class TelaCofre(QWidget):
    voltar = pyqtSignal()
    MENU = [("prossegur", None), ("prossegur", "Painel"), ("prossegur", "Depósitos"), ("prossegur", "Créditos"),
            ("brinks", None), ("brinks", "Painel"), ("brinks", "Depósitos"), ("brinks", "Créditos")]

    def __init__(self, parent=None):
        super().__init__(parent)
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(10)
        raiz.addLayout(cabecalho("Cofre", "Conciliação dos cofres Prossegur e Brinks — depósitos, memorandos e "
                                 "créditos", self.voltar.emit))
        corpo = QHBoxLayout()
        corpo.setSpacing(16)
        self.menu = QListWidget()
        self.menu.setObjectName("menu_lateral")
        self.menu.setFixedWidth(190)
        for transp, item in self.MENU:
            it = QListWidgetItem(NOME[transp].upper() if item is None else f"   {item}")
            if item is None:
                it.setFlags(Qt.ItemFlag.NoItemFlags)
                f = it.font()
                f.setBold(True)
                f.setPointSizeF(f.pointSizeF() - 1)
                it.setFont(f)
            self.menu.addItem(it)
        corpo.addWidget(self.menu)
        self.pilha = QStackedWidget()
        self.paineis: dict[tuple[str, str], QWidget] = {}
        corpo.addWidget(self.pilha, 1)
        raiz.addLayout(corpo, 1)
        self.menu.currentRowChanged.connect(self._abrir)
        self.menu.setCurrentRow(1)

    def _abrir(self, linha: int) -> None:
        if linha < 0 or self.MENU[linha][1] is None:
            return
        chave = self.MENU[linha]
        if chave not in self.paineis:                # cada painel é montado na primeira vez que é aberto
            transp, item = chave
            p = {"Painel": PainelConciliacao, "Depósitos": PainelDepositos, "Créditos": PainelCreditos}[item](transp)
            self.paineis[chave] = p
            self.pilha.addWidget(p)
        self.pilha.setCurrentWidget(self.paineis[chave])

    def abrir(self, transportadora: str, item: str) -> QWidget:
        self.menu.setCurrentRow(self.MENU.index((transportadora, item)))
        return self.paineis[(transportadora, item)]
