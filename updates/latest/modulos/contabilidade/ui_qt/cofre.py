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
    - Depósitos e Créditos ganham filtro por loja; as consultas ao banco rodam em segundo plano;
    - (dez/2026) Depósitos e Créditos por mês, lançamento a lançamento, com ajuste manual: mudar loja, data e
      valor, ignorar, desfazer e incluir lançamento manual — o importado nunca é sobrescrito (colunas de
      ajuste de tools/supabase_cofre_ajustes.sql) e a conciliação usa o ajustado.
"""
from __future__ import annotations

import os
from datetime import datetime

from PyQt6.QtCore import QPoint, QRect, QSize, Qt, QTimer, pyqtSignal
from PyQt6.QtGui import QColor, QFont, QPainter, QPen
from PyQt6.QtWidgets import (QButtonGroup, QCheckBox, QComboBox, QDialog, QFileDialog, QFormLayout, QHBoxLayout,
                             QLabel, QLineEdit, QListWidget, QListWidgetItem, QMessageBox, QPushButton, QScrollArea,
                             QSplitter, QStackedWidget, QToolTip, QVBoxLayout, QWidget)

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
# Depósitos e Créditos — lançamentos com ajuste manual
# ─────────────────────────────────────────────────────────────────────────────
TABELA_DB = {("brinks", "Depósitos"): "depositos_brinks", ("brinks", "Créditos"): "creditos_brinks",
             ("prossegur", "Depósitos"): "depositos_prossegur", ("prossegur", "Créditos"): "creditos_prossegur"}
SQL_AJUSTES = "tools/supabase_cofre_ajustes.sql"


def _dt(txt) -> datetime:
    try:
        return datetime.strptime(str(txt)[:10].replace("-", "/"), "%d/%m/%Y")
    except ValueError:
        return datetime.min


def _int_loja(v) -> int:
    try:
        return int(str(v))
    except ValueError:
        return 10 ** 6


def _lojas_do_mapa() -> list[str]:
    return sorted({str(e["loja"]) for e in comum.carregar_mapa().get("lojas", [])}, key=_int_loja)


class Lancamento:
    """Uma linha do banco com o ajuste aplicado (o que a conciliação enxerga) e o original."""

    def __init__(self, tabela: str, raw: dict):
        from core import database as db
        self.tabela, self.raw = tabela, raw
        self.col_data, self.col_valor, self.col_hora = db.CAMPOS_LANC[tabela]
        ef = db.efetivo(tabela, raw)
        self.ignorado = ef is None
        ef = ef or raw
        self.id = raw.get("id")
        self.loja = str(ef.get("loja") or "—")
        self.data = str(ef.get(self.col_data) or "")
        self.valor = float(ef.get(self.col_valor) or 0)
        self.loja_orig = str(raw.get("loja") or "—")
        self.data_orig = str(raw.get(self.col_data) or "")
        self.valor_orig = float(raw.get(self.col_valor) or 0)
        self.manual = raw.get("arquivo_origem") == "manual"
        self.ajustado = "original" in ef

    @property
    def marcado(self) -> bool:
        return self.ajustado or self.ignorado or self.manual

    def situacao(self) -> str:
        obs = (self.raw.get("ajuste_obs") or "").strip()
        if self.ignorado:
            partes = ["Ignorado"]
        else:
            partes = []
            if self.loja != self.loja_orig:
                partes.append(f"loja {self.loja_orig} → {self.loja}")
            if self.data != self.data_orig:
                partes.append(f"data {self.data_orig} → {self.data}")
            if abs(self.valor - self.valor_orig) > 0.004:
                partes.append(f"valor {brl(self.valor_orig)} → {brl(self.valor)}")
            if self.manual:
                partes.insert(0, "Lançamento manual")
        txt = " · ".join(partes)
        return f"{txt} — {obs}" if txt and obs else txt

    def status_cor(self) -> str:
        """Cor da linha: amarelo ajustado, vermelho (riscado) ignorado, azul manual, neutro o resto."""
        if self.ignorado:
            return "pendente"
        if self.ajustado:
            return "parcial"
        return "outra_conta" if self.manual else "ignorado"


class EditarLancamentosDialog(QDialog):
    """Muda loja, data e (com um lançamento só) valor; o original continua guardado."""

    def __init__(self, itens: list[Lancamento], lojas: list[str], parent=None):
        super().__init__(parent)
        self.itens = itens
        n = len(itens)
        self.setWindowTitle("Ajustar lançamento" if n == 1 else f"Ajustar {n} lançamentos")
        self.setMinimumWidth(460)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 14, 18, 14)
        lay.setSpacing(10)
        tt = QLabel(self.windowTitle())
        tt.setObjectName("tela_titulo")
        lay.addWidget(tt)
        if n == 1:
            it = itens[0]
            lay.addWidget(texto_mudo(f"Importado: loja {it.loja_orig} · {it.data_orig} · {brl(it.valor_orig)}"))
        else:
            lay.addWidget(texto_mudo(f"{n} lançamentos selecionados · total {brl(sum(i.valor for i in itens))}. "
                                     "Deixe em branco o que não deve mudar."))
        f = QFormLayout()
        f.setVerticalSpacing(8)
        f.setHorizontalSpacing(16)
        lojas_sel = {i.loja for i in itens}
        datas_sel = {i.data for i in itens}
        self.loja = QComboBox()
        self.loja.setEditable(True)
        self.loja.addItems([""] + lojas)
        self.loja.setCurrentText(next(iter(lojas_sel)) if len(lojas_sel) == 1 else "")
        self.loja.lineEdit().setPlaceholderText("várias — manter" if len(lojas_sel) > 1 else "")
        f.addRow("Loja", self.loja)
        self.data = QLineEdit(next(iter(datas_sel)) if len(datas_sel) == 1 else "")
        self.data.setPlaceholderText("várias — manter" if len(datas_sel) > 1 else "DD/MM/AAAA")
        f.addRow("Data", self.data)
        self.valor = None
        if n == 1:
            self.valor = CampoValor(itens[0].valor)
            f.addRow("Valor", self.valor)
        self.obs = QLineEdit(itens[0].raw.get("ajuste_obs") or "" if n == 1 else "")
        self.obs.setMaxLength(200)
        self.obs.setPlaceholderText("Motivo do ajuste (obrigatório)")
        f.addRow("Motivo", self.obs)
        lay.addLayout(f)
        self.lbl_erro = QLabel()
        self.lbl_erro.setStyleSheet(f"color: {COLORS['NEGATIVO']};")
        lay.addWidget(self.lbl_erro)
        bts = QHBoxLayout()
        bts.addStretch(1)
        cancelar = _btn("Cancelar")
        cancelar.setObjectName("btn_secundario")
        cancelar.clicked.connect(self.reject)
        salvar = _btn("Salvar ajuste", largura=130)
        salvar.clicked.connect(self._salvar)
        bts.addWidget(cancelar)
        bts.addWidget(salvar)
        lay.addLayout(bts)
        self.resultado: dict = {}

    def _salvar(self) -> None:
        loja = self.loja.currentText().strip()
        data = self.data.text().strip()
        obs = self.obs.text().strip()
        if loja and not loja.isdigit():
            self.lbl_erro.setText("Loja deve ser o número da loja.")
            return
        if data and not comum.data_valida(data):
            self.lbl_erro.setText("Data inválida — use DD/MM/AAAA.")
            return
        if not obs:
            self.lbl_erro.setText("Informe o motivo do ajuste.")
            return
        if self.valor is not None:
            self.valor._fim()
        self.resultado = {"loja": str(int(loja)) if loja else None, "data": data or None,
                          "valor": None if self.valor is None else self.valor.valor, "obs": obs}
        self.accept()


class NovoLancamentoDialog(QDialog):
    """Lançamento que não veio na importação (fica marcado como manual)."""

    def __init__(self, titulo: str, lojas: list[str], com_hora: bool, parent=None):
        super().__init__(parent)
        self.setWindowTitle(titulo)
        self.setMinimumWidth(420)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 14, 18, 14)
        lay.setSpacing(10)
        tt = QLabel(titulo)
        tt.setObjectName("tela_titulo")
        lay.addWidget(tt)
        f = QFormLayout()
        f.setVerticalSpacing(8)
        self.loja = QComboBox()
        self.loja.setEditable(True)
        self.loja.addItems([""] + lojas)
        f.addRow("Loja", self.loja)
        self.data = QLineEdit()
        self.data.setPlaceholderText("DD/MM/AAAA")
        f.addRow("Data", self.data)
        self.hora = None
        if com_hora:
            self.hora = QLineEdit("12:00")
            self.hora.setPlaceholderText("HH:MM")
            self.hora.setToolTip("A hora entra no crédito previsto (corte do banco)")
            f.addRow("Hora", self.hora)
        self.valor = CampoValor(0.0)
        f.addRow("Valor", self.valor)
        self.obs = QLineEdit()
        self.obs.setMaxLength(200)
        self.obs.setPlaceholderText("Motivo (obrigatório)")
        f.addRow("Motivo", self.obs)
        lay.addLayout(f)
        self.lbl_erro = QLabel()
        self.lbl_erro.setStyleSheet(f"color: {COLORS['NEGATIVO']};")
        lay.addWidget(self.lbl_erro)
        bts = QHBoxLayout()
        bts.addStretch(1)
        cancelar = _btn("Cancelar")
        cancelar.setObjectName("btn_secundario")
        cancelar.clicked.connect(self.reject)
        ok = _btn("Incluir", largura=110)
        ok.clicked.connect(self._salvar)
        bts.addWidget(cancelar)
        bts.addWidget(ok)
        lay.addLayout(bts)
        self.resultado: dict = {}

    def _salvar(self) -> None:
        self.valor._fim()
        loja, data, obs = self.loja.currentText().strip(), self.data.text().strip(), self.obs.text().strip()
        hora = self.hora.text().strip() if self.hora else "12:00"
        try:
            datetime.strptime(hora, "%H:%M")
        except ValueError:
            self.lbl_erro.setText("Hora inválida — use HH:MM.")
            return
        if not loja.isdigit():
            self.lbl_erro.setText("Informe o número da loja.")
            return
        if not comum.data_valida(data):
            self.lbl_erro.setText("Data inválida — use DD/MM/AAAA.")
            return
        if self.valor.valor <= 0:
            self.lbl_erro.setText("Informe o valor.")
            return
        if not obs:
            self.lbl_erro.setText("Informe o motivo.")
            return
        self.resultado = {"loja": str(int(loja)), "data": data, "hora": hora + ":00", "valor": self.valor.valor,
                          "obs": obs}
        self.accept()


class PainelLancamentos(QWidget):
    """Base de Depósitos/Créditos: importar, ver por mês e ajustar lançamento a lançamento.

    O ajuste nunca apaga nem sobrescreve o importado — loja, data e valor ajustados ficam guardados ao lado do
    original (dá para desfazer), e a conciliação passa a usar o ajustado."""
    TITULO = ""
    ITEM = ""                                        # "Depósitos" / "Créditos"
    COLS_LANC: list[tuple[str, str]] = []
    RODAPE = ""
    FILTRO_ARQ = EXCEL
    alterou = pyqtSignal(str)                        # transportadora — o Painel precisa reconciliar

    def __init__(self, transportadora: str, parent=None):
        super().__init__(parent)
        self.t = transportadora
        self.r = REGRAS[transportadora]
        self.tabela_db = TABELA_DB[(transportadora, self.ITEM)]
        self.itens: list[Lancamento] = []
        self.editavel = False
        self._tarefa: Tarefa | None = None
        self._mes_inicial = True
        self._montar()
        self.carregar()

    # ------------------------------------------------------------------ montagem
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
        bar.addSpacing(12)
        hoje = datetime.now()
        self.cmb_mes = QComboBox()
        self.cmb_mes.addItems([f"{n:02d} – {comum.MESES_PT[n]}" for n in range(1, 13)])
        self.cmb_mes.setCurrentIndex(hoje.month - 1)
        self.cmb_ano = QComboBox()
        self.cmb_ano.addItems([str(a) for a in range(hoje.year - 3, hoje.year + 2)])
        self.cmb_ano.setCurrentText(str(hoje.year))
        for rot, cmb in (("Mês", self.cmb_mes), ("Ano", self.cmb_ano)):
            bar.addWidget(texto_mudo(rot))
            cmb.currentIndexChanged.connect(self.carregar)
            bar.addWidget(cmb)
        self.filtro = QLineEdit()
        self.filtro.setPlaceholderText("Filtrar loja")
        self.filtro.setFixedWidth(110)
        self.filtro.textChanged.connect(self._preencher)
        bar.addWidget(self.filtro)
        self.chk_ajustados = QCheckBox("Só ajustados")
        self.chk_ajustados.setToolTip("Mostra só lançamentos ajustados, ignorados ou incluídos à mão")
        self.chk_ajustados.toggled.connect(self._preencher)
        bar.addWidget(self.chk_ajustados)
        bar.addStretch(1)
        self.ind_total = Indicador("Total do mês")
        self.ind_total.setMinimumWidth(190)
        self.ind_qtd = Indicador("Lançamentos")
        self.ind_ajust = Indicador("Ajustados")
        for i in (self.ind_total, self.ind_qtd, self.ind_ajust):
            bar.addWidget(i)
        lay.addLayout(bar)

        self.lbl_info = texto_mudo("Carregando…")
        lay.addWidget(self.lbl_info)
        self.lbl_aviso = QLabel(f"Edição desativada: rode {SQL_AJUSTES} no SQL Editor do Supabase (uma vez) para "
                                "liberar os ajustes.")
        self.lbl_aviso.setWordWrap(True)
        self.lbl_aviso.setStyleSheet(f"color: {COLORS['ALERTA']};")
        self.lbl_aviso.hide()
        lay.addWidget(self.lbl_aviso)

        self.tabela = _tabela([c for _, c in self.COLS_LANC], multisel=True)
        self.tabela.doubleClicked.connect(lambda _i: self.editar())
        self.tabela.itemSelectionChanged.connect(self._selecao)

        acoes = QHBoxLayout()
        acoes.setSpacing(8)
        self.lbl_lanc = QLabel("Lançamentos")
        self.lbl_lanc.setObjectName("label_sec")
        acoes.addWidget(self.lbl_lanc)
        acoes.addStretch(1)
        self.btn_editar = _btn("Ajustar…")
        self.btn_editar.setToolTip("Mudar loja, data ou valor dos lançamentos selecionados (duplo clique também)")
        self.btn_ignorar = _btn("Ignorar")
        self.btn_ignorar.setToolTip("Tira da conciliação sem apagar (lançamento duplicado, estorno…)")
        self.btn_restaurar = _btn("Restaurar")
        self.btn_restaurar.setToolTip("Volta a considerar um lançamento ignorado")
        self.btn_desfazer = _btn("Desfazer ajuste")
        self.btn_desfazer.setToolTip("Volta loja, data e valor ao que foi importado")
        self.btn_novo = _btn("Novo lançamento…")
        self.btn_novo.setToolTip("Incluir um lançamento que não veio na importação")
        for b in (self.btn_editar, self.btn_ignorar, self.btn_restaurar, self.btn_desfazer, self.btn_novo):
            if b is not self.btn_editar:
                b.setObjectName("btn_secundario")
            acoes.addWidget(b)
        self.btn_editar.clicked.connect(self.editar)
        self.btn_ignorar.clicked.connect(lambda: self.ignorar(True))
        self.btn_restaurar.clicked.connect(lambda: self.ignorar(False))
        self.btn_desfazer.clicked.connect(self.desfazer)
        self.btn_novo.clicked.connect(self.novo)

        lanc = QWidget()
        ll = QVBoxLayout(lanc)
        ll.setContentsMargins(0, 0, 0, 0)
        ll.setSpacing(6)
        ll.addLayout(acoes)
        ll.addWidget(self.tabela, 1)
        self._corpo(lay, lanc)
        lay.addWidget(texto_mudo(self.RODAPE))
        self._selecao()

    def _corpo(self, lay, lanc: QWidget) -> None:
        lay.addWidget(lanc, 1)

    def _botoes_extras(self, bar) -> None:
        pass

    # ------------------------------------------------------------------ dados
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
        self._selecao()

    def _falhou(self, msg: str) -> None:
        self.lbl_info.setText(f"⚠  {msg.splitlines()[0] if msg else 'Erro'}")
        QMessageBox.critical(self, f"{self.TITULO} — {NOME[self.t]}", msg)

    def mes_ano(self) -> tuple[int, int]:
        return self.cmb_mes.currentIndex() + 1, int(self.cmb_ano.currentText())

    def carregar(self, *_) -> None:
        from core import database as db
        inicial = self._mes_inicial
        self._mes_inicial = False

        def buscar():
            mes_ano = (db.ultimo_mes(self.tabela_db) if inicial else None) or self.mes_ano()
            return mes_ano, db.ajustes_disponiveis(self.tabela_db), \
                db.listar_lancamentos(self.tabela_db, mes_ano[0], mes_ano[1])
        self.lbl_info.setText("Carregando…")
        self._rodar(buscar, self._carregado)

    def _carregado(self, res) -> None:
        (mes, ano), self.editavel, rows = res
        if (mes, ano) != self.mes_ano():             # mês inicial = último importado
            self.cmb_mes.blockSignals(True)
            self.cmb_ano.blockSignals(True)
            self.cmb_mes.setCurrentIndex(mes - 1)
            if self.cmb_ano.findText(str(ano)) < 0:
                self.cmb_ano.addItem(str(ano))
            self.cmb_ano.setCurrentText(str(ano))
            self.cmb_mes.blockSignals(False)
            self.cmb_ano.blockSignals(False)
        self.lbl_aviso.setVisible(not self.editavel)
        sufixo = f"/{mes:02d}/{ano}"
        itens = [Lancamento(self.tabela_db, r) for r in rows]
        # do mês: pela data que vale; os que saíram do mês por ajuste continuam visíveis (marcados)
        self.itens = [i for i in itens if i.data.endswith(sufixo) or i.data_orig.endswith(sufixo)]
        self.itens.sort(key=lambda i: (_dt(i.data), _int_loja(i.loja), str(i.raw.get(i.col_hora) or ""),
                                       i.id or 0))
        self.lbl_info.setText(f"{comum.MESES_PT[mes]}/{ano} · dados do banco")
        self._preencher()

    def _filtrados(self) -> list[Lancamento]:
        f = self.filtro.text().strip().lower()
        so = self.chk_ajustados.isChecked()
        return [i for i in self.itens
                if (not f or f in (i.loja.lower(), i.loja_orig.lower())) and (not so or i.marcado)]

    def _no_mes(self, i: Lancamento) -> bool:
        mes, ano = self.mes_ano()
        return i.data.endswith(f"/{mes:02d}/{ano}")

    def _indicadores(self, itens: list[Lancamento]) -> None:
        validos = [i for i in itens if not i.ignorado and self._no_mes(i)]
        self.ind_total.definir(brl(sum(i.valor for i in validos)))
        self.ind_qtd.definir(str(len(validos)))
        self.ind_ajust.definir(str(sum(1 for i in itens if i.marcado)))

    def _preencher(self, *_) -> None:
        itens = self._filtrados()
        self._indicadores(itens)
        self._mostrar_lancamentos(itens)

    def _valor_coluna(self, i: Lancamento, k: str):
        if k == "data":
            return i.data
        if k == "loja":
            return i.loja
        if k == "valor":
            return brl(i.valor)
        if k == "situacao":
            return i.situacao()
        if k == "hora":
            return str(i.raw.get(i.col_hora) or "")[11:19]
        v = i.raw.get(k)
        return "—" if v in (None, "") else v

    def _mostrar_lancamentos(self, itens: list[Lancamento]) -> None:
        self.visiveis = itens
        t = self.tabela
        t.setRowCount(len(itens))
        for r, i in enumerate(itens):
            cor = i.status_cor()
            for c, (k, _) in enumerate(self.COLS_LANC):
                it = _cell(self._valor_coluna(i, k), cor,
                           alinhamento=DIREITA if k == "valor" else (CENTRO if k in ("data", "loja", "hora") else None))
                if i.ignorado:
                    fnt = it.font()
                    fnt.setStrikeOut(k != "situacao")
                    it.setFont(fnt)
                if i.marcado:
                    it.setToolTip(i.situacao() or "")
                t.setItem(r, c, it)
        _ajustar_colunas(t, largura_max=320)
        self.lbl_lanc.setText(f"Lançamentos ({len(itens)})")
        self._selecao()

    def selecionados(self) -> list[Lancamento]:
        linhas = sorted({ix.row() for ix in self.tabela.selectionModel().selectedRows()})
        return [self.visiveis[r] for r in linhas if r < len(getattr(self, "visiveis", []))]

    def _selecao(self) -> None:
        sel = self.selecionados() if hasattr(self, "visiveis") else []
        livre = self.editavel and not self.ocupado()
        self.btn_editar.setEnabled(livre and bool(sel) and not any(i.ignorado for i in sel))
        self.btn_ignorar.setEnabled(livre and any(not i.ignorado for i in sel))
        self.btn_restaurar.setEnabled(livre and any(i.ignorado for i in sel))
        self.btn_desfazer.setEnabled(livre and any(i.ajustado or i.ignorado for i in sel))
        self.btn_novo.setEnabled(livre)

    # ------------------------------------------------------------------ ações
    def _gravar(self, fn, msg: str) -> None:
        def feito(_):
            self.lbl_info.setText(f"✔  {msg}")
            self.alterou.emit(self.t)
            QTimer.singleShot(0, self.carregar)
        self._rodar(fn, feito)

    def editar(self) -> None:
        sel = [i for i in self.selecionados() if not i.ignorado]
        if not sel or not self.editavel:
            return
        dlg = EditarLancamentosDialog(sel, _lojas_do_mapa(), self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        novo = dlg.resultado
        from core import database as db

        def gravar():
            for i in sel:
                loja = novo["loja"] or i.loja
                data = novo["data"] or i.data
                valor = novo["valor"] if novo["valor"] is not None else i.valor
                db.gravar_ajuste(self.tabela_db, i.id,
                                 loja_ajustada=None if loja == i.loja_orig else loja,
                                 data_ajustada=None if data == i.data_orig else data,
                                 valor_ajustado=None if abs(valor - i.valor_orig) < 0.005 else valor,
                                 obs=novo["obs"])
            return len(sel)
        self._gravar(gravar, f"{len(sel)} lançamento(s) ajustado(s)")

    def ignorar(self, ignorar: bool) -> None:
        sel = [i for i in self.selecionados() if i.ignorado != ignorar]
        if not sel or not self.editavel:
            return
        obs = ""
        if ignorar:
            from PyQt6.QtWidgets import QInputDialog
            obs, ok = QInputDialog.getText(self, "Ignorar lançamento(s)",
                                           f"Motivo para tirar {len(sel)} lançamento(s) da conciliação:")
            if not ok or not obs.strip():
                return
        from core import database as db
        ids = [i.id for i in sel]
        self._gravar(lambda: db.ignorar_lancamentos(self.tabela_db, ids, ignorar, obs.strip()),
                     f"{len(sel)} lançamento(s) {'ignorado(s)' if ignorar else 'restaurado(s)'}")

    def desfazer(self) -> None:
        sel = [i for i in self.selecionados() if i.ajustado or i.ignorado]
        if not sel or not self.editavel:
            return
        if QMessageBox.question(self, "Desfazer ajuste",
                                f"Voltar {len(sel)} lançamento(s) ao que foi importado?") \
                != QMessageBox.StandardButton.Yes:
            return
        from core import database as db
        ids = [i.id for i in sel]
        self._gravar(lambda: db.desfazer_ajustes(self.tabela_db, ids), f"{len(sel)} ajuste(s) desfeito(s)")

    def novo(self) -> None:
        if not self.editavel:
            return
        com_hora = self.ITEM == "Depósitos"
        dlg = NovoLancamentoDialog(f"Novo {'depósito' if com_hora else 'crédito'} — {NOME[self.t]}",
                                   _lojas_do_mapa(), com_hora, self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        n = dlg.resultado
        mapa = comum.carregar_mapa()
        serial = next((s for s, lj in mapa.get("brinks_map", {}).items() if str(lj) == n["loja"]), "")
        cofre = next((c for c, ljs in mapa.get("prossegur_map", {}).items() if n["loja"] in [str(x) for x in ljs]), "")
        from core import database as db
        self._gravar(lambda: db.inserir_lancamento_manual(self.tabela_db, loja=n["loja"], data=n["data"],
                                                          valor=n["valor"], obs=n["obs"], hora=n["hora"],
                                                          serial=serial, nome_cofre=cofre),
                     f"lançamento manual incluído (loja {n['loja']}, {n['data']}, {brl(n['valor'])})")

    # ------------------------------------------------------------------ importação
    def _importar_arquivo(self, caminho: str):
        raise NotImplementedError

    def importar(self) -> None:
        caminho, _ = QFileDialog.getOpenFileName(self, f"Selecionar planilha — {NOME[self.t]} {self.TITULO}", "",
                                                 self.FILTRO_ARQ)
        if caminho:
            self.lbl_info.setText("Importando…")
            self._rodar(lambda: self._importar_arquivo(caminho), self._importado)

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
        self.alterou.emit(self.t)
        msg = self.lbl_info.text()
        QTimer.singleShot(0, lambda: (self.carregar(), self.lbl_info.setText(msg)))


class PainelDepositos(PainelLancamentos):
    TITULO = "Depósitos"
    ITEM = "Depósitos"
    COLS_RESUMO = [("data", "Data do depósito"), ("loja", "Loja"), ("qtd", "Qtd."), ("total", "Total do dia"),
                   ("ajustes", "Ajustes")]
    RODAPE = ("Escolha uma loja/dia em cima para ver os lançamentos embaixo. Selecione um ou vários lançamentos "
              "(Ctrl/Shift) e use Ajustar… para mudar loja e/ou data — ou o valor, com um só. O importado fica "
              "guardado: Desfazer ajuste volta ao original.")

    def __init__(self, transportadora: str, parent=None):
        if transportadora == "prossegur":
            self.FILTRO_ARQ = "Excel (*.xlsx *.xls);;CSV (*.csv);;Todos (*.*)"
            self.COLS_LANC = [("data", "Data"), ("hora", "Hora"), ("loja", "Loja"), ("valor", "Valor"),
                              ("nome_cofre", "Cofre"), ("depositante", "Depositante"), ("arquivo_origem", "Origem"),
                              ("situacao", "Ajuste")]
        else:
            self.COLS_LANC = [("data", "Data"), ("data_inclusao", "Inclusão no cofre"), ("loja", "Loja"),
                              ("valor", "Valor"), ("depositante", "Depositante"), ("arquivo_origem", "Origem"),
                              ("situacao", "Ajuste")]
        self.grupos: list[dict] = []
        super().__init__(transportadora, parent)

    def _corpo(self, lay, lanc: QWidget) -> None:
        self.resumo = _tabela([c for _, c in self.COLS_RESUMO])
        self.resumo.itemSelectionChanged.connect(self._grupo_escolhido)
        sp = QSplitter(Qt.Orientation.Vertical)
        sp.addWidget(self.resumo)
        sp.addWidget(lanc)
        sp.setStretchFactor(0, 3)
        sp.setStretchFactor(1, 2)
        lay.addWidget(sp, 1)

    def _botoes_extras(self, bar) -> None:
        if self.t == "prossegur":
            b = _btn("Remapear lojas")
            b.setObjectName("btn_secundario")
            b.setToolTip("Aplica o codigos_cofres.json atual aos depósitos gravados sem loja")
            b.clicked.connect(self.remapear)
            bar.addWidget(b)

    def _preencher(self, *_) -> None:
        itens = self._filtrados()
        self._indicadores(itens)
        anterior = self._chave_escolhida()
        grupos: dict[tuple, dict] = {}
        for i in itens:
            chaves = {(i.data, i.loja)} | ({(i.data_orig, i.loja_orig)} if i.marcado else set())
            for k in chaves:
                g = grupos.setdefault(k, {"data": k[0], "loja": k[1], "qtd": 0, "total": 0.0, "ajustes": 0,
                                          "itens": []})
                g["itens"].append(i)
                if i.marcado:
                    g["ajustes"] += 1
                if k == (i.data, i.loja) and not i.ignorado:
                    g["qtd"] += 1
                    g["total"] += i.valor
        mes, ano = self.mes_ano()
        self.grupos = sorted((g for g in grupos.values() if g["data"].endswith(f"/{mes:02d}/{ano}")),
                             key=lambda g: (_dt(g["data"]), _int_loja(g["loja"])))
        t = self.resumo
        t.blockSignals(True)
        t.setRowCount(len(self.grupos))
        for r, g in enumerate(self.grupos):
            cor = "parcial" if g["ajustes"] else "ignorado"
            for c, (k, _) in enumerate(self.COLS_RESUMO):
                v = g[k]
                if k == "total":
                    it = _cell(brl(v), cor, alinhamento=DIREITA)
                elif k == "ajustes":
                    it = _cell(v or "", cor, alinhamento=CENTRO)
                else:
                    it = _cell(v, cor, alinhamento=CENTRO)
                t.setItem(r, c, it)
        _ajustar_colunas(t, largura_max=200)
        t.blockSignals(False)
        alvo = next((r for r, g in enumerate(self.grupos) if (g["data"], g["loja"]) == anterior), None)
        if alvo is not None:
            t.selectRow(alvo)
        else:
            self._mostrar_lancamentos([])
            self.lbl_lanc.setText("Lançamentos — escolha uma loja/dia acima")

    def _chave_escolhida(self) -> tuple | None:
        if not hasattr(self, "resumo"):
            return None
        linhas = self.resumo.selectionModel().selectedRows()
        if not linhas or linhas[0].row() >= len(self.grupos):
            return None
        g = self.grupos[linhas[0].row()]
        return g["data"], g["loja"]

    def _grupo_escolhido(self) -> None:
        k = self._chave_escolhida()
        if k is None:
            return
        g = next(g for g in self.grupos if (g["data"], g["loja"]) == k)
        self._mostrar_lancamentos(g["itens"])
        self.lbl_lanc.setText(f"Lançamentos — loja {k[1]} · {k[0]} ({len(g['itens'])})")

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
            self.alterou.emit(self.t)
            QTimer.singleShot(0, self.carregar)
        self._rodar(self.r.remapear_lojas, feito)


class PainelCreditos(PainelLancamentos):
    TITULO = "Créditos"
    ITEM = "Créditos"
    COLS_LANC = [("data", "Data"), ("loja", "Loja"), ("valor", "Valor"), ("historico", "Histórico"),
                 ("lote", "Lote"), ("arquivo_origem", "Origem"), ("situacao", "Ajuste")]
    RODAPE = ('Razão Contábil (modelo novo ou Modelo I): só os lançamentos "NOSSO DEPOSITO - LOJA.XX". Loja/dia '
              "que já tem crédito no banco é ignorado na importação. Ajustar… muda loja, data ou valor do crédito; "
              "o importado fica guardado.")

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
            if isinstance(p, PainelLancamentos):
                p.alterou.connect(self._dados_mudaram)
            self.paineis[chave] = p
            self.pilha.addWidget(p)
        self.pilha.setCurrentWidget(self.paineis[chave])

    def _dados_mudaram(self, transportadora: str) -> None:
        """Depósito/crédito ajustado ou importado: o Painel daquela transportadora reconcilia."""
        p = self.paineis.get((transportadora, "Painel"))
        if p is not None:
            p.atualizar()

    def abrir(self, transportadora: str, item: str) -> QWidget:
        self.menu.setCurrentRow(self.MENU.index((transportadora, item)))
        return self.paineis[(transportadora, item)]
