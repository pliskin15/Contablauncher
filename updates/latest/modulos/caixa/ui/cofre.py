"""
ui/cofre.py — Cofre: painel de conciliação (Prossegur e Brinks) das lojas que o usuário
registrou no perfil do mês escolhido. Gestor e admin veem todas as lojas do cadastro e podem
alternar para só as deles. Mesma visualização do painel do app Cofre:
grade lojas × dias, quadrados coloridos pelo status e detalhe ao clicar.
"""
from __future__ import annotations

import calendar
import logging

from PyQt6.QtCore import QPointF, QRectF, Qt, pyqtSignal
from PyQt6.QtGui import QColor, QFont, QPainter, QPen
from PyQt6.QtWidgets import (
    QAbstractItemView, QButtonGroup, QComboBox, QDialog, QFrame, QHBoxLayout, QHeaderView,
    QLabel, QPushButton, QRadioButton, QScrollArea, QTableWidget, QTableWidgetItem,
    QTabWidget, QVBoxLayout, QWidget,
)
from core.cofre_conciliacao import detalhe_brinks, detalhe_prossegur, parse_data
from theme import COLORS
from ui.workers_base import WorkerCancelavel

log = logging.getLogger(__name__)
C = COLORS

# ── Visual do painel do Cofre (mesmas cores e medidas) ───────────────────────
STATUS_LABEL = {
    "ok":           "✔  OK",
    "divergente":   "⚠  Divergente",
    "sem_credito":  "✘  Sem crédito",
    "sem_deposito": "?  Sem depósito",
}
STATUS_COLOR = {                      # mesmas cores do app Contabilidade (paleta do Prisma)
    "ok":           C["POSITIVO"],
    "divergente":   C["ALERTA"],
    "sem_credito":  C["NEGATIVO"],
    "sem_deposito": C["TEXTO_SEC"],
}
CHIP_W, CHIP_H = 30, 20
CHIP_PAD_X, CHIP_PAD_Y = 7, 5
CHIP_VAZIO = C["SURFACE2"]
HEADER_H = 32           # altura do cabeçalho com as datas
LABEL_W = 115           # largura da coluna com o nome da loja
BG_APP, CARD_BG, ROW_ALT = C["BG"], C["SURFACE"], C["SURFACE2"]
GRID_LINE, FG_TEXT, FG_MUTED = C["BORDA"], C["TEXTO"], C["TEXTO_SEC"]


def brl(v: float) -> str:
    return f"R$ {abs(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _escurecer(hex_cor: str) -> QColor:
    c = QColor(hex_cor)
    return QColor(max(0, c.red() - 35), max(0, c.green() - 35), max(0, c.blue() - 35))


# ─────────────────────────────────────────────────────────────────────────────
# GRADE
# ─────────────────────────────────────────────────────────────────────────────

class GradeWidget(QWidget):
    """Eixo Y = lojas, eixo X = datas. Cada quadrado é colorido pelo status do dia."""
    chip_clicado = pyqtSignal(dict, str)          # linha, data

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setMouseTracking(True)
        self._chips: list[tuple[QRectF, dict | None, str]] = []
        self._hover = -1
        self._lojas: list[str] = []
        self._datas: list[str] = []
        self._rotulos: dict[str, str] = {}
        self._vazio = True
        self.setFixedSize(400, 160)

    def definir(self, linhas: list[dict], datas: list[str], rotulos: dict[str, str]) -> None:
        self._rotulos = rotulos
        self._lojas = sorted({l["loja"] for l in linhas}, key=lambda x: int(x) if str(x).isdigit() else x)
        datas_dados = {l["data_deposito"] for l in linhas if l["data_deposito"] != "—"}

        def _ord(s):
            d = parse_data(s)
            return d or parse_data("31/12/9999")

        self._datas = sorted(datas_dados | set(datas), key=_ord)
        self._vazio = not self._lojas or not self._datas
        idx = {}
        for l in linhas:
            for d in (l.get("datas_grupo") or [l["data_deposito"]]):
                idx[(d, l["loja"])] = l

        row_h, col_w = CHIP_H + CHIP_PAD_Y * 2, CHIP_W + CHIP_PAD_X * 2
        self._chips = []
        for i, loja in enumerate(self._lojas):
            for j, data in enumerate(self._datas):
                x0 = LABEL_W + j * col_w + CHIP_PAD_X
                y0 = HEADER_H + i * row_h + CHIP_PAD_Y
                self._chips.append((QRectF(x0, y0, CHIP_W, CHIP_H), idx.get((data, loja)), data))
        self._hover = -1
        if self._vazio:
            self.setFixedSize(400, 160)
        else:
            self.setFixedSize(LABEL_W + len(self._datas) * col_w + 20,
                              HEADER_H + len(self._lojas) * row_h + 20)
        self.update()

    # ── pintura ─────────────────────────────────────────────────────────────
    def paintEvent(self, _ev):
        p = QPainter(self)
        p.fillRect(self.rect(), QColor(BG_APP))
        if self._vazio:
            p.setPen(QColor(FG_MUTED))
            p.setFont(QFont("Segoe UI", 11))
            p.drawText(QPointF(20, 80), "Nenhum dado para exibir.")
            return
        row_h, col_w = CHIP_H + CHIP_PAD_Y * 2, CHIP_W + CHIP_PAD_X * 2
        total_w = LABEL_W + len(self._datas) * col_w + 20

        p.setFont(QFont("Segoe UI", 8))
        p.setPen(QColor(FG_MUTED))
        for j, data in enumerate(self._datas):
            p.drawText(QRectF(LABEL_W + j * col_w, 0, col_w, HEADER_H), Qt.AlignmentFlag.AlignCenter, data[:5])
        p.setPen(QPen(QColor(GRID_LINE), 1))
        p.drawLine(0, HEADER_H, total_w, HEADER_H)

        for i, loja in enumerate(self._lojas):
            y_top = HEADER_H + i * row_h
            p.fillRect(QRectF(0, y_top, total_w, row_h), QColor(CARD_BG if i % 2 == 0 else ROW_ALT))
            p.setPen(QColor(FG_MUTED))
            p.setFont(QFont("Segoe UI", 9))
            p.drawText(QRectF(6, y_top, LABEL_W - 6, row_h),
                       Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft,
                       self._rotulos.get(loja, f"L{loja}"))

        for k, (rect, linha, data) in enumerate(self._chips):
            if linha is None:
                p.setPen(QPen(QColor(GRID_LINE), 1))
                p.setBrush(QColor(CHIP_VAZIO))
            else:
                status = linha.get("status_por_dia", {}).get(data, linha["status"])
                cor = STATUS_COLOR[status]
                c = _escurecer(cor) if k == self._hover else QColor(cor)
                p.setPen(QPen(c, 1))
                p.setBrush(c)
            p.drawRect(rect)

    # ── mouse ───────────────────────────────────────────────────────────────
    def _chip_em(self, pos) -> int:
        for k, (rect, linha, _d) in enumerate(self._chips):
            if linha is not None and rect.contains(QPointF(pos)):
                return k
        return -1

    def mouseMoveEvent(self, ev):
        k = self._chip_em(ev.position())
        if k != self._hover:
            self._hover = k
            self.setCursor(Qt.CursorShape.PointingHandCursor if k >= 0 else Qt.CursorShape.ArrowCursor)
            if k >= 0:
                _r, linha, data = self._chips[k]
                st = linha.get("status_por_dia", {}).get(data, linha["status"])
                self.setToolTip(f"Loja {linha['loja']} · {data}\n{STATUS_LABEL[st]}")
            else:
                self.setToolTip("")
            self.update()

    def leaveEvent(self, _ev):
        if self._hover != -1:
            self._hover = -1
            self.update()

    def mousePressEvent(self, ev):
        if ev.button() == Qt.MouseButton.LeftButton:
            k = self._chip_em(ev.position())
            if k >= 0:
                _r, linha, data = self._chips[k]
                self.chip_clicado.emit(linha, data)


# ─────────────────────────────────────────────────────────────────────────────
# DETALHE (ao clicar num quadrado)
# ─────────────────────────────────────────────────────────────────────────────

class DetalheDialog(QDialog):
    def __init__(self, titulo_loja: str, cor_cab: str, d: dict, prossegur: bool, parent=None):
        super().__init__(parent)
        self.setWindowTitle(f"{titulo_loja}  ·  {d['data_exibida']}")
        self.setFixedWidth(480)
        self.setStyleSheet(f"QDialog {{ background:{BG_APP}; }}")
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(0, 0, 0, 12)
        raiz.setSpacing(0)

        cab = QLabel(f"  {titulo_loja}   ·   {d['data_exibida']}")
        cab.setStyleSheet(f"background:{cor_cab};color:white;font-size:11pt;font-weight:600;padding:10px 12px;")
        raiz.addWidget(cab)

        corpo = QVBoxLayout()
        corpo.setContentsMargins(14, 10, 14, 0)
        corpo.setSpacing(0)
        raiz.addLayout(corpo)
        self._i = 0
        self._corpo = corpo

        def dif(v):
            return "Zerado" if abs(v) < 0.02 else brl(v)

        self._linha("Data depósito", d["data_exibida"])
        self._linha("Data crédito esperada", d["data_credito"] or "—")
        if not prossegur and d["grupo_size"] > 1:
            self._linha(f"Depósito ({d['data_exibida']})", brl(d["dep"]))
            self._linha(f"Total grupo ({d['grupo_size']} dias)", brl(d["total_grupo"]))
        self._sep("— Depósito × Memorando —")
        if prossegur:
            self._linha("Total depósito (dia)", brl(d["dep"]))
        else:
            rot = "Total depósito" if d["grupo_size"] == 1 else f"Depósito ({d['data_exibida']})"
            self._linha(rot, brl(d["dep"]))
        self._linha("Memorando (remessa)", brl(d["memo"]))
        self._linha("Diferença dep×memo", dif(d["dif_memo"]))
        self._sep("— Depósito (corte 16h) × Crédito —" if prossegur else "— Depósito × Crédito —")
        if prossegur:
            self._linha("Depósito (ajust. 16h)", brl(d["dep_cred"]))
        self._linha("Total crédito", brl(d["cred"]))
        self._linha("Diferença dep×crédito", dif(d["dif_cred"]))
        self._linha("Status", STATUS_LABEL[d["status"]], cor=STATUS_COLOR[d["status"]])

        obs = QLabel(f"Observações:  {d['observacao'] or '—'}")
        obs.setWordWrap(True)
        obs.setStyleSheet(f"color:{FG_MUTED};font-size:9pt;padding:8px 14px 0 14px;")
        raiz.addWidget(obs)

        if prossegur and d["depositos"]:
            tbl = QTableWidget(len(d["depositos"]), 2)
            tbl.setHorizontalHeaderLabels(["Depósito (dia efetivo)", "Valor"])
            tbl.verticalHeader().setVisible(False)
            tbl.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
            tbl.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
            tbl.setFixedHeight(min(170, 30 + 26 * len(d["depositos"])))
            for r, dep in enumerate(d["depositos"]):
                tbl.setItem(r, 0, QTableWidgetItem(dep["data_deposito"]))
                it = QTableWidgetItem(brl(float(dep["valor"])))
                it.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                tbl.setItem(r, 1, it)
            tot = QLabel(f"{len(d['depositos'])} depósito(s) no grupo  ·  Total: "
                         f"{brl(sum(float(x['valor']) for x in d['depositos']))}")
            tot.setStyleSheet(f"color:{FG_MUTED};font-size:9pt;padding:8px 14px 2px 14px;")
            raiz.addWidget(tot)
            wrap = QVBoxLayout()
            wrap.setContentsMargins(14, 0, 14, 0)
            wrap.addWidget(tbl)
            raiz.addLayout(wrap)

        fechar = QPushButton("Fechar")
        fechar.setObjectName("btn_secundario")
        fechar.clicked.connect(self.accept)
        linha_btn = QHBoxLayout()
        linha_btn.setContentsMargins(14, 10, 14, 0)
        linha_btn.addStretch()
        linha_btn.addWidget(fechar)
        raiz.addLayout(linha_btn)

    def _linha(self, rotulo: str, valor: str, cor: str = FG_TEXT) -> None:
        f = QFrame()
        f.setStyleSheet(f"QFrame {{ background:{CARD_BG if self._i % 2 == 0 else ROW_ALT}; border:none; }}")
        h = QHBoxLayout(f)
        h.setContentsMargins(10, 7, 10, 7)
        a = QLabel(rotulo)
        a.setStyleSheet(f"color:{FG_MUTED};font-size:10pt;background:transparent;")
        b = QLabel(valor)
        b.setStyleSheet(f"color:{cor};font-size:10pt;font-weight:600;background:transparent;")
        b.setAlignment(Qt.AlignmentFlag.AlignRight)
        h.addWidget(a)
        h.addStretch()
        h.addWidget(b)
        self._corpo.addWidget(f)
        self._i += 1

    def _sep(self, texto: str) -> None:
        f = QFrame()
        f.setStyleSheet(f"QFrame {{ background:{CARD_BG if self._i % 2 == 0 else ROW_ALT}; border:none; }}")
        h = QHBoxLayout(f)
        h.setContentsMargins(10, 3, 10, 3)
        a = QLabel(texto)
        a.setStyleSheet(f"color:{FG_MUTED};font-size:8pt;font-style:italic;background:transparent;")
        h.addWidget(a)
        self._corpo.addWidget(f)
        self._i += 1


# ─────────────────────────────────────────────────────────────────────────────
# ABA (uma transportadora)
# ─────────────────────────────────────────────────────────────────────────────

class _Aba(QWidget):
    def __init__(self, nome: str, prossegur: bool, parent=None):
        super().__init__(parent)
        self.nome, self.prossegur = nome, prossegur
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        self.grade = GradeWidget()
        sc = QScrollArea()
        sc.setWidget(self.grade)
        sc.setWidgetResizable(False)
        sc.setStyleSheet(f"QScrollArea {{ background:{BG_APP}; border:none; }}")
        lay.addWidget(sc, 1)
        self.sem_mov = QLabel("")
        self.sem_mov.setWordWrap(True)
        self.sem_mov.setStyleSheet(f"color:{FG_MUTED};font-size:8.5pt;padding:4px 10px;background:{BG_APP};")
        lay.addWidget(self.sem_mov)
        leg = QHBoxLayout()
        leg.setContentsMargins(12, 5, 12, 5)
        for st, cor in STATUS_COLOR.items():
            ponto = QLabel("●")
            ponto.setStyleSheet(f"color:{cor};font-size:11pt;")
            txt = QLabel(STATUS_LABEL[st])
            txt.setStyleSheet(f"color:{FG_MUTED};font-size:9pt;")
            leg.addWidget(ponto)
            leg.addWidget(txt)
            leg.addSpacing(10)
        leg.addStretch()
        dica = QLabel("Clique em um quadrado para ver o detalhe")
        dica.setStyleSheet(f"color:{FG_MUTED};font-size:8pt;")
        leg.addWidget(dica)
        rodape = QWidget()
        rodape.setLayout(leg)
        rodape.setStyleSheet(f"background:{BG_APP};")
        lay.addWidget(rodape)


class _CofreWorker(WorkerCancelavel):
    concluido = pyqtSignal(dict)

    def __init__(self, usuario: dict, mes_full: str | None, todas: bool = False):
        super().__init__()
        self._usuario, self._mes, self._todas = usuario, mes_full, todas

    def executar(self):
        from core.cofre_logic import (carregar_conciliacoes, chave_loja, lojas_do_cadastro, lojas_do_perfil,
                                      meses_de_todos, meses_do_usuario, ve_todas_as_lojas)
        from core.controle_logic import carregar_lojas, carregar_perfis
        username = (self._usuario or {}).get("username", "")
        todas = self._todas and ve_todas_as_lojas(self._usuario)
        if todas:
            perfis, meses = [], meses_de_todos()
        else:
            perfis = carregar_perfis(self._usuario)
            meses = meses_do_usuario(perfis, username)
        mes = self._mes if self._mes in meses else (meses[0] if meses else None)
        if not mes:
            self.concluido.emit({"meses": [], "mes": None, "lojas": [], "todas": todas})
            return
        cadastro = carregar_lojas()
        lojas = lojas_do_cadastro(cadastro) if todas else lojas_do_perfil(perfis, username, mes)
        regionais = {chave_loja(l.get("loja", "")): l.get("regional", "") for l in cadastro}
        dados = carregar_conciliacoes(lojas)
        self.concluido.emit({"meses": meses, "mes": mes, "lojas": lojas,
                             "regionais": regionais, "dados": dados, "todas": todas})


# ─────────────────────────────────────────────────────────────────────────────
# TELA
# ─────────────────────────────────────────────────────────────────────────────

class CofreWidget(QWidget):
    voltar = pyqtSignal()

    def __init__(self, usuario: dict | None = None, parent=None):
        super().__init__(parent)
        self._usuario = usuario or {}
        self._worker = None
        self._d: dict | None = None
        self._carregando = False

        root = QVBoxLayout(self)
        root.setContentsMargins(40, 20, 40, 12)
        root.setSpacing(8)

        hdr = QHBoxLayout()
        col = QVBoxLayout()
        col.setSpacing(0)
        titulo = QLabel("Cofre")
        titulo.setStyleSheet(f"color:{C['ACENTO']};font-size:13pt;font-weight:bold;background:transparent;border:none;")
        self._sub = QLabel("Conciliação Prossegur e Brinks")
        self._sub.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:8.5pt;background:transparent;border:none;")
        col.addWidget(titulo)
        col.addWidget(self._sub)
        hdr.addLayout(col)
        hdr.addStretch()
        from core.cofre_logic import ve_todas_as_lojas
        self._cb_lojas = QComboBox()
        self._cb_lojas.addItem("Todas as lojas", True)
        self._cb_lojas.addItem("Só as minhas", False)
        self._cb_lojas.activated.connect(lambda _i: self.carregar(self._cb_mes.currentText() or None))
        lbl_lojas = QLabel("Lojas:")
        self._gerencial = ve_todas_as_lojas(self._usuario)
        self._cb_mes = QComboBox()
        self._cb_mes.setMinimumWidth(150)
        self._cb_mes.activated.connect(lambda _i: self._trocar_mes(self._cb_mes.currentText()))
        btn_atual = QPushButton("↻ Atualizar")
        btn_atual.setObjectName("btn_secundario")
        btn_atual.setFixedHeight(32)
        btn_atual.clicked.connect(lambda: self.carregar(self._cb_mes.currentText() or None))
        btn_v = QPushButton("← Voltar")
        btn_v.setObjectName("btn_secundario")
        btn_v.setFixedHeight(32)
        btn_v.clicked.connect(self.voltar)
        hdr.addWidget(lbl_lojas)
        hdr.addWidget(self._cb_lojas)
        lbl_lojas.setVisible(self._gerencial)
        self._cb_lojas.setVisible(self._gerencial)
        hdr.addWidget(QLabel("Mês:"))
        hdr.addWidget(self._cb_mes)
        hdr.addWidget(btn_atual)
        hdr.addWidget(btn_v)
        root.addLayout(hdr)

        filtros = QHBoxLayout()
        filtros.addWidget(QLabel("Status:"))
        self._grp = QButtonGroup(self)
        self._status_sel = "todos"
        for rot, val in [("Todos", "todos"), ("✔ OK", "ok"), ("⚠ Divergente", "divergente"),
                         ("✘ Sem crédito", "sem_credito")]:
            rb = QRadioButton(rot)
            rb.setChecked(val == "todos")
            rb.toggled.connect(lambda marcado, v=val: marcado and self._filtrar(v))
            self._grp.addButton(rb)
            filtros.addWidget(rb)
        filtros.addStretch()
        self._lbl_resumo = QLabel("")
        self._lbl_resumo.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
        filtros.addWidget(self._lbl_resumo)
        root.addLayout(filtros)

        self._aviso = QLabel("")
        self._aviso.setWordWrap(True)
        self._aviso.setStyleSheet(f"color:{C['ALERTA']};font-size:9pt;background:transparent;border:none;")
        self._aviso.hide()
        root.addWidget(self._aviso)

        self._abas = QTabWidget()
        self._ab_p = _Aba("Prossegur", True)
        self._ab_b = _Aba("Brinks", False)
        self._abas.addTab(self._ab_p, "Prossegur")
        self._abas.addTab(self._ab_b, "Brinks")
        self._abas.currentChanged.connect(lambda _i: self._atualizar_resumo())
        for ab in (self._ab_p, self._ab_b):
            ab.grade.chip_clicado.connect(lambda linha, data, a=ab: self._abrir_detalhe(a, linha, data))
        root.addWidget(self._abas, 1)

    # ── carga ───────────────────────────────────────────────────────────────
    def showEvent(self, ev):
        super().showEvent(ev)
        if self._d is None and not self._carregando:
            self.carregar()

    def _trocar_mes(self, mes_full: str) -> None:
        """Com todas as lojas, a carga já trouxe todos os meses: só redesenha. No perfil, as lojas mudam por mês."""
        if self._d and self._d.get("todas") and self._d.get("mes") and not self._carregando:
            self._on_dados({**self._d, "mes": mes_full})
        else:
            self.carregar(mes_full or None)

    def carregar(self, mes_full: str | None = None) -> None:
        if self._carregando:
            return
        self._carregando = True
        self._aviso.hide()
        self._sub.setText("Carregando…")
        self._cb_lojas.setEnabled(False)                 # a troca só vale com a carga anterior terminada
        self._worker = _CofreWorker(self._usuario, mes_full, self._gerencial and self._cb_lojas.currentData())
        self._worker.concluido.connect(self._on_dados)
        self._worker.erro.connect(self._on_erro)
        self._worker.start()

    def _on_erro(self, msg: str) -> None:
        self._carregando = False
        self._cb_lojas.setEnabled(True)
        self._sub.setText("Conciliação Prossegur e Brinks")
        self._aviso.setText("Não foi possível carregar os dados do Cofre. Confira a conexão e se as tabelas "
                            f"do Cofre já foram criadas no Supabase.\n{msg}")
        self._aviso.show()

    def _on_dados(self, d: dict) -> None:
        self._carregando = False
        self._cb_lojas.setEnabled(True)
        self._d = d
        self._cb_mes.clear()
        self._cb_mes.addItems(d["meses"])
        if d["mes"]:
            self._cb_mes.setCurrentText(d["mes"])
        if not d["mes"]:
            self._sub.setText("Nenhum perfil encontrado." if d.get("todas")
                              else "Nenhum perfil encontrado para o seu usuário.")
            for ab in (self._ab_p, self._ab_b):
                ab.grade.definir([], [], {})
                ab.sem_mov.setText("")
            self._lbl_resumo.setText("")
            return
        self._sub.setText(f"{d['mes']}  ·  {len(d['lojas'])} loja(s) " + ("no cadastro" if d.get("todas") else "no seu perfil"))
        self._renderizar()

    # ── filtro / desenho ────────────────────────────────────────────────────
    def _filtrar(self, status: str) -> None:
        self._status_sel = status
        if self._d and self._d.get("mes"):
            self._renderizar()

    def _linhas_do_mes(self, linhas: list[dict]) -> list[dict]:
        ano, mes = self._periodo()
        out = []
        for l in linhas:
            if self._status_sel != "todos" and l["status"] != self._status_sel:
                continue
            dd = l.get("data_deposito")
            if not dd or dd == "—":
                continue
            dt = parse_data(dd)
            if dt and dt.month == mes and dt.year == ano:
                out.append(l)
        return out

    def _periodo(self) -> tuple[int, int]:
        from core.cofre_logic import _mes_para_periodo
        return _mes_para_periodo(self._d["mes"])

    def _renderizar(self) -> None:
        ano, mes = self._periodo()
        datas = [f"{dia:02d}/{mes:02d}/{ano}" for dia in range(1, calendar.monthrange(ano, mes)[1] + 1)]
        regionais = self._d.get("regionais", {})
        self._exibidas = {}
        for ab, chave in ((self._ab_p, "prossegur"), (self._ab_b, "brinks")):
            linhas = self._linhas_do_mes(self._d["dados"][chave])
            self._exibidas[chave] = linhas
            rot = {l["loja"]: f"L{l['loja']}" + (f" ({regionais[l['loja']]})" if regionais.get(l["loja"]) else "")
                   for l in linhas}
            ab.grade.definir(linhas, datas, rot)
            com_mov = {l["loja"] for l in self._linhas_do_mes_sem_filtro(self._d["dados"][chave])}
            sem = [l for l in self._d["lojas"] if l not in com_mov]
            rot_sem = f"Lojas sem movimento da {ab.nome} no mês: " if self._d.get("todas") else "Lojas do perfil sem movimento no mês: "
            ab.sem_mov.setText((rot_sem + ", ".join(sem)) if sem else "")
        self._atualizar_resumo()
        if not any(self._linhas_do_mes_sem_filtro(self._d["dados"][k]) for k in ("prossegur", "brinks")):
            self._aviso.setText("Nenhum depósito ou crédito do Cofre encontrado para essas lojas neste mês.")
            self._aviso.show()
        else:
            self._aviso.hide()

    def _linhas_do_mes_sem_filtro(self, linhas: list[dict]) -> list[dict]:
        ant, self._status_sel = self._status_sel, "todos"
        try:
            return self._linhas_do_mes(linhas)
        finally:
            self._status_sel = ant

    def _atualizar_resumo(self) -> None:
        if not getattr(self, "_exibidas", None):
            return
        linhas = self._exibidas["prossegur" if self._abas.currentIndex() == 0 else "brinks"]
        n = lambda s: sum(1 for l in linhas if l["status"] == s)
        self._lbl_resumo.setText(f"{len(linhas)} registros  ·  ✔ {n('ok')}  ⚠ {n('divergente')}  ✘ {n('sem_credito')}")

    # ── detalhe ─────────────────────────────────────────────────────────────
    def _abrir_detalhe(self, aba: _Aba, linha: dict, data: str) -> None:
        if aba.prossegur:
            ex = self._d["dados"]["extras"]
            d = detalhe_prossegur(linha, data, ex["dep_dia"], ex["memos"])
        else:
            d = detalhe_brinks(linha)
        DetalheDialog(f"Loja {linha['loja']}", STATUS_COLOR[linha["status"]], d, aba.prossegur, self).exec()
