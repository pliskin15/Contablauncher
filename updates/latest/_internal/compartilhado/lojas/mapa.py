"""
compartilhado/lojas/mapa.py — Mapa de Lojas: lojas por regional (ou por auditor), com CNPJ,
auditor responsável e contadores de totais. Clique no cartão para copiar o CNPJ; clique num
auditor do contador para filtrar.

Esta é a tela de consulta, comum aos dois módulos; cada um diz como ler os dados (`ler`):
    Caixa          → ui/mapa_lojas.py (acrescenta a edição das cores dos auditores)
    Contabilidade  → ui_qt/mapa_lojas.py (só consulta)
"""
from __future__ import annotations

import re
from typing import Callable

from PyQt6.QtCore import Qt, pyqtSignal
from PyQt6.QtGui import QGuiApplication
from PyQt6.QtWidgets import (
    QComboBox, QFrame, QGridLayout, QHBoxLayout, QLabel, QLineEdit, QPushButton, QScrollArea,
    QVBoxLayout, QWidget,
)

from compartilhado.base.helpers import formatar_cnpj, normalizar_loja_valor, normalizar_regional
from compartilhado.base.workers import WorkerCancelavel
from compartilhado.lojas.regras import agrupar_por_regional, contar_responsaveis, responsaveis_do_periodo
from plataforma.ui.estilo import COLORS

C = COLORS

COLUNAS = 4
SEM_RESP = "__sem__"
COR_SEM_RESP = "#4a5270"
PALETA_AUDITORES = [
    "#7c4dff", "#2f80ed", "#ff4d6a", "#5fcf80", "#ff9f43", "#f78fb3", "#00bcd4", "#e5c100",
]
COR_REGIONAL = {
    "AM": "#00d4ff", "RR": "#4f7cff", "PA": "#00c97a",
    "MA": "#ffb830", "MT": "#ff7a45", "AP": "#b07cff", "OUTROS": "#7a8aaa",
}
NOME_REGIONAL = {
    "AM": "Amazonas", "RR": "Roraima", "PA": "Pará", "MA": "Maranhão",
    "MT": "Mato Grosso", "AP": "Amapá", "OUTROS": "Outros",
}


# ─────────────────────────────────────────────────────────────────────────────
# FUNÇÕES PURAS (testáveis sem Qt)
# ─────────────────────────────────────────────────────────────────────────────

def cor_texto_sobre(cor_hex: str) -> str:
    """Branco ou quase preto, conforme a luminosidade do fundo."""
    h = cor_hex.lstrip("#")
    r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    return "#111827" if (0.299 * r + 0.587 * g + 0.114 * b) > 150 else "#ffffff"


def cores_auditores(nomes_exibicao: dict[str, str]) -> dict[str, str]:
    """Cor estável por auditor: sorteio por ordem alfabética do nome (não muda entre aberturas)."""
    ordem = sorted(nomes_exibicao, key=lambda u: (nomes_exibicao[u].lower(), u))
    return {u: PALETA_AUDITORES[i % len(PALETA_AUDITORES)] for i, u in enumerate(ordem)}


_RE_HEX = re.compile(r"^#[0-9a-fA-F]{6}$")


def cor_valida(valor) -> bool:
    return isinstance(valor, str) and bool(_RE_HEX.match(valor))


def aplicar_cores(padrao: dict[str, str], salvas: dict[str, str] | None) -> dict[str, str]:
    """Cores salvas (válidas) por cima do padrão; auditor sem cor salva fica com a do padrão."""
    out = dict(padrao)
    for user, cor in (salvas or {}).items():
        if cor_valida(cor):
            out[user] = cor.lower()
    return out


def filtrar_lojas(lojas: list[dict], texto: str = "", regional: str | None = None,
                  resp: dict[str, str] | None = None, auditor: str | None = None) -> list[dict]:
    """Filtra por regional, texto (número/CNPJ) e auditor (username, ou SEM_RESP)."""
    t = (texto or "").strip().lower()
    t_dig = re.sub(r"\D", "", t)
    resp = resp or {}
    out = []
    for lj in lojas:
        chave = normalizar_loja_valor(lj.get("loja", ""))
        if regional and normalizar_regional(lj.get("regional", "")) != regional:
            continue
        if auditor:
            dono = resp.get(chave)
            if (auditor == SEM_RESP and dono) or (auditor != SEM_RESP and dono != auditor):
                continue
        if t:
            cnpj = re.sub(r"\D", "", str(lj.get("cnpj", "")))
            if t not in str(lj.get("loja", "")).lower() and not (t_dig and t_dig in cnpj):
                continue
        out.append(lj)
    return out


def _chave_ordem(lj: dict):
    n = normalizar_loja_valor(lj.get("loja", ""))
    dig = re.sub(r"\D", "", n)
    return (int(dig) if dig else 10**9, n)


# ─────────────────────────────────────────────────────────────────────────────
# WORKER
# ─────────────────────────────────────────────────────────────────────────────

class _CarregarMapaWorker(WorkerCancelavel):
    concluido = pyqtSignal(dict)

    def __init__(self, ler: Callable[[], dict]):
        super().__init__()
        self._ler = ler

    def executar(self):
        d = self._ler()
        chaves = {normalizar_loja_valor(lj.get("loja", "")) for lj in d["lojas"]}
        resp, mes_usado = responsaveis_do_periodo(d["perfis"], chaves)
        self.concluido.emit({"lojas": d["lojas"], "resp": resp, "nomes": d["nomes"], "mes": mes_usado,
                             "cores": d["cores"]})


# ─────────────────────────────────────────────────────────────────────────────
# WIDGETS
# ─────────────────────────────────────────────────────────────────────────────

class CartaoLoja(QFrame):
    copiado = pyqtSignal(str)

    def __init__(self, loja: dict, cor_reg: str, resp_nome: str | None, resp_cor: str,
                 abre_domingo: bool = False, parent=None):
        super().__init__(parent)
        self._cnpj = formatar_cnpj(loja.get("cnpj", ""))
        self.setObjectName("cartao_loja")
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setToolTip("Clique para copiar o CNPJ" if self._cnpj else "CNPJ não cadastrado")
        self.setStyleSheet(f"""
            QFrame#cartao_loja {{
                background: {C['SURFACE']}; border: 1px solid {C['BORDA']};
                border-top: 3px solid {resp_cor}; border-radius: 8px;
            }}
            QFrame#cartao_loja:hover {{ background: {C['SURFACE2']}; border-color: {resp_cor}; }}
        """)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(12, 8, 12, 10)
        lay.setSpacing(3)

        nome = normalizar_loja_valor(loja.get("loja", "")) or "—"
        topo = QHBoxLayout()
        topo.setSpacing(6)
        lbl = QLabel(f"Loja {nome}")
        lbl.setStyleSheet(f"font-size: 11pt; font-weight: 700; color: {C['TEXTO']}; background: transparent; border: none;")
        topo.addWidget(lbl)
        topo.addStretch()
        if abre_domingo:
            dom = QLabel("DOM")
            dom.setToolTip("Abre aos domingos")
            dom.setStyleSheet(f"font-size: 7pt; font-weight: 700; color: {C['TEXTO_SEC']}; background: transparent; border: none;")
            topo.addWidget(dom)
        reg = normalizar_regional(loja.get("regional", ""))
        tag = QLabel(reg)
        tag.setStyleSheet(f"font-size: 8pt; font-weight: 700; color: {cor_reg}; background: transparent; border: none;")
        topo.addWidget(tag)
        lay.addLayout(topo)

        lbl_cnpj = QLabel(self._cnpj or "CNPJ não cadastrado")
        lbl_cnpj.setStyleSheet(
            f"font-size: 9pt; color: {C['TEXTO_SEC'] if self._cnpj else C['TEXTO_DES']};"
            " background: transparent; border: none;")
        lay.addWidget(lbl_cnpj)

        pill = QLabel(resp_nome or "Sem responsável")
        pill.setAlignment(Qt.AlignmentFlag.AlignCenter)
        pill.setStyleSheet(
            f"background: {resp_cor}; color: {cor_texto_sobre(resp_cor)}; border: none;"
            " border-radius: 9px; padding: 2px 10px; font-size: 9pt; font-weight: 700;")
        lay.addSpacing(2)
        lay.addWidget(pill)

    def mousePressEvent(self, ev):
        if ev.button() == Qt.MouseButton.LeftButton and self._cnpj:
            QGuiApplication.clipboard().setText(self._cnpj)
            self.copiado.emit(self._cnpj)
        super().mousePressEvent(ev)


def _kpi(titulo: str, valor: str, cor: str) -> QFrame:
    f = QFrame()
    f.setStyleSheet("QFrame { background: transparent; border: none; }")
    v = QVBoxLayout(f)
    v.setContentsMargins(0, 0, 0, 0)
    v.setSpacing(0)
    lv = QLabel(valor)
    lv.setStyleSheet(f"font-size: 20pt; font-weight: 700; color: {cor}; background: transparent; border: none;")
    lt = QLabel(titulo)
    lt.setStyleSheet(f"font-size: 8pt; color: {C['TEXTO_SEC']}; background: transparent; border: none;")
    v.addWidget(lv)
    v.addWidget(lt)
    return f


class TelaMapaLojas(QWidget):
    voltar = pyqtSignal()

    def __init__(self, ler: Callable[[], dict], abre_domingo: Callable[[str], bool] = lambda _loja: False,
                 parent=None):
        """`ler()` devolve {lojas, perfis, nomes, cores} e roda fora da thread da tela."""
        super().__init__(parent)
        self._ler, self._abre_domingo = ler, abre_domingo
        self._cores_salvas: dict[str, str] = {}
        self._lojas: list[dict] = []
        self._resp: dict[str, str] = {}
        self._nomes: dict[str, str] = {}
        self._cores: dict[str, str] = {}
        self._mes = ""
        self._auditor: str | None = None          # filtro por auditor (clique no contador)
        self._worker = None

        root = QVBoxLayout(self)
        root.setContentsMargins(40, 20, 40, 20)
        root.setSpacing(10)

        hdr = QHBoxLayout()
        col_t = QVBoxLayout()
        col_t.setSpacing(0)
        titulo = QLabel("Mapa de Lojas")
        titulo.setStyleSheet(f"color:{C['ACENTO']};font-size:13pt;font-weight:bold;background:transparent;border:none;")
        self._sub = QLabel("")
        self._sub.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:8.5pt;background:transparent;border:none;")
        col_t.addWidget(titulo)
        col_t.addWidget(self._sub)
        hdr.addLayout(col_t)
        hdr.addStretch()
        self._btn_atualizar = QPushButton("↻ Atualizar")
        self._btn_atualizar.setObjectName("btn_secundario")
        self._btn_atualizar.setFixedHeight(32)
        self._btn_atualizar.clicked.connect(self.carregar)
        bv = QPushButton("← Voltar")
        bv.setObjectName("btn_secundario")
        bv.setFixedHeight(32)
        bv.clicked.connect(self.voltar)
        self._acoes = QHBoxLayout()                     # botões extras de cada módulo
        hdr.addLayout(self._acoes)
        hdr.addWidget(self._btn_atualizar)
        hdr.addWidget(bv)
        root.addLayout(hdr)

        # ── contador ─────────────────────────────────────────────────────────
        self._painel = QFrame()
        self._painel.setObjectName("painel_contador")
        self._painel.setStyleSheet(
            f"QFrame#painel_contador {{ background: {C['SURFACE']}; border: 1px solid {C['BORDA']}; border-radius: 10px; }}")
        self._painel_lay = QVBoxLayout(self._painel)
        self._painel_lay.setContentsMargins(16, 12, 16, 12)
        self._painel_lay.setSpacing(10)
        root.addWidget(self._painel)

        # ── filtros ──────────────────────────────────────────────────────────
        filtros = QHBoxLayout()
        self._busca = QLineEdit()
        self._busca.setPlaceholderText("Buscar por número da loja ou CNPJ…")
        self._busca.setClearButtonEnabled(True)
        self._busca.textChanged.connect(self._montar)
        self._cb_reg = QComboBox()
        self._cb_reg.addItem("Todas as regionais", None)
        self._cb_reg.currentIndexChanged.connect(self._montar)
        self._cb_grupo = QComboBox()
        self._cb_grupo.addItem("Agrupar por regional", "regional")
        self._cb_grupo.addItem("Agrupar por auditor", "auditor")
        self._cb_grupo.currentIndexChanged.connect(self._montar)
        filtros.addWidget(self._busca, 1)
        filtros.addWidget(self._cb_reg)
        filtros.addWidget(self._cb_grupo)
        root.addLayout(filtros)

        self._status = QLabel("Carregando lojas…")
        self._status.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
        root.addWidget(self._status)

        self._scroll = QScrollArea()
        self._scroll.setWidgetResizable(True)
        self._scroll.setFrameShape(QFrame.Shape.NoFrame)
        self._scroll.setStyleSheet("QScrollArea { background: transparent; border: none; }")
        self._corpo = QWidget()
        self._corpo.setStyleSheet("background: transparent;")
        self._corpo_lay = QVBoxLayout(self._corpo)
        self._corpo_lay.setContentsMargins(0, 0, 6, 0)
        self._corpo_lay.setSpacing(14)
        self._scroll.setWidget(self._corpo)
        root.addWidget(self._scroll, 1)

        self.carregar()

    # ── dados ────────────────────────────────────────────────────────────────
    def carregar(self) -> None:
        if self._worker is not None and self._worker.isRunning():
            return
        self._btn_atualizar.setEnabled(False)
        self._status.setText("Carregando lojas…")
        self._worker = _CarregarMapaWorker(self._ler)
        self._worker.concluido.connect(self._on_dados)
        self._worker.erro.connect(self._on_erro)
        self._worker.start()

    def _on_dados(self, d: dict) -> None:
        self._btn_atualizar.setEnabled(True)
        self._lojas, self._resp, self._nomes, self._mes = d["lojas"], d["resp"], d["nomes"], d["mes"]
        usados = set(self._resp.values())
        self._cores_salvas = d.get("cores") or {}
        self._cores = aplicar_cores(
            cores_auditores({u: self._nome(u) for u in usados | set(self._nomes)}), self._cores_salvas)
        self._sub.setText(f"Auditores responsáveis em {self._mes}")

        atual = self._cb_reg.currentData()
        self._cb_reg.blockSignals(True)
        self._cb_reg.clear()
        self._cb_reg.addItem("Todas as regionais", None)
        for reg, _ in agrupar_por_regional(self._lojas):
            self._cb_reg.addItem(f"{reg} — {NOME_REGIONAL.get(reg, reg)}", reg)
        self._cb_reg.setCurrentIndex(max(self._cb_reg.findData(atual), 0))
        self._cb_reg.blockSignals(False)
        if self._auditor and self._auditor != SEM_RESP and self._auditor not in usados:
            self._auditor = None
        self._montar_contador()
        self._montar()

    def _on_erro(self, msg: str) -> None:
        self._btn_atualizar.setEnabled(True)
        self._status.setText(f"Não foi possível carregar as lojas: {msg}")

    def _nome(self, username: str) -> str:
        return self._nomes.get(username) or username

    def _cor(self, username: str | None) -> str:
        return self._cores.get(username, COR_SEM_RESP) if username else COR_SEM_RESP

    # ── contador ─────────────────────────────────────────────────────────────
    @staticmethod
    def _limpar(layout) -> None:
        """Remove widgets e layouts aninhados."""
        while layout.count():
            item = layout.takeAt(0)
            w = item.widget()
            if w:
                w.hide()
                w.setParent(None)          # some já; o deleteLater só libera a memória depois
                w.deleteLater()
            elif item.layout():
                TelaMapaLojas._limpar(item.layout())

    def _montar_contador(self) -> None:
        self._limpar(self._painel_lay)
        c = contar_responsaveis(self._lojas, self._resp)
        n_aud = len(c["por_auditor"])

        linha = QHBoxLayout()
        linha.setSpacing(32)
        linha.addWidget(_kpi("Total de lojas", str(c["total"]), C["CIANO"]))
        linha.addWidget(_kpi("Com responsável", str(c["com_responsavel"]), C["TEXTO"]))
        linha.addWidget(_kpi("Sem responsável", str(c["sem_responsavel"]),
                             C["NEGATIVO"] if c["sem_responsavel"] else C["TEXTO"]))
        linha.addWidget(_kpi("Auditores", str(n_aud), C["TEXTO"]))
        linha.addStretch()
        confere = sum(c["por_auditor"].values()) + c["sem_responsavel"] == c["total"]
        chk = QLabel("✔ soma dos auditores + sem responsável = total" if confere
                     else "⚠ a soma dos auditores não confere com o total")
        chk.setStyleSheet(
            f"color:{C['POSITIVO'] if confere else C['NEGATIVO']};font-size:8.5pt;background:transparent;border:none;")
        linha.addWidget(chk, 0, Qt.AlignmentFlag.AlignBottom)
        self._painel_lay.addLayout(linha)

        chips = QHBoxLayout()
        chips.setSpacing(8)
        itens = sorted(c["por_auditor"].items(), key=lambda kv: (-kv[1], self._nome(kv[0]).lower()))
        for user, n in itens:
            chips.addWidget(self._chip(user, self._nome(user), n, self._cor(user)))
        if c["sem_responsavel"]:
            chips.addWidget(self._chip(SEM_RESP, "Sem responsável", c["sem_responsavel"], COR_SEM_RESP))
        chips.addStretch()
        self._painel_lay.addLayout(chips)

        # totais por regional, em uma linha discreta
        regs = "   ·   ".join(
            f"<span style='color:{COR_REGIONAL.get(r, COR_REGIONAL['OUTROS'])}'><b>{r}</b></span> {n}"
            for r, n in sorted(c["por_regional"].items(), key=lambda kv: -kv[1]))
        lbl = QLabel(f"Por regional:  {regs}")
        lbl.setTextFormat(Qt.TextFormat.RichText)
        lbl.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:8.5pt;background:transparent;border:none;")
        self._painel_lay.addWidget(lbl)

    def _chip(self, chave: str, nome: str, n: int, cor: str) -> QPushButton:
        b = QPushButton(f"  {nome}   {n}")
        b.setCheckable(True)
        b.setChecked(self._auditor == chave)
        b.setCursor(Qt.CursorShape.PointingHandCursor)
        b.setFixedHeight(28)
        b.setToolTip("Clique para ver só as lojas deste grupo (clique de novo para limpar)")
        b.setStyleSheet(f"""
            QPushButton {{ background: transparent; color: {C['TEXTO']}; border: 1px solid {C['BORDA']};
                          border-left: 6px solid {cor}; border-radius: 6px; padding: 0 12px; font-size: 9pt; }}
            QPushButton:hover {{ border-color: {cor}; }}
            QPushButton:checked {{ background: {cor}; color: {cor_texto_sobre(cor)}; font-weight: 700; }}
        """)
        b.clicked.connect(lambda _=False, ch=chave: self._alternar_auditor(ch))
        return b

    def _alternar_auditor(self, chave: str) -> None:
        self._auditor = None if self._auditor == chave else chave
        self._montar_contador()
        self._montar()

    # ── mapa ─────────────────────────────────────────────────────────────────
    def _montar(self, *_args) -> None:
        self._limpar(self._corpo_lay)
        visiveis = filtrar_lojas(self._lojas, self._busca.text(), self._cb_reg.currentData(),
                                 self._resp, self._auditor)
        total = len(self._lojas)
        if not visiveis:
            self._status.setText("Nenhuma loja encontrada." if total else "Nenhuma loja cadastrada.")
            return
        self._status.setText(
            f"Exibindo {len(visiveis)} de {total} loja(s)  ·  clique no cartão para copiar o CNPJ")

        if self._cb_grupo.currentData() == "auditor":
            grupos = self._grupos_por_auditor(visiveis)
        else:
            grupos = self._grupos_por_regional(visiveis)

        for cab_html, grupo in grupos:
            cab = QLabel(cab_html)
            cab.setTextFormat(Qt.TextFormat.RichText)
            cab.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
            self._corpo_lay.addWidget(cab)
            grade = QGridLayout()
            grade.setSpacing(8)
            for col in range(COLUNAS):
                grade.setColumnStretch(col, 1)
            for i, lj in enumerate(sorted(grupo, key=_chave_ordem)):
                user = self._resp.get(normalizar_loja_valor(lj.get("loja", "")))
                reg = normalizar_regional(lj.get("regional", ""))
                cartao = CartaoLoja(lj, COR_REGIONAL.get(reg, COR_REGIONAL["OUTROS"]),
                                    self._nome(user) if user else None, self._cor(user),
                                    self._abre_domingo(normalizar_loja_valor(lj.get("loja", ""))))
                cartao.copiado.connect(lambda cnpj: self._status.setText(f"CNPJ {cnpj} copiado."))
                grade.addWidget(cartao, i // COLUNAS, i % COLUNAS)
            self._corpo_lay.addLayout(grade)
        self._corpo_lay.addStretch()

    def _quebra_auditores(self, lojas: list[dict]) -> str:
        c = contar_responsaveis(lojas, self._resp)
        partes = [
            f"<span style='color:{self._cor(u)}'>●</span> {self._nome(u)} <b>{n}</b>"
            for u, n in sorted(c["por_auditor"].items(), key=lambda kv: (-kv[1], self._nome(kv[0]).lower()))]
        if c["sem_responsavel"]:
            partes.append(f"<span style='color:{COR_SEM_RESP}'>●</span> sem responsável <b>{c['sem_responsavel']}</b>")
        return "&nbsp;&nbsp;&nbsp;".join(partes)

    def _grupos_por_regional(self, lojas: list[dict]):
        for reg, grupo in agrupar_por_regional(lojas):
            cor = COR_REGIONAL.get(reg, COR_REGIONAL["OUTROS"])
            yield (f"<span style='color:{cor};font-weight:700;letter-spacing:1px'>{reg} — "
                   f"{NOME_REGIONAL.get(reg, reg)}</span> &nbsp;·&nbsp; <b>{len(grupo)}</b> loja(s)"
                   f"&nbsp;&nbsp;&nbsp;&nbsp;{self._quebra_auditores(grupo)}", grupo)

    def _grupos_por_auditor(self, lojas: list[dict]):
        por: dict[str, list[dict]] = {}
        for lj in lojas:
            por.setdefault(self._resp.get(normalizar_loja_valor(lj.get("loja", ""))) or SEM_RESP, []).append(lj)
        ordem = sorted((u for u in por if u != SEM_RESP), key=lambda u: self._nome(u).lower())
        if SEM_RESP in por:
            ordem.append(SEM_RESP)
        for u in ordem:
            grupo = por[u]
            cor = COR_SEM_RESP if u == SEM_RESP else self._cor(u)
            nome = "Sem responsável" if u == SEM_RESP else self._nome(u)
            regs = " &nbsp;".join(
                f"<span style='color:{COR_REGIONAL.get(r, COR_REGIONAL['OUTROS'])}'>{r}</span> {len(g)}"
                for r, g in agrupar_por_regional(grupo))
            yield (f"<span style='color:{cor};font-weight:700;font-size:10pt'>● {nome}</span> "
                   f"&nbsp;·&nbsp; <b>{len(grupo)}</b> loja(s)&nbsp;&nbsp;&nbsp;&nbsp;{regs}", grupo)
