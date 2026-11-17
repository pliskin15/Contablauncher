"""
ui/mapa_lojas.py — Mapa de Lojas: lojas por regional (ou por auditor), com CNPJ,
auditor responsável e contadores de totais. Visível para qualquer usuário.
Clique no cartão para copiar o CNPJ; clique num auditor do contador para filtrar.
"""
from __future__ import annotations

import logging
import re

from PyQt6.QtCore import Qt, pyqtSignal
from PyQt6.QtGui import QColor, QGuiApplication
from PyQt6.QtWidgets import (
    QColorDialog, QComboBox, QDialog, QFrame, QGridLayout, QHBoxLayout, QLabel,
    QLineEdit, QMessageBox, QPushButton, QScrollArea, QVBoxLayout, QWidget,
)

from config import LOJAS_ABREM_DOMINGO
from core.analise_logic import contar_responsaveis, responsaveis_do_periodo
from core.auth import nomes_usuarios, pode_editar_cores
from core.controle_logic import (
    agrupar_por_regional, carregar_cores_mapa, carregar_lojas, carregar_perfis_todos, salvar_cores_mapa,
)
from core.helpers import formatar_cnpj, normalizar_loja_valor, normalizar_regional
from theme import COLORS
from ui.workers_base import WorkerCancelavel

log = logging.getLogger(__name__)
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

    def executar(self):
        lojas = carregar_lojas()
        perfis = carregar_perfis_todos()
        try:
            nomes = nomes_usuarios()
        except Exception:
            log.warning("Não foi possível ler os nomes dos usuários", exc_info=True)
            nomes = {}

        chaves = {normalizar_loja_valor(lj.get("loja", "")) for lj in lojas}
        resp, mes_usado = responsaveis_do_periodo(perfis, chaves)
        self.concluido.emit({"lojas": lojas, "resp": resp, "nomes": nomes, "mes": mes_usado,
                             "cores": carregar_cores_mapa()})


# ─────────────────────────────────────────────────────────────────────────────
# WIDGETS
# ─────────────────────────────────────────────────────────────────────────────

class CartaoLoja(QFrame):
    copiado = pyqtSignal(str)

    def __init__(self, loja: dict, cor_reg: str, resp_nome: str | None, resp_cor: str, parent=None):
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
        if nome in LOJAS_ABREM_DOMINGO:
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


class DialogCoresAuditores(QDialog):
    """Escolha da cor de cada auditor. `cores` (resultado) só é preenchido ao aceitar."""

    def __init__(self, auditores: list[tuple[str, str]], atuais: dict[str, str],
                 padrao: dict[str, str], parent=None):
        super().__init__(parent)
        self.setWindowTitle("Cores dos auditores")
        self.setModal(True)
        self.setMinimumWidth(380)
        self._padrao = padrao
        self._escolhidas = {u: atuais.get(u) or padrao.get(u) or PALETA_AUDITORES[0] for u, _ in auditores}
        self._botoes: dict[str, QPushButton] = {}
        self.cores: dict[str, str] = {}

        lay = QVBoxLayout(self)
        lay.setContentsMargins(20, 16, 20, 16)
        lay.setSpacing(8)
        info = QLabel("Clique na cor para alterar. A mudança vale para todos os usuários.")
        info.setWordWrap(True)
        info.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
        lay.addWidget(info)

        for user, nome in auditores:
            linha = QHBoxLayout()
            lbl = QLabel(nome)
            lbl.setStyleSheet(f"color:{C['TEXTO']};font-size:10pt;background:transparent;border:none;")
            b = QPushButton()
            b.setFixedSize(90, 28)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(lambda _=False, u=user, n=nome: self._escolher(u, n))
            self._botoes[user] = b
            reset = QPushButton("Padrão")
            reset.setObjectName("btn_secundario")
            reset.setFixedSize(64, 28)
            reset.setToolTip("Voltar à cor padrão")
            reset.clicked.connect(lambda _=False, u=user: self._definir(u, self._padrao.get(u, PALETA_AUDITORES[0])))
            linha.addWidget(lbl, 1)
            linha.addWidget(b)
            linha.addWidget(reset)
            lay.addLayout(linha)
            self._pintar(user)

        self._aviso = QLabel("")
        self._aviso.setWordWrap(True)
        self._aviso.setStyleSheet(f"color:#ffb830;font-size:8.5pt;background:transparent;border:none;")
        lay.addWidget(self._aviso)

        rodape = QHBoxLayout()
        b_pad = QPushButton("Restaurar padrão")
        b_pad.setObjectName("btn_secundario")
        b_pad.clicked.connect(self._restaurar)
        b_ok = QPushButton("Salvar")
        b_ok.clicked.connect(self._salvar)
        b_ca = QPushButton("Cancelar")
        b_ca.setObjectName("btn_secundario")
        b_ca.clicked.connect(self.reject)
        rodape.addWidget(b_pad)
        rodape.addStretch()
        rodape.addWidget(b_ca)
        rodape.addWidget(b_ok)
        lay.addLayout(rodape)
        self._checar_repetidas()

    def _pintar(self, user: str) -> None:
        cor = self._escolhidas[user]
        self._botoes[user].setText(cor.upper())
        self._botoes[user].setStyleSheet(
            f"background:{cor};color:{cor_texto_sobre(cor)};border:1px solid {C['BORDA']};"
            "border-radius:6px;font-size:8pt;font-weight:700;")

    def _definir(self, user: str, cor: str) -> None:
        self._escolhidas[user] = cor.lower()
        self._pintar(user)
        self._checar_repetidas()

    def _escolher(self, user: str, nome: str) -> None:
        nova = QColorDialog.getColor(QColor(self._escolhidas[user]), self, f"Cor de {nome}")
        if nova.isValid():
            self._definir(user, nova.name())

    def _restaurar(self) -> None:
        for u in self._escolhidas:
            self._definir(u, self._padrao.get(u, PALETA_AUDITORES[0]))

    def _checar_repetidas(self) -> None:
        vistas: dict[str, str] = {}
        iguais = []
        for u, c in self._escolhidas.items():
            if c in vistas:
                iguais.append(c.upper())
            vistas[c] = u
        self._aviso.setText("⚠ Há auditores com a mesma cor — fica difícil distingui-los no mapa." if iguais else "")

    def _salvar(self) -> None:
        self.cores = dict(self._escolhidas)
        self.accept()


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


class MapaLojasWidget(QWidget):
    voltar = pyqtSignal()

    def __init__(self, usuario: dict | None = None, parent=None):
        super().__init__(parent)
        self._usuario = usuario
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
        self._btn_cores = QPushButton("🎨 Cores")
        self._btn_cores.setObjectName("btn_secundario")
        self._btn_cores.setFixedHeight(32)
        self._btn_cores.setToolTip("Mudar a cor de cada auditor (vale para todos)")
        self._btn_cores.clicked.connect(self._editar_cores)
        self._btn_cores.setVisible(pode_editar_cores(usuario))
        self._btn_cores.setEnabled(False)               # habilita quando os dados chegarem
        hdr.addWidget(self._btn_cores)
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
        self._worker = _CarregarMapaWorker()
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
        self._btn_cores.setEnabled(True)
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

    # ── cores ────────────────────────────────────────────────────────────────
    def _editar_cores(self) -> None:
        if not pode_editar_cores(self._usuario):
            return
        usados = sorted(set(self._resp.values()), key=lambda u: self._nome(u).lower())
        if not usados:
            QMessageBox.information(self, "Cores", "Ainda não há auditores com lojas neste mês.")
            return
        padrao = cores_auditores({u: self._nome(u) for u in set(usados) | set(self._nomes)})
        dlg = DialogCoresAuditores([(u, self._nome(u)) for u in usados], self._cores, padrao, self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        novas = {**self._cores_salvas, **dlg.cores}
        try:
            salvar_cores_mapa(novas)
        except Exception as e:
            log.exception("Falha ao salvar as cores do mapa")
            QMessageBox.critical(self, "Erro", f"Não foi possível salvar as cores:\n{e}")
            return
        self._cores_salvas = novas
        self._cores = aplicar_cores(padrao, novas)
        self._montar_contador()
        self._montar()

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
                MapaLojasWidget._limpar(item.layout())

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
                                    self._nome(user) if user else None, self._cor(user))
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
