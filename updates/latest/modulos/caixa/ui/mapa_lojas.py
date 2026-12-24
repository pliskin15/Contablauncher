"""
ui/mapa_lojas.py — Mapa de Lojas do Caixa, visível para qualquer usuário.

A tela é a comum (compartilhado/lojas/mapa.py, usada também no Contabilidade); aqui ficam a leitura
dos dados e a edição das cores dos auditores, que só existe no Caixa.
"""
from __future__ import annotations

import logging

from PyQt6.QtCore import Qt
from PyQt6.QtGui import QColor
from PyQt6.QtWidgets import QColorDialog, QDialog, QHBoxLayout, QLabel, QMessageBox, QPushButton, QVBoxLayout

from compartilhado.lojas.mapa import (  # noqa: F401  (reexportados)
    PALETA_AUDITORES, SEM_RESP, CartaoLoja, TelaMapaLojas, aplicar_cores, cor_texto_sobre, cor_valida,
    cores_auditores, filtrar_lojas,
)
from core.analise_logic import contar_responsaveis  # noqa: F401
from core.auth import nomes_usuarios, pode_editar_cores
from core.controle_logic import (
    carregar_cores_mapa, carregar_lojas, carregar_perfis_todos, loja_abre_domingo, salvar_cores_mapa,
)
from theme import COLORS

log = logging.getLogger(__name__)
C = COLORS


def _ler_dados() -> dict:
    lojas, perfis = carregar_lojas(), carregar_perfis_todos()
    try:
        nomes = nomes_usuarios()
    except Exception:
        log.warning("Não foi possível ler os nomes dos usuários", exc_info=True)
        nomes = {}
    return {"lojas": lojas, "perfis": perfis, "nomes": nomes, "cores": carregar_cores_mapa()}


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


class MapaLojasWidget(TelaMapaLojas):
    def __init__(self, usuario: dict | None = None, parent=None):
        self._usuario = usuario
        super().__init__(_ler_dados, loja_abre_domingo, parent)
        self._btn_cores = QPushButton("🎨 Cores")
        self._btn_cores.setObjectName("btn_secundario")
        self._btn_cores.setFixedHeight(32)
        self._btn_cores.setToolTip("Mudar a cor de cada auditor (vale para todos)")
        self._btn_cores.clicked.connect(self._editar_cores)
        self._acoes.addWidget(self._btn_cores)          # antes do setVisible: sem dono ele abriria como janela
        self._btn_cores.setVisible(pode_editar_cores(usuario))
        self._btn_cores.setEnabled(False)               # habilita quando os dados chegarem

    def _on_dados(self, d: dict) -> None:
        super()._on_dados(d)
        self._btn_cores.setEnabled(True)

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
