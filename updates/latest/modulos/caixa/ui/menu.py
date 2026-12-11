"""
ui/menu.py — Menu principal e submenus do Prisma
"""
from __future__ import annotations

import logging
from datetime import date

from PyQt6.QtCore import Qt, pyqtSignal
from PyQt6.QtWidgets import (
    QFrame, QGridLayout, QHBoxLayout, QLabel,
    QPushButton, QSizePolicy, QSpacerItem, QVBoxLayout, QWidget,
)
from config import MESES_PTBR
from theme import COLORS
from ui.workers_base import WorkerCancelavel

log = logging.getLogger(__name__)

C = COLORS

# ─────────────────────────────────────────────────────────────────────────────
# BOTÃO DE MÓDULO — card clicável com ícone + título + descrição
# ─────────────────────────────────────────────────────────────────────────────

G_SETA, G_ALERTA = "\uE76C", "\uE7BA"


class ModuleCard(QFrame):
    """Card do módulo: ícone em quadro azul claro, título, descrição e seta."""
    clicked = pyqtSignal()

    def __init__(self, icone: str, titulo: str, descricao: str, parent=None):
        super().__init__(parent)
        self.setObjectName("modulo_card")
        self.setAttribute(Qt.WidgetAttribute.WA_Hover)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setAccessibleName(titulo)
        self.setFixedHeight(84 if descricao else 64)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)

        layout = QHBoxLayout(self)
        layout.setContentsMargins(16, 12, 16, 12)
        layout.setSpacing(14)

        lbl_ico = QLabel(icone)
        lbl_ico.setObjectName("modulo_icone")
        lbl_ico.setFixedSize(40, 40)
        lbl_ico.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(lbl_ico)

        textos = QVBoxLayout()
        textos.setSpacing(2)
        lbl_titulo = QLabel(titulo)
        lbl_titulo.setObjectName("modulo_titulo")
        textos.addWidget(lbl_titulo)
        if descricao:
            lbl_desc = QLabel(descricao)
            lbl_desc.setObjectName("modulo_desc")
            textos.addWidget(lbl_desc)
        layout.addLayout(textos, 1)

        seta = QLabel(G_SETA)
        seta.setObjectName("modulo_seta")
        layout.addWidget(seta)

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self.clicked.emit()
        super().mousePressEvent(event)

    def keyPressEvent(self, event):
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter, Qt.Key.Key_Space):
            self.clicked.emit()
            return
        super().keyPressEvent(event)


# ─────────────────────────────────────────────────────────────────────────────
# WORKER DO RESUMO DO MÊS — usado pelo resumo fixo do cabeçalho (ui/resumo_topo.py)
# ─────────────────────────────────────────────────────────────────────────────

class _PainelWorker(WorkerCancelavel):
    concluido = pyqtSignal(dict)

    def __init__(self, usuario: dict, mes: str, ano: int):
        super().__init__()
        self._usuario, self._mes, self._ano = usuario, mes, ano

    def executar(self):
        from core.analise_logic import resumo_painel
        from core.controle_logic import carregar_perfis
        perfis = carregar_perfis(self._usuario)
        self.concluido.emit(resumo_painel(perfis, self._mes, self._ano))


# ─────────────────────────────────────────────────────────────────────────────
# ALERTA "LOJAS FALTANDO" — para todos os usuários; some sozinho se estiver tudo certo
# ─────────────────────────────────────────────────────────────────────────────

class _AlertaWorker(WorkerCancelavel):
    concluido = pyqtSignal(dict)

    def executar(self):
        from core.analise_logic import lojas_faltantes, responsaveis_do_periodo
        from core.controle_logic import carregar_lojas, carregar_perfis_todos
        from core.helpers import normalizar_loja_valor
        lojas = carregar_lojas()
        if not lojas:                                  # sem lista de lojas (ex.: falha de rede): não alerta
            self.concluido.emit({"sem_responsavel": [], "fora_da_tabela": [], "mes": ""})
            return
        chaves = {normalizar_loja_valor(lj.get("loja", "")) for lj in lojas}
        resp, mes = responsaveis_do_periodo(carregar_perfis_todos(), chaves)
        r = lojas_faltantes(lojas, resp)
        r["mes"] = mes
        self.concluido.emit(r)


class AlertaLojas(QFrame):
    """Faixa de aviso no menu principal; o botão abre o Mapa de Lojas."""
    abrir_mapa = pyqtSignal()

    MAX_LISTADAS = 12

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("alerta_lojas")
        self._lay = QHBoxLayout(self)
        self._lay.setContentsMargins(16, 10, 16, 10)
        self._lay.setSpacing(12)
        self.hide()
        self._worker = _AlertaWorker()
        self._worker.concluido.connect(self._preencher)
        self._worker.erro.connect(lambda m: log.warning("Alerta de lojas indisponível: %s", m))
        self._worker.start()

    @classmethod
    def _lista(cls, itens: list[str]) -> str:
        vis = ", ".join(itens[:cls.MAX_LISTADAS])
        extra = len(itens) - cls.MAX_LISTADAS
        return vis + (f" e mais {extra}" if extra > 0 else "")

    def _preencher(self, r: dict) -> None:
        sem, fora = r.get("sem_responsavel") or [], r.get("fora_da_tabela") or []
        if not sem and not fora:
            return
        linhas = []
        if sem:
            n = len(sem)
            linhas.append(f"<b>{n} loja{'s' if n > 1 else ''} sem auditor responsável</b> em "
                          f"{r.get('mes', '')}: {self._lista(sem)}")
        if fora:
            n = len(fora)
            linhas.append(f"<b>{n} loja{'s' if n > 1 else ''} nos perfis dos auditores, mas fora da lista "
                          f"de lojas</b>: {self._lista(fora)}")
        icone = QLabel(G_ALERTA)
        icone.setObjectName("alerta_icone")
        texto = QLabel("<br>".join(linhas))
        texto.setObjectName("alerta_texto")
        texto.setTextFormat(Qt.TextFormat.RichText)
        texto.setWordWrap(True)
        btn = QPushButton("Ver no Mapa")
        btn.setObjectName("btn_secundario")
        btn.setFixedHeight(32)
        btn.setCursor(Qt.CursorShape.PointingHandCursor)
        btn.clicked.connect(self.abrir_mapa)
        self._lay.addWidget(icone, 0, Qt.AlignmentFlag.AlignTop)
        self._lay.addWidget(texto, 1)
        self._lay.addWidget(btn, 0, Qt.AlignmentFlag.AlignVCenter)
        self.show()


# ─────────────────────────────────────────────────────────────────────────────
# MENU PRINCIPAL
# ─────────────────────────────────────────────────────────────────────────────

class MenuPrincipal(QWidget):
    navegar = pyqtSignal(str)

    # (ícone Segoe Fluent, título, descrição, rota) — ordem = ordem de uso no fechamento
    _MODULOS = [
        ("\uE8EF", "Conferência de Caixa", "Memorando, remessas e dinheiro remetido", "memorando"),
        ("\uE895", "Conciliação",          "Cartões, PIX QR Code e Maquineta",        "conciliacao"),
        ("\uE825", "Cofre",                "Depósitos e créditos das suas lojas no mês", "cofre"),
        ("\uE9D5", "Controle de Lojas",    "Painel de perfis e status de entrega",    "controle_lojas"),
        ("\uE8A5", "Controle de Termos (TESTE)", "Em teste: não usar ainda",  "controle_termos"),
        ("\uE9F9", "Indicadores de Prazo (TESTE)", "Em teste: onde o caixa atrasa e com quem", "indicadores_prazo"),
        ("\uE9D2", "Análise",              "Resultado mensal por loja e regional",    "analise"),
        ("\uE8F1", "Livro Fiscal",         "Relatórios e análise contábil",           "livro_fiscal"),
        ("\uE707", "Mapa de Lojas",        "Lojas por regional, com CNPJ",            "mapa_lojas"),
        ("\uE8B7", "Gerador de Pastas",    "Estrutura de pastas por perfil",          "pastas"),
    ]

    def __init__(self, usuario: dict | None = None, parent=None):
        super().__init__(parent)
        root = QVBoxLayout(self)
        root.setContentsMargins(40, 28, 40, 24)
        root.setSpacing(0)

        titulo = QLabel("Início")
        titulo.setObjectName("tela_titulo")
        root.addWidget(titulo)
        root.addSpacing(4)
        sub = QLabel("Conferência e controle do caixa das lojas.")
        sub.setObjectName("tela_sub")
        root.addWidget(sub)
        root.addSpacing(20)

        self._alerta = AlertaLojas()
        self._alerta.abrir_mapa.connect(lambda: self.navegar.emit("mapa_lojas"))
        root.addWidget(self._alerta)
        root.addSpacing(12)


        saud = QLabel("Módulos")
        saud.setObjectName("grupo_titulo")
        root.addWidget(saud)
        root.addSpacing(10)

        grid = QGridLayout()
        grid.setSpacing(12)
        for i, (ico, titulo, desc, dest) in enumerate(self._MODULOS):
            card = ModuleCard(ico, titulo, desc)
            card.clicked.connect(lambda d=dest: self.navegar.emit(d))
            grid.addWidget(card, i // 3, i % 3)
        root.addLayout(grid)
        root.addStretch()


# ─────────────────────────────────────────────────────────────────────────────
# MENU PERFIL
# ─────────────────────────────────────────────────────────────────────────────

def _btn_acao(texto: str, perigo: bool = False) -> QPushButton:
    b = QPushButton(texto)
    b.setFixedHeight(44)
    b.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
    b.setCursor(Qt.CursorShape.PointingHandCursor)
    if perigo:
        b.setObjectName("btn_perigo")
    return b


class MenuPerfil(QWidget):
    navegar = pyqtSignal(str)
    sair    = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(40, 28, 40, 28)
        layout.setSpacing(8)
        layout.setAlignment(Qt.AlignmentFlag.AlignTop)

        titulo = QLabel("Perfil")
        titulo.setObjectName("tela_titulo")
        layout.addWidget(titulo)
        sub = QLabel("Seus dados, usuários e suporte.")
        sub.setObjectName("tela_sub")
        layout.addWidget(sub)
        layout.addSpacing(12)

        self._btn_editar = _btn_acao("Editar Perfil")
        self._btn_editar.setObjectName("btn_secundario")
        self._btn_editar.clicked.connect(lambda: self.navegar.emit("editar_perfil"))
        layout.addWidget(self._btn_editar)

        self._btn_gerenciar = _btn_acao("Gerenciar Usuários")
        self._btn_gerenciar.setObjectName("btn_secundario")
        self._btn_gerenciar.clicked.connect(lambda: self.navegar.emit("gerenciar_usuarios"))
        self._btn_gerenciar.hide()
        layout.addWidget(self._btn_gerenciar)

        self._btn_relatorio = _btn_acao("Gerar relatório de problemas")
        self._btn_relatorio.setObjectName("btn_secundario")
        self._btn_relatorio.setToolTip("Cria um arquivo .zip com os registros do sistema para enviar ao suporte")
        self._btn_relatorio.clicked.connect(self._gerar_relatorio)
        layout.addWidget(self._btn_relatorio)

        self._btn_voltar = _btn_acao("Voltar ao início")
        self._btn_voltar.setObjectName("btn_secundario")
        self._btn_voltar.clicked.connect(lambda: self.navegar.emit("menu"))
        layout.addWidget(self._btn_voltar)

        layout.addItem(QSpacerItem(0, 20, QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Expanding))

        self._btn_sair = _btn_acao("Sair do Sistema", perigo=True)
        self._btn_sair.clicked.connect(self.sair)
        layout.addWidget(self._btn_sair)

    def _gerar_relatorio(self) -> None:
        from datetime import datetime
        from PyQt6.QtWidgets import QFileDialog, QMessageBox
        from core.logs import gerar_relatorio
        caminho, _ = QFileDialog.getSaveFileName(
            self, "Salvar relatório", f"prisma_relatorio_{datetime.now():%Y%m%d_%H%M}.zip",
            "Arquivo ZIP (*.zip)")
        if not caminho:
            return
        try:
            gerar_relatorio(caminho)
            QMessageBox.information(
                self, "Relatório gerado",
                f"Arquivo salvo em:\n{caminho}\n\nEnvie-o ao responsável pelo sistema.")
        except Exception as e:
            QMessageBox.critical(self, "Erro", f"Não foi possível gerar o relatório:\n{e}")

    def atualizar_role(self, role: str) -> None:
        self._btn_gerenciar.setVisible(role == "admin")


# ─────────────────────────────────────────────────────────────────────────────
# SUBMENU BASE
# ─────────────────────────────────────────────────────────────────────────────

class SubMenuBase(QWidget):
    navegar = pyqtSignal(str)

    def __init__(self, titulo_txt: str, botoes: list[tuple[str, str, str]], parent=None):
        super().__init__(parent)
        root = QVBoxLayout(self)
        root.setContentsMargins(40, 28, 40, 24)
        root.setSpacing(10)
        root.setAlignment(Qt.AlignmentFlag.AlignTop)

        lbl = QLabel(titulo_txt)
        lbl.setObjectName("tela_titulo")
        root.addWidget(lbl)
        root.addSpacing(6)

        for ico, texto, dest in botoes:
            card = ModuleCard(ico, texto, "")
            card.setFixedHeight(64)
            card.clicked.connect(lambda d=dest: self.navegar.emit(d))
            root.addWidget(card)

        root.addStretch()

        btn_v = QPushButton("Voltar ao início")
        btn_v.setFixedHeight(40)
        btn_v.setObjectName("btn_secundario")
        btn_v.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_v.clicked.connect(lambda: self.navegar.emit("menu"))
        root.addWidget(btn_v)


class SubMenuLivroFiscal(SubMenuBase):
    def __init__(self, parent=None):
        super().__init__("Livro Fiscal", [
            ("\uE9F9", "Livro Fiscal × Relatórios",   "livro_fiscal_relatorios"),
            ("\uE8EF", "Livro Fiscal × Contabilidade", "livro_fiscal_contabilidade"),
        ], parent)


class SubMenuConciliacao(SubMenuBase):
    def __init__(self, parent=None):
        super().__init__("Conciliação", [
            ("\uE8C7", "Conciliador de Cartões",    "conciliacao_cartoes"),
            ("\uED14", "Conciliador PIX QR Code",   "conciliacao_pix_qrcode"),
            ("\uE8EA", "Conciliador PIX Maquineta", "conciliacao_pix_maquineta"),
        ], parent)
