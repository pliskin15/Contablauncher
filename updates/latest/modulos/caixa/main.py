"""
main.py
Entry point do Prisma em PyQt6.
- Exige login antes de exibir a janela principal
- Janela com guias (estilo Explorador): cada guia é um Workspace independente
"""

from __future__ import annotations

import sys

from PyQt6.QtGui import QIcon
from PyQt6.QtWidgets import QApplication, QMessageBox

from config import APP_ID, APP_NAME, APP_VERSION, ICON_ICO, ICON_PATH
from core.logs import configurar_logging
from core.auth import get_current_user, load_users, set_current_user
from theme import aplicar_tema
from ui.base_window import MainWindow
from ui.login import exigir_login
from ui.menu import (
    MenuPerfil,
    MenuPrincipal,
    SubMenuLivroFiscal,
)
from ui.perfil import EditarPerfilWidget, GerenciarUsuariosWidget
from ui.workspace import Workspace


def montar_janela(usuario: dict) -> MainWindow:
    """Cria a janela principal com guias para o usuário logado."""
    # ── JANELA PRINCIPAL ─────────────────────────────────────────────────────
    win = MainWindow()
    win.atualizar_usuario(
        nome=usuario.get("nome", "Usuário"),
        role=usuario.get("role", ""),
        foto_path=usuario.get("foto"),
    )

    # ── GUIAS / TELAS ────────────────────────────────────────────────────────
    # Cada guia tem o seu Workspace; as telas são criadas sob demanda por guia.
    role = usuario.get("role", "auditor")

    TITULOS = {"menu": "Início"}
    for _ico, nome, _desc, rota in MenuPrincipal._MODULOS:
        TITULOS[rota] = nome
    for rota in ("livro_fiscal_relatorios", "livro_fiscal_contabilidade"):
        TITULOS[rota] = TITULOS["livro_fiscal"]
    for rota in ("conciliacao_cartoes", "conciliacao_pix_qrcode", "conciliacao_pix_maquineta"):
        TITULOS[rota] = TITULOS["conciliacao"]
    for rota in ("perfil", "editar_perfil", "gerenciar_usuarios"):
        TITULOS[rota] = "Perfil"

    def _titulo_de(rota: str) -> str:
        return TITULOS.get(rota, rota)

    def _apos_salvar_perfil(u: dict, ws) -> None:
        set_current_user(u)
        win.atualizar_usuario(u.get("nome", ""), u.get("role", ""), u.get("foto"))
        ws.mostrar("menu")

    def _criar_tela(chave: str, ws):
        # Imports lazy: reduzem o tempo de boot e evitam ciclos
        if chave == "menu":
            return MenuPrincipal(usuario)
        if chave == "perfil":
            w = MenuPerfil()
            w.atualizar_role(role)
            w.sair.connect(lambda: (win.close(), sys.exit(0)))
            return w
        if chave == "editar_perfil":
            w = EditarPerfilWidget(usuario)
            w.salvo.connect(lambda u: _apos_salvar_perfil(u, ws))
            return w
        if chave == "gerenciar_usuarios":
            return GerenciarUsuariosWidget(usuario)
        if chave == "livro_fiscal":
            return SubMenuLivroFiscal()
        if chave == "livro_fiscal_view":
            from ui.livro_fiscal import LivroFiscalWidget
            return LivroFiscalWidget()
        if chave == "memorando":
            from ui.memorando import MemorandoWidget
            return MemorandoWidget()
        if chave == "conciliacao":
            from ui.conciliacao import ConciliacaoWidget
            return ConciliacaoWidget()
        if chave == "controle_lojas":
            from ui.controle_lojas import ControleLojaWidget
            return ControleLojaWidget(usuario)
        if chave == "controle_termos":
            from ui.controle_termos import ControleTermosWidget
            return ControleTermosWidget(usuario)
        if chave == "indicadores_prazo":
            from ui.indicadores_prazo import IndicadoresPrazoWidget
            return IndicadoresPrazoWidget(usuario)
        if chave == "analise":
            from ui.analise import AnaliseWidget
            return AnaliseWidget(usuario)
        if chave == "mapa_lojas":
            from ui.mapa_lojas import MapaLojasWidget
            return MapaLojasWidget(usuario)
        if chave == "cofre":
            from ui.cofre import CofreWidget
            return CofreWidget(usuario)
        if chave == "pastas":
            from ui.pastas import PastasWidget
            return PastasWidget(usuario)
        return None

    win.configurar(lambda: Workspace(_criar_tela, _titulo_de))
    win.configurar_voltar(usuario)
    win.configurar_resumo(usuario)
    win.configurar_novidades(usuario)
    return win


def main(usuario: dict | None = None) -> None:
    """`usuario` já autenticado (login único da Plataforma) dispensa a tela de login."""
    configurar_logging()
    # DPI awareness (Windows) — silencioso sem admin
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except (AttributeError, OSError):
        pass

    # Identidade própria na barra de tarefas (sem isso o Windows agrupa com o Python e perde o ícone)
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_ID)
    except (AttributeError, OSError):
        pass

    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    for caminho in (ICON_ICO, ICON_PATH):          # ícone padrão de todas as janelas (login, diálogos…)
        if caminho.exists():
            app.setWindowIcon(QIcon(str(caminho)))
            break
    app.setApplicationVersion(APP_VERSION)
    aplicar_tema(app)

    # ── LOGIN ────────────────────────────────────────────────────────────────
    if not usuario:
        usuario = exigir_login()
    if not usuario:
        sys.exit(0)

    set_current_user(usuario)

    win = montar_janela(usuario)
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
