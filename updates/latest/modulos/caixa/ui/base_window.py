"""
ui/base_window.py — janela principal do módulo Caixa.

A moldura (cabeçalho escuro, guias, troca de tema, botão "Módulos") é a mesma de todos os módulos
do Prisma: plataforma/ui/moldura.py. Aqui fica só o que é do Caixa: o resumo de desempenho do mês
fixo no centro do cabeçalho.
"""
from __future__ import annotations

from plataforma.ui.moldura import (  # noqa: F401 (reexportados: telas e testes importam daqui)
    AvatarBotao as AvatarButton, BarraGuias, Cabecalho, FaixaGuias, JanelaModulo,
)

from config import ICON_ICO


class Header(Cabecalho):
    """Cabeçalho do Caixa: moldura do Prisma + resumo do mês (ui/resumo_topo.py) no centro."""

    def __init__(self, parent=None):
        super().__init__("Caixa", parent)
        from ui.resumo_topo import ResumoTopo
        self.resumo = ResumoTopo()
        self.definir_centro(self.resumo)

    def resizeEvent(self, e) -> None:
        super().resizeEvent(e)
        outros = self.layout().sizeHint().width() - self.resumo.sizeHint().width()
        self.resumo.ajustar_largura(self.width() - outros - 48)


class MainWindow(JanelaModulo):
    """Cabeçalho + guias. Cada guia é um Workspace (ui/workspace.py)."""

    def __init__(self):
        super().__init__("Caixa", Header(), ICON_ICO)
        self.showMaximized()

    def configurar_resumo(self, usuario: dict | None) -> None:
        """Liga o resumo do mês do cabeçalho aos perfis do usuário (atualiza a cada 10 min)."""
        self.header.resumo.iniciar(usuario)

    def configurar_novidades(self, usuario: dict | None) -> None:
        """Sininho das novidades das lojas (Plataforma Web), à esquerda do botão "Módulos"."""
        if not usuario:
            return
        from ui.fechamento_web import BotaoNovidades
        self.novidades = BotaoNovidades(usuario)
        lay = self.header.layout()
        lay.insertWidget(lay.indexOf(self.header.btn_modulos), self.novidades)
        self.novidades.abrir_dia.connect(self._abrir_dia_fechamento)

    def _abrir_dia_fechamento(self, msg: dict) -> None:
        """Novidade clicada → Controle de Lojas → perfil do mês com a loja → aba Fechamento, no dia."""
        self.ir_para("controle_lojas")
        ws = self.workspace_atual()
        tela = getattr(ws, "_telas", {}).get("controle_lojas") if ws else None
        if tela is not None and hasattr(tela, "abrir_dia_fechamento"):
            tela.abrir_dia_fechamento(msg["loja"], msg["data"], msg["fechamento_id"])

    def configurar_voltar(self, usuario: dict) -> None:
        """Botão "Módulos" se o usuário acessa os dois módulos do Prisma."""
        try:
            from supabase_config import supabase
            from core.auth import get_current_user
        except ImportError:
            return
        super().configurar_voltar(supabase, usuario, get_current_user)
