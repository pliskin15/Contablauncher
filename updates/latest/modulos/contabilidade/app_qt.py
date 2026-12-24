"""
app_qt.py — janela do módulo Contabilidade em PyQt6, no padrão visual do Prisma.

Moldura comum (plataforma/ui/moldura.py): cabeçalho escuro, guias, tema claro/escuro, foto e o
botão "Módulos". Telas:
    menu            → ui_qt/inicio.py  (busca, usadas recentemente, grupos)
    perfil          → ui_qt/perfil.py
    tela:<título>   → telas já refeitas em PyQt6 (MIGRADAS); as demais abrem em janela própria,
                      ainda no visual antigo (ui_qt/janelas_antigas.py → menu_principal.abrir_tela_avulsa)

Regras de acesso: as mesmas do menu antigo (core.auth.modulos_permitidos pela função do usuário).
"""
from __future__ import annotations

import logging
import sys
from typing import Callable

from PyQt6.QtWidgets import QApplication, QMessageBox, QWidget

import catalogo
from core import auth

log = logging.getLogger(__name__)

def _conciliacoes(_win) -> QWidget:
    """Cartões (Getnet), PIX QR Code e PIX Maquineta — as mesmas do Caixa (regras mais atuais)."""
    from compartilhado.conciliacao.tela import ConciliacaoWidget
    return ConciliacaoWidget()


def _goodcard(_win) -> QWidget:
    """Vendas GOODCARD × Razão (regras em core/goodcard.py, as mesmas da tela antiga)."""
    from ui_qt.goodcard import TelaGoodcard
    return TelaGoodcard()


def _tef(_win) -> QWidget:
    """Autorização (Transações) × AUTHO (Banco) — regras em conciliacao/tef_regras.py."""
    from ui_qt.tef import TelaTef
    return TelaTef()


def _ticketlog(_win) -> QWidget:
    """Ticket Log × Razão, dia a dia — regras em ticketlog.py."""
    from ui_qt.ticketlog import TelaTicketLog
    return TelaTicketLog()


def _energia(_win) -> QWidget:
    """Razão × relatório de NF (PDF) por filial — regras em energia_regras.py."""
    from ui_qt.energia import TelaEnergia
    return TelaEnergia()


def _adiantamentos(_win) -> QWidget:
    """Balancete × Financeiro e Balancete × Adiantamento — regras em adiantamento/regras_*.py."""
    from ui_qt.adiantamentos import TelaAdiantamentos
    return TelaAdiantamentos()


def _conciliador(_win) -> QWidget:
    """Contas 989/1677 e Livro Fiscal de Entrada — regras em conciliador/regras_*.py."""
    from ui_qt.conciliador import TelaConciliador
    return TelaConciliador()


def _robo_busca(_win) -> QWidget:
    """Varre Excel de uma pasta e exporta as linhas do Histórico buscado — regras em tarifas_regras.py."""
    from ui_qt.tarifas import TelaRoboBusca
    return TelaRoboBusca()


def _conferencia(_win) -> QWidget:
    """Totais por filial e CFOP, Legado x Protheus — regras em conferencia_regras.py."""
    from ui_qt.conferencia import TelaConferencia
    return TelaConferencia()


def _dai(_win) -> QWidget:
    """Documentos de Importação na SEFAZ-AM (GDDI) — regras em dai_regras.py."""
    from ui_qt.dai import TelaDAI
    return TelaDAI()


def _cte(_win) -> QWidget:
    """CT-e pela chave (cache da Distribuição DF-e) e transportadora das NF-e — regras em cte/."""
    from ui_qt.cte import TelaCte
    from core import auth
    from fiscal import xml_banco
    return TelaCte(cache=xml_banco.cache_padrao(auth.usuario_publico().get("username", "")))


def _nfe_impostos(_win) -> QWidget:
    """Consulta NF-e – Impostos (vinda do ZMP-Consultas) — regras em fiscal/nfe_impostos.py e fiscal/xml_banco.py."""
    from ui_qt.nfe_impostos import TelaNfeImpostos
    return TelaNfeImpostos()


def _conversor(_win) -> QWidget:
    """Banco Geral → Modelo ICMS Unificado — regras em transmit_regras.py."""
    from ui_qt.transmit import TelaConversor
    return TelaConversor()


def _notas(_win) -> QWidget:
    """Notas pendentes e em atraso — regras em notas/regras_*.py."""
    from ui_qt.notas import TelaNotas
    return TelaNotas()


def _obrigacoes(_win) -> QWidget:
    """Controle de Obrigações (Supabase, com auditoria do usuário do login) — regras em obrigacoes/."""
    from ui_qt.obrigacoes import TelaObrigacoes
    return TelaObrigacoes(auth.usuario_publico())


def _livro_fiscal(_win) -> QWidget:
    """Livro × relatórios e livro × contabilidade — regras em livro_fiscal_regras.py."""
    from ui_qt.livro_fiscal import TelaLivroFiscal
    return TelaLivroFiscal()


def _central_fiscal(_win) -> QWidget:
    """SF1, Legado x Protheus, TES, despesas, devolução, conversor CSV, C170, EFD e histórico — regras em fiscal/."""
    from ui_qt.fiscal import TelaCentralFiscal
    return TelaCentralFiscal()


def _protheus(_win) -> QWidget:
    """Lançamentos em lote → TXT do Protheus — regras em protheus/txt_layout.py e protheus/lote.py."""
    from ui_qt.protheus import TelaGeradorTXT
    return TelaGeradorTXT()


def _importacoes(_win) -> QWidget:
    """Leitor de DI (BAP/Padrão): rateio por item e tabela de produtos — regras em importacao_regras.py."""
    from ui_qt.importacoes import TelaImportacoes
    return TelaImportacoes()


def _cofre(_win) -> QWidget:
    """Prossegur e Brinks: painel de conciliação, depósitos e créditos — regras em cofre/."""
    from ui_qt.cofre import TelaCofre
    return TelaCofre()


def _mapa_lojas(_win) -> QWidget:
    """Lojas por regional ou auditor, com CNPJ — a mesma tela do Caixa (compartilhado/lojas), só consulta."""
    from ui_qt.mapa_lojas import TelaMapaLojasContab
    return TelaMapaLojasContab()


def _folha(_win) -> QWidget:
    """Conta × Folha Analítica (PDF) × Razão — regras em folha_regras.py."""
    from ui_qt.folha import TelaFolha
    return TelaFolha()


# título → fábrica(janela) das telas já refeitas em PyQt6 (abrem dentro da guia)
MIGRADAS: dict[str, Callable[[object], QWidget]] = {
    "Conciliador GETNET e PIX": _conciliacoes,
    "Vendas GOODCARD": _goodcard,
    "TEF Autorização": _tef,
    "Relatório Ticket Log": _ticketlog,
    "Conciliação de Energia": _energia,
    "Adiantamentos": _adiantamentos,
    "Conciliador de Contas e Livro Entrada": _conciliador,
    "Robô de Busca": _robo_busca,
    "Conferência Legado x Protheus": _conferencia,
    "Consulta DAI": _dai,
    "Consulta CT-e": _cte,
    "Consulta NF-e – Impostos": _nfe_impostos,
    "Conversor NF-e": _conversor,
    "Notas Fiscais": _notas,
    "Controle de Obrigações": _obrigacoes,
    "Livro Fiscal Saída": _livro_fiscal,
    "Central Fiscal": _central_fiscal,
    "Gerador TXT Protheus": _protheus,
    "Importações": _importacoes,
    "Cofre": _cofre,
    "Mapa de Lojas": _mapa_lojas,
    "Folha de Pagamento x Contábil": _folha,
}


def abrir_tela_avulsa(titulo: str, usuario: dict | None = None) -> None:
    """Uma tela antiga sozinha (processo próprio). Chamado pela plataforma com PLATAFORMA_TELA."""
    import menu_principal
    menu_principal.abrir_tela_avulsa(titulo, usuario)


def _permitidos() -> set[str] | None:
    try:
        return auth.modulos_permitidos()
    except Exception:
        log.warning("Funções indisponíveis: mostrando todas as telas.", exc_info=True)
        return None


def montar_janela(usuario: dict):
    from plataforma.ui.moldura import JanelaModulo, Workspace
    from ui_qt.inicio import Recentes, TelaInicio
    from ui_qt.janelas_antigas import JanelasAntigas
    from ui_qt.perfil import TelaPerfil

    win = JanelaModulo("Contabilidade")
    win.usuario = usuario
    win.atualizar_usuario(usuario.get("nome") or usuario.get("username", ""), usuario.get("role", ""),
                          usuario.get("foto"))
    antigas = JanelasAntigas(lambda: auth.get_current_user() or win.usuario, parent=win)
    inicios: list[TelaInicio] = []

    def ao_abrindo(titulo: str, abrindo: bool) -> None:
        for t in list(inicios):
            try:
                t.marcar_abrindo(titulo, abrindo)
            except RuntimeError:
                inicios.remove(t)

    antigas.abrindo.connect(ao_abrindo)
    antigas.falhou.connect(lambda titulo, msg: QMessageBox.critical(
        win, titulo, f"Não foi possível abrir “{titulo}”.\n\n{msg}"))

    def abrir(tela: catalogo.Tela, ws) -> None:
        if tela.titulo in MIGRADAS:
            ws.mostrar(tela.rota)
        else:
            antigas.abrir(tela.titulo)

    def titulo_de(rota: str) -> str:
        if rota == "menu":
            return "Início"
        if rota == "perfil":
            return "Perfil"
        return rota.removeprefix("tela:")

    def salvar_perfil(u: dict) -> None:
        win.usuario = {**win.usuario, **u}
        auth.set_current_user(win.usuario)
        win.atualizar_usuario(win.usuario.get("nome", ""), win.usuario.get("role", ""), win.usuario.get("foto"))

    def criar_tela(chave: str, ws):
        if chave == "menu":
            t = TelaInicio(catalogo.telas_permitidas(_permitidos()), Recentes(win.usuario.get("username", "")))
            t.abrir.connect(lambda tela, ws=ws: abrir(tela, ws))
            inicios.append(t)
            return t
        if chave == "perfil":
            p = TelaPerfil(win.usuario)
            p.perfil_salvo.connect(salvar_perfil)
            p.sair.connect(win.close)
            return p
        if chave.startswith("tela:"):
            fabrica = MIGRADAS.get(chave.removeprefix("tela:"))
            return fabrica(win) if fabrica else None
        return None

    win.configurar(lambda: Workspace(criar_tela, titulo_de, voltar_para={"perfil": "menu"}))
    try:
        from core.supabase_config import supabase
        win.configurar_voltar(supabase, usuario, auth.get_current_user)
    except Exception:
        log.warning("Botão Módulos indisponível", exc_info=True)
    return win


def iniciar(usuario: dict | None = None) -> None:
    """Entrada do módulo (plataforma). Sem usuário, pede o login do Prisma."""
    from PyQt6.QtGui import QIcon
    from plataforma import icone
    from plataforma.ui import estilo

    app = QApplication.instance() or QApplication(sys.argv)
    app.setApplicationName("Prisma — Contabilidade")
    if icone.ICONE_ICO.is_file():
        app.setWindowIcon(QIcon(str(icone.ICONE_ICO)))
    estilo.aplicar_tema(app)
    if not usuario:
        from plataforma.ui.login import exigir_login
        usuario = exigir_login()
        if not usuario:
            return
        usuario = {**usuario, **(auth.find_user(usuario["username"], only_active=True) or {})}   # mantém o token
    auth.set_current_user(usuario)
    win = montar_janela(usuario)
    win.showMaximized()
    app.exec()
