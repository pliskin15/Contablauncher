"""
ui_qt/mapa_lojas.py — Mapa de Lojas no Contabilidade: a mesma tela do Caixa, só para consulta.

A tela e as regras ficam em compartilhado/lojas/. As cores dos auditores são as escolhidas no Caixa.
"""
from __future__ import annotations

import logging

from compartilhado.lojas import dados
from compartilhado.lojas.mapa import TelaMapaLojas
from core.supabase_config import supabase

log = logging.getLogger(__name__)


def _nomes_usuarios() -> dict[str, str]:
    """{username: nome de exibição}."""
    try:
        from plataforma import usuarios                 # controle único de usuários (v7.19 em diante)
    except ImportError:
        res = supabase.table("usuarios").select("username,nome").execute()
        return {r["username"]: (r.get("nome") or r["username"]) for r in (res.data or []) if r.get("username")}
    usuarios.usar_cliente(supabase)
    return usuarios.nomes()


def _opcional(ler, padrao, aviso: str):
    """Nomes e cores são enfeite: se falharem, o mapa abre mesmo assim."""
    try:
        return ler()
    except Exception:
        log.warning(aviso, exc_info=True)
        return padrao


def ler_dados() -> dict:
    return {
        "lojas": dados.ler_lojas(supabase),
        "perfis": dados.ler_perfis_todos(supabase),
        "nomes": _opcional(_nomes_usuarios, {}, "Não foi possível ler os nomes dos usuários"),
        "cores": _opcional(lambda: dados.ler_cores_mapa(supabase), {}, "Não foi possível ler as cores do mapa"),
    }


class TelaMapaLojasContab(TelaMapaLojas):
    def __init__(self, parent=None):
        super().__init__(ler_dados, parent=parent)
