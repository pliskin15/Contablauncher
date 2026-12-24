"""
compartilhado/lojas/dados.py — leitura do Mapa de Lojas no Supabase (as tabelas são do Caixa).

Cada módulo passa o seu próprio cliente. Só leitura, e os erros de rede sobem para quem chamou.
"""
from __future__ import annotations

from compartilhado.base.helpers import normalizar_regional
from compartilhado.lojas.regras import sem_teste

# Cores dos auditores no mapa: documento próprio dentro da tabela analise_vales_doc.
ID_CORES_MAPA = "mapa_lojas_cores"


def ler_lojas(cliente) -> list[dict]:
    """[{loja, cnpj, regional}] do cadastro de lojas."""
    dados = cliente.table("lojas").select("*").order("id").execute().data or []
    return [{"loja": d.get("loja", "Sem Nome"), "cnpj": d.get("cnpj", ""),
             "regional": normalizar_regional(d.get("regional", ""))} for d in dados]


def ler_perfis_todos(cliente) -> list[dict]:
    """Perfis de todos os auditores, com `usuario_dono` em cada um e sem o perfil "teste"."""
    linhas = (cliente.table("perfis").select("doc,usuario_dono")
              .order("created_at", desc=True).execute().data or [])
    out = []
    for row in linhas:
        doc = dict(row.get("doc") or {})
        doc.setdefault("usuario_dono", row.get("usuario_dono") or "")
        out.append(doc)
    return sem_teste(out)


def ler_cores_mapa(cliente) -> dict[str, str]:
    """{username: '#rrggbb'} escolhido no Caixa ({} se ninguém escolheu)."""
    data = cliente.table("analise_vales_doc").select("doc").eq("id", ID_CORES_MAPA).limit(1).execute().data or []
    if data and isinstance(data[0].get("doc"), dict):
        return {str(k): str(v) for k, v in data[0]["doc"].items()}
    return {}
