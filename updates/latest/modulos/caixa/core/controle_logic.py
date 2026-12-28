"""
core/controle_logic.py
Lógica pura do Controle de Lojas: Supabase, perfis, lojas, vales, vigências.
Sem dependências de UI.
"""

from __future__ import annotations

import copy
from datetime import date, datetime, timedelta

from config import (
    LOJAS_ABREM_DOMINGO,
    DOMINGO_SEM_LOJAS_DESDE,
    LOJAS_ABREM_SABADO,
    MESES_PTBR,
    REGIONAIS_VALES,
    SABADO_NAO_UTIL_DESDE,
    STATUS_OPCOES,
)
from core.helpers import normalizar_loja_valor, normalizar_regional
from compartilhado.lojas import dados as _dados
from compartilhado.lojas.regras import (  # noqa: F401  (reexportados: o resto do Caixa importa daqui)
    PERFIL_TESTE, _ultimo_dia_com_dado, agrupar_por_regional, chave_vigencia, eh_perfil_teste,
    get_perfis_do_mes, inferir_vigencias, sem_teste, ultimo_dia_mes, ultimo_dia_mes_from_full, vigencia_efetiva,
)
from supabase_config import supabase

import logging
log = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────────────────────
# LOJAS
# ─────────────────────────────────────────────────────────────────────────────

def carregar_lojas() -> list[dict]:
    try:
        return _dados.ler_lojas(supabase)
    except Exception as e:
        log.exception("Erro em %s", __name__)
        log.warning(f"[controle_logic] carregar_lojas: {e}", exc_info=True)
        return []


def loja_abre_domingo(nome_loja: str, data=None) -> bool:
    """A loja abre no domingo `data` (padrão: hoje)? Desde DOMINGO_SEM_LOJAS_DESDE, nenhuma abre."""
    import datetime as _dt
    data = data or _dt.date.today()
    if data >= _dt.date(*DOMINGO_SEM_LOJAS_DESDE):
        return False
    return normalizar_loja_valor(nome_loja) in LOJAS_ABREM_DOMINGO


def eh_dia_util(data: date) -> bool:
    """O dia conta no prazo de entrega? Domingo nunca; sábado, só antes de SABADO_NAO_UTIL_DESDE."""
    if data.weekday() == 5:
        return date(data.year, data.month, data.day) < date(*SABADO_NAO_UTIL_DESDE)
    return data.weekday() != 6


def loja_fechada(nome_loja: str, data: date) -> bool:
    """A loja não abre em `data` (domingo, ou sábado fora de LOJAS_ABREM_SABADO)? O dia vira "Domingo"."""
    if data.weekday() == 6:
        return not loja_abre_domingo(nome_loja, data)
    if data.weekday() == 5 and data >= date(*SABADO_NAO_UTIL_DESDE):
        return normalizar_loja_valor(nome_loja) not in LOJAS_ABREM_SABADO
    return False


# ─────────────────────────────────────────────────────────────────────────────
# PERFIS
# ─────────────────────────────────────────────────────────────────────────────

# ── perfil de TESTE (interação web × Prisma) ─────────────────────────────────
# Um perfil chamado "teste" é só para testar a ligação com a Plataforma Web: só o admin vê, não entra em
# nenhuma conta (Análise, Análise Gestão, Mapa, resumo, troca de auditor…) nem disputa loja com os perfis
# reais. Nele as lojas contam só de TESTE_INICIO a TESTE_FIM e só existe a aba do fechamento web.
TESTE_INICIO = date(2026, 12, 10)
TESTE_FIM = date(2026, 12, 18)


def faixa_do_teste(ano: int, mes: int, n_dias: int) -> tuple[int, int] | None:
    """Dias do mês dentro do período de teste (ini, fim), ou None se o mês não tem dia de teste."""
    ini, fim = max(TESTE_INICIO, date(ano, mes, 1)), min(TESTE_FIM, date(ano, mes, n_dias))
    return (ini.day, fim.day) if ini <= fim else None


def carregar_perfis(usuario: dict, incluir_teste: bool = False) -> list[dict]:
    """Admin vê todos os perfis; auditor/gestor vê apenas os seus.
    O perfil "teste" só vem para o admin e só quando `incluir_teste` (Controle de Lojas)."""
    try:
        role     = (usuario or {}).get("role", "")
        username = (usuario or {}).get("username", "")
        q = supabase.table("perfis").select("doc")
        if role != "admin":
            q = q.eq("usuario_dono", username)
        res  = q.order("created_at", desc=True).execute()
        dados = res.data or []
        docs = [row["doc"] for row in dados]
        return docs if (incluir_teste and role == "admin") else sem_teste(docs)
    except Exception as e:
        log.exception("Erro em %s", __name__)
        log.warning(f"[controle_logic] carregar_perfis: {e}", exc_info=True)
        return []


def carregar_perfis_todos() -> list[dict]:
    """Todos os perfis de todos os usuários — usado só para totais agregados
    (Análise Mensal > Geral). Garante `usuario_dono` em cada doc."""
    try:
        return _dados.ler_perfis_todos(supabase)     # o perfil "teste" nunca entra nos totais
    except Exception as e:
        log.exception("Erro em %s", __name__)
        log.warning(f"[controle_logic] carregar_perfis_todos: {e}", exc_info=True)
        return []


def salvar_perfis(perfis: list[dict], usuario: dict) -> None:
    """Upsert de todos os perfis no Supabase (deduplicado por nome+mes+dono)."""
    perfis_unicos: dict[tuple, dict] = {}
    for p in perfis:
        chave = (p.get("nome", ""), p.get("mes", ""), p.get("usuario_dono", ""))
        perfis_unicos[chave] = p

    rows = []
    for p in perfis_unicos.values():
        doc = dict(p)
        doc.setdefault("planilha",     [])
        doc.setdefault("observacoes",  [])
        doc.setdefault("vouchers",     [])
        doc.setdefault("avaliacoes",   [])
        dono = doc.get("usuario_dono") or (usuario or {}).get("username", "")
        rows.append({
            "nome":          p.get("nome") or "",
            "mes":           p.get("mes")  or "",
            "usuario_dono":  dono,
            "doc":           doc,
        })
    if rows:
        supabase.table("perfis").upsert(rows, on_conflict="nome,mes,usuario_dono").execute()


def foto_perfis(perfis: list[dict]) -> dict[int, dict]:
    """Cópia dos perfis antes de uma alteração, para depois saber quais mudaram."""
    return {id(p): copy.deepcopy(p) for p in perfis}


def perfis_alterados(perfis: list[dict], antes: dict[int, dict]) -> list[dict]:
    """Perfis novos ou modificados desde `foto_perfis`. Só esses devem ir para o banco:
    regravar a lista inteira ressuscita, com dados velhos, o que outra pessoa já mudou."""
    return [p for p in perfis if antes.get(id(p)) != p]


def excluir_perfil(perfil: dict, usuario: dict) -> None:
    """Apaga do Supabase a linha do perfil (chave nome+mes+dono)."""
    dono = perfil.get("usuario_dono") or (usuario or {}).get("username", "")
    (supabase.table("perfis").delete()
        .eq("nome", perfil.get("nome") or "")
        .eq("mes", perfil.get("mes") or "")
        .eq("usuario_dono", dono)
        .execute())


def limpar_todos_os_perfis() -> None:
    supabase.table("perfis").delete().neq("nome", "").execute()


# ─────────────────────────────────────────────────────────────────────────────
# VALES
# ─────────────────────────────────────────────────────────────────────────────

def carregar_analise_vales() -> dict:
    try:
        res  = supabase.table("analise_vales_doc").select("doc").eq("id", "singleton").limit(1).execute()
        data = res.data or []
        if data and isinstance(data[0].get("doc"), dict):
            return data[0]["doc"]
    except Exception as e:
        log.exception("Erro em %s", __name__)
        log.warning(f"[controle_logic] carregar_analise_vales: {e}", exc_info=True)
    return {}


def salvar_analise_vales(analise_vales: dict) -> None:
    supabase.table("analise_vales_doc").upsert({
        "id":  "singleton",
        "doc": analise_vales or {},
    }).execute()


# Cores dos auditores no Mapa de Lojas — compartilhadas por todos os usuários.
# Reaproveita a tabela de documentos já existente (id próprio), sem alterar o banco.
_ID_CORES_MAPA = _dados.ID_CORES_MAPA


def carregar_cores_mapa() -> dict[str, str]:
    """{username: '#rrggbb'} salvo para o Mapa de Lojas ({} se não houver ou se falhar)."""
    try:
        return _dados.ler_cores_mapa(supabase)
    except Exception:
        log.warning("Não foi possível carregar as cores do mapa", exc_info=True)
    return {}


def salvar_cores_mapa(cores: dict[str, str]) -> None:
    supabase.table("analise_vales_doc").upsert({"id": _ID_CORES_MAPA, "doc": cores or {}}).execute()


# ─────────────────────────────────────────────────────────────────────────────
# VIGÊNCIA / DIAS
# ─────────────────────────────────────────────────────────────────────────────

def dia_dentro_vigencia(loja_dict: dict, dia_int: int, dias_mes: int) -> bool:
    """Retorna True se dia_int está dentro da vigência da loja no perfil."""
    try:
        v = (loja_dict or {}).get("vigencia") or {}
        if not isinstance(v, dict):
            return True
        ini = int(v.get("ini", 1)        or 1)
        fim = int(v.get("fim", dias_mes) or dias_mes)
        ini = max(1, ini)
        fim = min(dias_mes, fim)
        return ini <= int(dia_int) <= fim
    except Exception:
        return True


def somar_dias_uteis(data_inicial: datetime, dias: int) -> datetime:
    """Avança `dias` dias úteis a partir de data_inicial (ver eh_dia_util)."""
    atual   = data_inicial
    contados = 0
    while contados < dias:
        atual = atual + timedelta(days=1)
        if eh_dia_util(atual):
            contados += 1
    return atual


def classificar_dia(
    loja_dict: dict,
    ano: int,
    mes_num: int,
    d: int,
    prazo_dias: int,
) -> tuple[str, str | None]:
    """
    Retorna (situacao, cor_hex) para um dia de acordo com a entrega.
    Situações: 'no_prazo', 'em_atraso', 'nao_entregue', 'domingo', 'fora_vigencia'
    """
    import datetime as _dt
    data_ref = _dt.date(ano, mes_num, d)

    if data_ref.weekday() == 6 or loja_fechada(loja_dict.get("loja", ""), data_ref):
        return ("domingo", "#000000")


    dias_mes = ultimo_dia_mes(ano, mes_num)
    if not dia_dentro_vigencia(loja_dict, d, dias_mes):
        return ("fora_vigencia", None)

    status = (loja_dict.get("dias") or {}).get(str(d), "")
    if not status:
        hoje = _dt.date.today()
        prazo = somar_dias_uteis(
            datetime(ano, mes_num, d), prazo_dias
        ).date()
        if hoje > prazo:
            return ("em_atraso", "#ff0000")
        return ("nao_entregue", "#ffc0cb")

    from config import CORES_STATUS
    cor = CORES_STATUS.get(status, "#7f8c8d")
    return ("entregue", cor)


# ─────────────────────────────────────────────────────────────────────────────
# TROCA DE LOJA
# ─────────────────────────────────────────────────────────────────────────────

def find_planilha_entry(perfil: dict, loja_nome: str) -> dict | None:
    for ent in (perfil.get("planilha") or []):
        if ent.get("loja") == loja_nome:
            return ent
    return None


def ensure_loja_in_perfil(
    perfil: dict,
    loja_nome: str,
    lojas: list[dict],
    cnpj_hint: str = "",
) -> None:
    arr = perfil.setdefault("lojas", [])
    if any(x.get("loja") == loja_nome for x in arr):
        return
    info = next((x for x in (lojas or []) if x.get("loja") == loja_nome), None)
    cnpj = cnpj_hint or (info.get("cnpj") if info else "")
    reg  = normalizar_regional(info.get("regional") if info else "OUTROS")
    arr.append({"loja": loja_nome, "cnpj": cnpj, "regional": reg})


def garantir_entry_destino(perfil_dest: dict, loja_origem_entry: dict) -> dict:
    ent = find_planilha_entry(perfil_dest, loja_origem_entry.get("loja"))
    if ent is None:
        ent = {
            "loja": loja_origem_entry.get("loja"),
            "cnpj": loja_origem_entry.get("cnpj", ""),
            "dias": {},
            "meta": {},
        }
        perfil_dest.setdefault("planilha", []).append(ent)
    return ent


def mover_faixa_dias(
    ent_origem: dict,
    ent_destino: dict,
    dia_ini: int,
    dia_fim: int,
) -> None:
    ent_destino.setdefault("dias", {})
    ent_destino.setdefault("meta", {})
    ent_origem.setdefault("dias",  {})
    ent_origem.setdefault("meta",  {})
    for d in range(int(dia_ini), int(dia_fim) + 1):
        k = str(d)
        if k in ent_origem["dias"]:
            if k not in ent_destino["dias"] or not ent_destino["dias"][k]:
                ent_destino["dias"][k] = ent_origem["dias"][k]
            del ent_origem["dias"][k]
        if k in ent_origem["meta"]:
            if k not in ent_destino["meta"]:
                ent_destino["meta"][k] = ent_origem["meta"][k]
            del ent_origem["meta"][k]


def aplicar_troca_loja(
    perfis:    list[dict],
    lojas:     list[dict],
    usuario:   dict,
    mes_full:  str,
    loja_nome: str,
    corte:     int,
    idx_orig:  int,
    idx_dest:  int,
) -> str:
    """
    Aplica a troca de loja entre dois perfis do mesmo mês.
    Retorna mensagem de sucesso ou lança ValueError.
    """
    perfis_mes = get_perfis_do_mes(perfis, mes_full)
    if idx_orig >= len(perfis_mes) or idx_dest >= len(perfis_mes):
        raise ValueError("Índice de perfil inválido.")
    perf_orig = perfis_mes[idx_orig]
    perf_dest = perfis_mes[idx_dest]
    if perf_orig is perf_dest:
        raise ValueError("Origem e destino devem ser diferentes.")

    ultimo = ultimo_dia_mes_from_full(mes_full)
    if corte >= ultimo:
        raise ValueError(f"O corte deve ser menor que {ultimo}.")

    ent_o = find_planilha_entry(perf_orig, loja_nome)
    if ent_o is None:
        raise ValueError("A loja selecionada não pertence ao perfil de ORIGEM.")

    ent_d = garantir_entry_destino(perf_dest, ent_o)
    ent_o["vigencia"] = {"ini": 1,          "fim": corte}
    ent_d["vigencia"] = {"ini": corte + 1,  "fim": ultimo}
    mover_faixa_dias(ent_o, ent_d, corte + 1, ultimo)
    ensure_loja_in_perfil(perf_orig, loja_nome, lojas, ent_o.get("cnpj", ""))
    ensure_loja_in_perfil(perf_dest, loja_nome, lojas, ent_o.get("cnpj", ""))

    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    for perf, papel in ((perf_orig, "origem"), (perf_dest, "destino")):
        perf.setdefault("transferencias", []).append({
            "ts":           ts,
            "loja":         loja_nome,
            "mes":          mes_full,
            "papel":        papel,
            "corte":        corte,
            "usuario_exec": (usuario or {}).get("username", ""),
        })

    return "Troca aplicada com sucesso."


# ─────────────────────────────────────────────────────────────────────────────
# TROCA DE AUDITOR (simplificada) + VIGÊNCIA POR DIA
# ─────────────────────────────────────────────────────────────────────────────

def auditor_da_loja(perfis: list[dict], mes_full: str, loja: str, dia: int):
    """Perfil do mês que responde pela loja no dia informado (ou None)."""
    ultimo = ultimo_dia_mes_from_full(mes_full)
    inf = inferir_vigencias(perfis, mes_full)
    cand = []
    for p in get_perfis_do_mes(perfis, mes_full):
        ent = find_planilha_entry(p, loja)
        if ent is None:
            continue
        ini, fim = vigencia_efetiva(ent, ultimo, inf, chave_vigencia(p, loja))
        if ini <= dia <= fim:
            cand.append((_ultimo_dia_com_dado(ent), p))
    if not cand:
        return None
    return max(cand, key=lambda x: x[0])[1]


def trocar_auditor_loja(
    perfis:    list[dict],
    lojas:     list[dict],
    usuario:   dict,
    mes_full:  str,
    loja_nome: str,
    dia_inicio: int,
    auditor_destino: str,
) -> str:
    """
    Passa a loja para outro auditor a partir de `dia_inicio` (inclusive).
    Origem = quem responde pela loja nesse dia. Os dias já lançados a partir
    daí migram junto. Lança ValueError em caso de entrada inválida.
    """
    ultimo = ultimo_dia_mes_from_full(mes_full)
    if not (2 <= dia_inicio <= ultimo):
        raise ValueError(f"O dia de início deve estar entre 2 e {ultimo}.")

    pm = get_perfis_do_mes(perfis, mes_full)
    perf_orig = auditor_da_loja(perfis, mes_full, loja_nome, dia_inicio)
    if perf_orig is None:
        raise ValueError("Nenhum perfil do mês responde por essa loja nesse dia.")
    cands = [p for p in pm if p.get("usuario_dono") == auditor_destino and p is not perf_orig]
    if not cands:
        raise ValueError(f"'{auditor_destino}' não tem perfil em {mes_full} "
                         "(ou já é o auditor atual). Crie o perfil antes.")
    perf_dest = next((p for p in cands if find_planilha_entry(p, loja_nome)), cands[0])

    # Grava a vigência inferida das demais trocas desta loja, para não se perder
    inf = inferir_vigencias(perfis, mes_full)
    for p in pm:
        ent = find_planilha_entry(p, loja_nome)
        if ent is not None and not ent.get("vigencia") and chave_vigencia(p, loja_nome) in inf:
            i, f = inf[chave_vigencia(p, loja_nome)]
            ent["vigencia"] = {"ini": i, "fim": f}

    ent_o = find_planilha_entry(perf_orig, loja_nome)
    ini_o, fim_o = vigencia_efetiva(ent_o, ultimo)
    corte = dia_inicio - 1
    ent_d = garantir_entry_destino(perf_dest, ent_o)
    ini_d, fim_d = vigencia_efetiva(ent_d, ultimo) if ent_d.get("vigencia") else (dia_inicio, fim_o)

    ent_o["vigencia"] = {"ini": ini_o, "fim": corte}
    ent_d["vigencia"] = {"ini": min(ini_d, dia_inicio), "fim": max(fim_d, fim_o)}
    mover_faixa_dias(ent_o, ent_d, dia_inicio, fim_o)
    ensure_loja_in_perfil(perf_orig, loja_nome, lojas, ent_o.get("cnpj", ""))
    ensure_loja_in_perfil(perf_dest, loja_nome, lojas, ent_o.get("cnpj", ""))

    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    for perf, papel in ((perf_orig, "origem"), (perf_dest, "destino")):
        perf.setdefault("transferencias", []).append({
            "ts": ts, "loja": loja_nome, "mes": mes_full, "papel": papel,
            "corte": corte, "usuario_exec": (usuario or {}).get("username", ""),
        })
    return (f"Loja {loja_nome}: {perf_orig.get('usuario_dono','?')} até o dia {corte}, "
            f"{perf_dest.get('usuario_dono','?')} a partir do dia {dia_inicio}.")
