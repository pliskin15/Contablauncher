"""
core/cofre_logic.py — Dados do Cofre (Prossegur e Brinks) para as lojas do perfil.

As tabelas (depositos_*/creditos_*/conciliacao_ajustes) são alimentadas pelo app Cofre
e ficam no mesmo Supabase do Prisma. As datas estão em texto DD/MM/AAAA.
A conciliação em si está em core/cofre_conciliacao.py.
"""
from __future__ import annotations

import calendar
import logging
import math
import re
from datetime import datetime

from config import MESES_PTBR
from core.cofre_conciliacao import conciliar_brinks, conciliar_prossegur, parse_data
from core.helpers import normalizar_loja_valor
from compartilhado.lojas.regras import sem_teste
from supabase_config import supabase

log = logging.getLogger(__name__)

_PAGINA = 1000
_LOTE_IN = 60      # valores por filtro IN (evita URL muito longa)


def chave_loja(v) -> str:
    """'01', 1, 1.0 e ' 1 ' viram '1'; textos não numéricos ficam em maiúsculas."""
    s = normalizar_loja_valor(v)
    return str(int(s)) if re.fullmatch(r"\d+", s) else s.upper()


def _ordem_loja(k: str):
    return (int(k), k) if k.isdigit() else (10**9, k)


def _mes_para_periodo(mes_full: str) -> tuple[int, int]:
    """'Agosto/2026' -> (2026, 8)."""
    nome, ano = mes_full.split("/")
    return int(ano), MESES_PTBR.index(nome) + 1


# ─────────────────────────────────────────────────────────────────────────────
# PERFIS
# ─────────────────────────────────────────────────────────────────────────────

def _ordem_mes(mes_full: str):
    try:
        ano, m = _mes_para_periodo(mes_full)
        return (ano, m)
    except Exception:
        return (0, 0)


PAPEIS_VEEM_TODAS = ("admin", "gestor")


def ve_todas_as_lojas(usuario: dict | None) -> bool:
    """Gestor e admin veem no Cofre todas as lojas do cadastro; auditor, só as dos perfis dele."""
    return (usuario or {}).get("role") in PAPEIS_VEEM_TODAS


def meses_de_todos() -> list[str]:
    """Meses em que alguém tem perfil, do mais recente ao mais antigo (sem baixar as planilhas)."""
    linhas = supabase.table("perfis").select("mes,nome").execute().data or []
    return sorted({p["mes"] for p in sem_teste(linhas) if p.get("mes")}, key=_ordem_mes, reverse=True)


def lojas_do_cadastro(lojas: list[dict]) -> list[str]:
    """Chaves normalizadas de todas as lojas cadastradas, em ordem numérica."""
    return sorted({k for l in lojas or [] if (k := chave_loja(l.get("loja", "")))}, key=_ordem_loja)


def meses_do_usuario(perfis: list[dict], username: str) -> list[str]:
    """Meses ('Agosto/2026') em que o usuário tem perfil, do mais recente ao mais antigo."""
    meses = {p.get("mes") for p in perfis or []
             if p.get("mes") and (p.get("usuario_dono") or username) == username}
    return sorted(meses, key=_ordem_mes, reverse=True)


def lojas_do_perfil(perfis: list[dict], username: str, mes_full: str) -> list[str]:
    """Lojas que o usuário registrou nos perfis do mês (chaves normalizadas, em ordem numérica)."""
    lojas: set[str] = set()
    for p in perfis or []:
        if p.get("mes") != mes_full or (p.get("usuario_dono") or username) != username:
            continue
        for ent in p.get("planilha") or []:
            k = chave_loja(ent.get("loja", ""))
            if k:
                lojas.add(k)
    return sorted(lojas, key=_ordem_loja)


# ─────────────────────────────────────────────────────────────────────────────
# AGREGAÇÕES (mesmas do core/database.py do app Cofre)
# ─────────────────────────────────────────────────────────────────────────────

def _int(s) -> int:
    try:
        return int(str(s).strip())
    except (TypeError, ValueError):
        return 0


def _somar(linhas: list[dict], chave: list[str], campo: str) -> list[dict]:
    grupos: dict[tuple, list] = {}
    for r in linhas:
        grupos.setdefault(tuple(r[c] for c in chave), []).append(float(r[campo] or 0))
    return [dict(zip(chave, k), total=round(math.fsum(v), 2), qtd=len(v)) for k, v in grupos.items()]


def resumo_depositos_prossegur(rows: list[dict]) -> list[dict]:
    """[{data_corte, loja, total, qtd}] por (data_deposito, loja)."""
    res = [{"data_corte": r["data_deposito"], "loja": r["loja"], "total": r["total"], "qtd": r["qtd"]}
           for r in _somar(rows, ["data_deposito", "loja"], "valor")]
    res.sort(key=lambda r: (r["data_corte"], _int(r["loja"])))
    return res


def lancamentos_prossegur(rows: list[dict]) -> list[dict]:
    """Lançamentos individuais com data/hora, ordenados."""
    out = [{"data_deposito": r["data_deposito"], "data_hora": r["data_hora"],
            "loja": r["loja"], "valor": r["valor"]} for r in rows]
    out.sort(key=lambda r: (r["data_hora"], _int(r["loja"])))
    return out


def creditos_prossegur(rows: list[dict]) -> list[dict]:
    """[{data, loja, debito, qtd}] por (data, loja)."""
    res = [{"data": r["data"], "loja": r["loja"], "debito": r["total"], "qtd": r["qtd"]}
           for r in _somar(rows, ["data", "loja"], "debito")]
    res.sort(key=lambda r: (r["data"], _int(r["loja"])))
    return res


def resumo_depositos_brinks(rows: list[dict]) -> list[dict]:
    res = [{"data_corte": r["data_deposito"], "loja": r["loja"], "nr_serial": r["nr_serial"],
            "total": r["total"], "qtd": r["qtd"]}
           for r in _somar(rows, ["data_deposito", "loja", "nr_serial"], "valor")]
    res.sort(key=lambda r: (r["data_corte"], _int(r["loja"]), r["nr_serial"]))
    return res


def creditos_brinks(rows: list[dict]) -> list[dict]:
    out = [{"data": r["data"], "loja": r["loja"], "debito": float(r["debito"] or 0)} for r in rows]
    out.sort(key=lambda r: (r["data"], _int(r["loja"])))
    return out


def indice_memorandos(rows: list[dict]) -> dict[tuple[str, str], float]:
    """Linhas da tabela `memorandos` -> {(loja, 'DD/MM/AAAA'): soma de valor_remessa_dinheiro}."""
    res: dict[tuple[str, str], float] = {}
    for r in rows:
        try:
            loja = str(int(str(r["loja"]).strip()))
            dt = datetime.strptime(r["data"], "%Y-%m-%d")
            raw = r.get("valor_remessa_dinheiro") or 0
            if isinstance(raw, str):
                raw = raw.strip()
                if "," in raw:
                    raw = raw.replace(".", "").replace(",", ".")
            key = (loja, dt.strftime("%d/%m/%Y"))
            res[key] = res.get(key, 0.0) + float(raw)
        except Exception:
            continue
    return res


# ─────────────────────────────────────────────────────────────────────────────
# SUPABASE
# ─────────────────────────────────────────────────────────────────────────────

def _variantes(lojas: list[str]) -> list[str]:
    """'7' também como '07'/'007', já que o texto da loja pode vir com zeros à esquerda."""
    out: list[str] = []
    for l in lojas:
        out.append(l)
        if l.isdigit():
            out += [f"{int(l):02d}", f"{int(l):03d}"]
    return list(dict.fromkeys(out))


def _buscar(tabela: str, colunas: str, lojas: list[str], extra=None) -> list[dict]:
    linhas: list[dict] = []
    vs = _variantes(lojas)
    for i in range(0, len(vs), _LOTE_IN):
        offset = 0
        while True:
            q = supabase.table(tabela).select(colunas).in_("loja", vs[i:i + _LOTE_IN])
            for col, val in (extra or {}).items():
                q = q.eq(col, val)
            pagina = q.order("id").range(offset, offset + _PAGINA - 1).execute().data or []
            linhas.extend(pagina)
            if len(pagina) < _PAGINA:
                break
            offset += _PAGINA
    return linhas


def _ajustes(transportadora: str, lojas: list[str]) -> dict:
    cols = ("loja, data_deposito, total_deposito, total_credito, memo_remessa, dif_dep_memo, "
            "dif_dep_cred, status, observacao, data_credito_esperada")
    rows = _buscar("conciliacao_ajustes", cols, lojas, extra={"transportadora": transportadora})
    return {(r["loja"], r["data_deposito"]): r for r in rows}


def _memorandos(lojas: list[str], datas: list[str]) -> dict[tuple[str, str], float]:
    meses = set()
    for d in datas:
        dt = parse_data(d)
        if dt:
            meses.add((dt.year, dt.month))
    rows: list[dict] = []
    for ano, mes in sorted(meses):
        ini = f"{ano}-{mes:02d}-01"
        fim = f"{ano}-{mes:02d}-{calendar.monthrange(ano, mes)[1]:02d}"
        offset = 0
        while True:
            pagina = (supabase.table("memorandos").select("data, loja, valor_remessa_dinheiro")
                      .gte("data", ini).lte("data", fim).in_("loja", [str(int(l)) for l in lojas if l.isdigit()])
                      .range(offset, offset + _PAGINA - 1).execute().data or [])
            rows.extend(pagina)
            if len(pagina) < _PAGINA:
                break
            offset += _PAGINA
    return indice_memorandos(rows)


def carregar_conciliacoes(lojas: list[str]) -> dict[str, list[dict]]:
    """
    Busca no Supabase e concilia, para as `lojas` informadas, a Prossegur e a Brinks.
    Retorna {"prossegur": [linhas], "brinks": [linhas], "extras": {...}}. Levanta erro de rede/tabela.
    """
    lojas = [l for l in lojas if l.isdigit()]          # o Cofre só trabalha com lojas numéricas
    if not lojas:
        return {"prossegur": [], "brinks": [], "extras": {"dep_dia": {}, "memos": {}}}

    dep_p = _buscar("depositos_prossegur", "data_deposito, data_hora, loja, valor", lojas)
    cred_p = _buscar("creditos_prossegur", "data, loja, debito", lojas)
    dep_b = _buscar("depositos_brinks", "data_deposito, loja, nr_serial, valor", lojas)
    cred_b = _buscar("creditos_brinks", "data, loja, debito", lojas)

    resumo_p = resumo_depositos_prossegur(dep_p)
    resumo_b = resumo_depositos_brinks(dep_b)
    mem_p = _memorandos(lojas, [r["data_corte"] for r in resumo_p])
    mem_b = _memorandos(lojas, [r["data_corte"] for r in resumo_b])

    lanc_p = lancamentos_prossegur(dep_p)
    dep_dia: dict[tuple[str, str], float] = {}          # para o detalhe de dias intermediários
    for l in lanc_p:
        k = (str(l["loja"]), l["data_deposito"])
        dep_dia[k] = dep_dia.get(k, 0.0) + float(l["valor"])

    return {
        "prossegur": conciliar_prossegur(resumo_p, lanc_p, creditos_prossegur(cred_p), mem_p,
                                         _ajustes("prossegur", lojas)),
        "brinks": conciliar_brinks(resumo_b, creditos_brinks(cred_b), mem_b,
                                   _ajustes("brinks", lojas)),
        "extras": {"dep_dia": dep_dia, "memos": mem_p},
    }
