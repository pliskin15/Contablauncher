"""
compartilhado/lojas/regras.py — quem responde por cada loja (Mapa de Lojas e análises).

Regras puras, sem banco nem tela, usadas pelo Caixa (core/controle_logic.py e core/analise_logic.py
reexportam estes nomes) e pelo Contabilidade (ui_qt/mapa_lojas.py).
"""
from __future__ import annotations

import calendar
from collections import Counter, defaultdict
from datetime import datetime

from compartilhado.base.helpers import normalizar_loja_valor, normalizar_regional

MESES_PTBR: list[str] = [
    "Janeiro", "Fevereiro", "Março", "Abril",
    "Maio", "Junho", "Julho", "Agosto",
    "Setembro", "Outubro", "Novembro", "Dezembro",
]


# O perfil chamado "teste" só serve para testar a ligação com a Plataforma Web: fora de todas as contas.
PERFIL_TESTE = "teste"


def eh_perfil_teste(perfil: dict | None) -> bool:
    return str((perfil or {}).get("nome") or "").strip().lower() == PERFIL_TESTE


def sem_teste(perfis: list[dict] | None) -> list[dict]:
    return [p for p in (perfis or []) if not eh_perfil_teste(p)]


def agrupar_por_regional(lojas: list[dict]) -> list[tuple[str, list[dict]]]:
    ORDEM = ["AM", "RR", "PA", "MA", "MT", "AP", "OUTROS"]
    grupos: dict[str, list] = defaultdict(list)
    for loja in lojas:
        grupos[normalizar_regional(loja.get("regional", ""))].append(loja)
    ordenados = []
    for reg in ORDEM:
        if reg in grupos:
            ordenados.append((reg, grupos[reg]))
    for reg, lst in grupos.items():
        if reg not in ORDEM:
            ordenados.append((reg, lst))
    return ordenados


def get_perfis_do_mes(perfis: list[dict], mes_full: str) -> list[dict]:
    return [p for p in (perfis or []) if p.get("mes") == mes_full]


def ultimo_dia_mes(ano: int, mes_num: int) -> int:
    return calendar.monthrange(ano, mes_num)[1]


def ultimo_dia_mes_from_full(mes_full: str) -> int:
    """Recebe 'Mês/AAAA' e retorna o último dia do mês."""
    try:
        mes_nome, ano_str = mes_full.split("/")
        ano     = int(ano_str)
        mes_num = MESES_PTBR.index(mes_nome) + 1
        return ultimo_dia_mes(ano, mes_num)
    except Exception:
        return 31


_STATUS_SEM_DADO = ("", "DOMINGO", "NÃO INICIADA", "NAO INICIADA")


def _ultimo_dia_com_dado(ent: dict) -> int:
    """Último dia com status lançado (ignora domingo/em branco/não iniciada)."""
    ult = 0
    for d, st in (ent.get("dias") or {}).items():
        if str(st or "").strip().upper() in _STATUS_SEM_DADO:
            continue
        try:
            ult = max(ult, int(d))
        except (TypeError, ValueError):
            pass
    return ult


def vigencia_efetiva(ent: dict, ultimo: int, inferidas: dict | None = None,
                     chave: tuple | None = None) -> tuple[int, int]:
    """(ini, fim) da loja no perfil: vigência gravada > inferida > mês inteiro."""
    v = ent.get("vigencia")
    if isinstance(v, dict) and v:
        try:
            return max(1, int(v.get("ini", 1))), min(ultimo, int(v.get("fim", ultimo)))
        except (TypeError, ValueError):
            pass
    if inferidas and chave in inferidas:
        return inferidas[chave]
    return 1, ultimo


def chave_vigencia(perfil: dict, loja: str) -> tuple:
    return (perfil.get("usuario_dono", ""), perfil.get("nome", ""), loja)


def inferir_vigencias(perfis: list[dict], mes_full: str) -> dict:
    """
    Trocas de auditor feitas "na mão" (sem vigência gravada): a mesma loja aparece
    em mais de um perfil do mês. Quem parou de lançar mais cedo era o auditor
    anterior — fica com os dias até o seu último lançamento; o seguinte assume dali.
    Retorna {(dono, nome_perfil, loja): (ini, fim)}. Grupos com vigência gravada
    ou com empate de último dia não são inferidos.
    """
    ultimo = ultimo_dia_mes_from_full(mes_full)
    grupos: dict[str, list] = defaultdict(list)
    for p in get_perfis_do_mes(perfis, mes_full):
        for ent in (p.get("planilha") or []):
            if ent.get("loja"):
                grupos[ent["loja"]].append((p, ent))

    out: dict = {}
    for loja, itens in grupos.items():
        if len(itens) < 2 or any(e.get("vigencia") for _, e in itens):
            continue
        com_dado = [(_ultimo_dia_com_dado(e), p) for p, e in itens]
        com_dado = [(u, p) for u, p in com_dado if u > 0]
        ultimos = [u for u, _ in com_dado]
        if len(com_dado) < 2 or len(set(ultimos)) != len(ultimos):
            continue
        com_dado.sort(key=lambda x: x[0])
        ini = 1
        for i, (u, p) in enumerate(com_dado):
            fim = ultimo if i == len(com_dado) - 1 else u
            out[chave_vigencia(p, loja)] = (ini, fim)
            ini = u + 1
    return out


def responsaveis_por_loja(perfis, mes: str, ano: int, dia: int | None = None) -> dict[str, str]:
    """
    {loja: username do auditor responsável} no mês, respeitando trocas de auditor.
    Vale quem responde pela loja no `dia` (padrão: hoje, limitado ao fim do mês); se ninguém
    cobre esse dia, vale o perfil com lançamentos mais recentes. Lojas sem perfil não aparecem.
    """
    mes_full = f"{mes}/{ano}"
    ultimo   = ultimo_dia_mes_from_full(mes_full)
    dia      = min(dia or datetime.now().day, ultimo)
    vig      = inferir_vigencias(perfis, mes_full)

    ativos: dict[str, tuple[int, str]] = {}      # loja -> (último dia c/ dado, dono) cobrindo `dia`
    recentes: dict[str, tuple[int, str]] = {}    # loja -> idem, sem exigir cobertura
    for p in get_perfis_do_mes(perfis, mes_full):
        dono = p.get("usuario_dono") or ""
        if not dono:
            continue
        for ent in (p.get("planilha") or []):
            loja = normalizar_loja_valor(ent.get("loja", ""))
            if not loja:
                continue
            ini, fim = vigencia_efetiva(ent, ultimo, vig, (p.get("usuario_dono", ""), p.get("nome", ""), str(ent.get("loja", ""))))
            ult = _ultimo_dia_com_dado(ent)
            if ini <= dia <= fim and ult >= ativos.get(loja, (-1, ""))[0]:
                ativos[loja] = (ult, dono)
            if ult >= recentes.get(loja, (-1, ""))[0]:
                recentes[loja] = (ult, dono)
        # Lojas do perfil que ainda não têm planilha (perfil recém-criado): mês inteiro, sem lançamento
        com_planilha = {normalizar_loja_valor(e.get("loja", "")) for e in (p.get("planilha") or [])}
        for ld in (p.get("lojas") or []):
            loja = normalizar_loja_valor(ld.get("loja", ""))
            if not loja or loja in com_planilha:
                continue
            ini, fim = vig.get((dono, p.get("nome", ""), str(ld.get("loja", ""))), (1, ultimo))
            if ini <= dia <= fim and loja not in ativos:
                ativos[loja] = (0, dono)
            recentes.setdefault(loja, (0, dono))
    resp = {l: d for l, (_, d) in recentes.items()}
    resp.update({l: d for l, (_, d) in ativos.items()})
    return resp


def contar_responsaveis(lojas: list[dict], resp: dict[str, str]) -> dict:
    """
    Totais para o contador do Mapa: por auditor (username), por regional e sem responsável.
    `lojas` = registros da tabela lojas ({loja, regional, ...}); `resp` = responsaveis_por_loja().
    """
    por_aud: Counter = Counter()
    por_reg: Counter = Counter()
    por_reg_aud: dict[str, Counter] = {}
    sem = 0
    for lj in lojas:
        chave = normalizar_loja_valor(lj.get("loja", ""))
        reg = normalizar_regional(lj.get("regional", "") or "")
        por_reg[reg] += 1
        aud = resp.get(chave)
        if aud:
            por_aud[aud] += 1
            por_reg_aud.setdefault(reg, Counter())[aud] += 1
        else:
            sem += 1
    return {"total": len(lojas), "com_responsavel": len(lojas) - sem, "sem_responsavel": sem,
            "por_auditor": dict(por_aud), "por_regional": dict(por_reg),
            "por_regional_auditor": {r: dict(c) for r, c in por_reg_aud.items()}}


def responsaveis_do_periodo(perfis, chaves: set[str], dia: int | None = None, hoje=None,
                            meses_atras: int = 3) -> tuple[dict[str, str], str]:
    """
    Responsáveis do mês corrente; se nenhuma das lojas em `chaves` tem perfil ainda,
    recua mês a mês (até `meses_atras`). Retorna ({loja: username}, 'Mês/AAAA' usado).
    Sem perfil em nenhum dos meses → ({}, mês corrente).
    """
    from datetime import date as _date
    hoje = hoje or _date.today()
    mes_i, ano = hoje.month - 1, hoje.year
    for _ in range(meses_atras):
        cand = responsaveis_por_loja(perfis, MESES_PTBR[mes_i], ano, dia)
        if chaves & set(cand):
            return cand, f"{MESES_PTBR[mes_i]}/{ano}"
        mes_i -= 1
        if mes_i < 0:
            mes_i, ano = 11, ano - 1
    return {}, f"{MESES_PTBR[hoje.month - 1]}/{hoje.year}"
