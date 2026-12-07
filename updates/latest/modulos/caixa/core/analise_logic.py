"""
core/analise_logic.py — agregação e métricas da Análise Mensal (sem UI)
"""
from __future__ import annotations
import calendar
from collections import Counter
from datetime import datetime

from config import MESES_PTBR
from core.controle_logic import _ultimo_dia_com_dado, inferir_vigencias, loja_abre_domingo, vigencia_efetiva
from core.helpers import normalizar_loja_valor, normalizar_regional
import logging

log = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────────────────────
# LÓGICA DE AGREGAÇÃO (migrada do controle.py)
# ─────────────────────────────────────────────────────────────────────────────

def _norm_txt(s):
    return str(s or "").strip().upper()

def _nivel_pendencia(rot_norm):
    if not rot_norm: return None
    if any(p in rot_norm for p in ["FALTA","AUSENTE","SEM DOC"]): return 1
    if any(p in rot_norm for p in ["ATEN","PENDENTE","COMPROV"]): return 2
    return 3

def _somar_dias_sem_domingo(data_ini, dias):
    from datetime import timedelta
    atual = data_ini; contados = 0
    while contados < dias:
        atual += timedelta(days=1)
        if atual.weekday() != 6: contados += 1
    return atual

_SEM_LANCAMENTO = ("", "NÃO INICIADA", "NAO INICIADA")


def _sem_lancamento_vencido(status_norm, ano, mes_num, d, prazo_dias=2, hoje=None):
    """Dia sem lançamento (em branco ou "Não iniciada") cujo prazo já passou:
    devolve quantos dias passou do prazo; senão None. Conta contra a pontualidade."""
    import datetime as _dt
    if status_norm not in _SEM_LANCAMENTO:
        return None
    prazo = _somar_dias_sem_domingo(datetime(ano, mes_num, d), prazo_dias).date()
    hoje = hoje or _dt.date.today()
    return (hoje - prazo).days if hoje > prazo else None


def _classificar_dia(loja_dict, ano, mes_num, d, prazo_dias=2):
    import datetime as _dt
    data_ref = _dt.date(ano, mes_num, d)
    dias_map  = loja_dict.get("dias") or {}
    meta_map  = loja_dict.get("meta") or {}
    raw       = dias_map.get(str(d)) or dias_map.get(d) or ""
    status    = _norm_txt(raw)

    if status not in ("FINALIZADO","SEM DOCUMENTAÇÃO","COMPROVANTE GOODCARD","ATENÇÃO","FALTA NO CAIXA"):
        return None, None, None, None, 0

    prazo_data = _somar_dias_sem_domingo(
        datetime(ano, mes_num, d, 0, 0), prazo_dias
    ).date()
    hoje = _dt.date.today()

    meta_dia = meta_map.get(str(d)) or {}
    logs     = meta_dia.get("logs") or []

    finalizado = status == "FINALIZADO"
    pend_rot   = None if finalizado else (raw or status)
    pend_nivel = None if finalizado else _nivel_pendencia(status)

    # Finalizado: vale a data em que foi finalizado (último log "Finalizado");
    # pendente: vale hoje (ainda aberto). Sem log de finalização → assume no prazo.
    data_ref_prazo = hoje
    if finalizado:
        data_ref_prazo = prazo_data
        for lg in reversed(logs):
            if _norm_txt(lg.get("status")) == "FINALIZADO":
                try:
                    data_ref_prazo = datetime.strptime(
                        str(lg.get("data_hora", ""))[:10], "%Y-%m-%d").date()
                except ValueError:
                    pass
                break

    dentro = data_ref_prazo <= prazo_data
    dias_fora = 0 if dentro else (data_ref_prazo - prazo_data).days   # atraso da finalização / idade da pendência vencida
    if finalizado:
        cat = "sem_pend_dentro" if dentro else "sem_pend_fora"
    else:
        cat = "com_pend_dentro" if dentro else "com_pend_fora"

    return cat, pend_rot, pend_nivel, dentro, dias_fora


def agregar(perfis_docs, mes, ano, incluir_goodcard=True, reg_filtro=None, vig_map=None):
    mes_num   = MESES_PTBR.index(mes) + 1
    if vig_map is None:
        vig_map = inferir_vigencias(perfis_docs, f"{mes}/{ano}")
    dias_mes  = calendar.monthrange(ano, mes_num)[1]

    geral = {"dias_validos":0,"finalizados":0,"soma_atraso":0,"soma_idade_pend":0,
             "sem_pend_dentro":0,"sem_pend_fora":0,
             "com_pend_dentro":0,"com_pend_fora":0,"goodcard_vencidos":0,
             "sem_lanc_fora":0}   # dia sem lançamento com prazo vencido (conta como atraso)
    regionais = {}; lojas = {}
    pend_geral = Counter(); pend_nivel_geral = Counter()

    def _init_reg(reg):
        if reg not in regionais:
            regionais[reg] = {k:0 for k in geral}
            regionais[reg].update({"pend_por_rotulo":Counter(),"pend_por_nivel":Counter()})

    def _init_loja(reg, nome):
        if (reg, nome) not in lojas:
            lojas[(reg,nome)] = {k:0 for k in geral}
            lojas[(reg,nome)].update({"pend_por_rotulo":Counter(),"pend_por_nivel":Counter(),
                                      "dias_planejados":0,"base_mes":0})

    for perfil in (perfis_docs or []):
        if str(perfil.get("mes","")).strip() != f"{mes}/{ano}": continue
        planilha = {str(e.get("loja","")): e for e in (perfil.get("planilha") or [])}
        lojas_decl = perfil.get("lojas") or []

        for ld in lojas_decl:
            nome = str(ld.get("loja","")).strip()
            if not nome: continue
            reg = normalizar_regional(ld.get("regional","") or "")
            if reg_filtro and reg != reg_filtro: continue
            _init_reg(reg); _init_loja(reg, nome)

            entry = planilha.get(nome) or {}
            # vigência gravada (troca registrada) ou inferida (troca feita na mão)
            ini,fim = vigencia_efetiva(entry, dias_mes, vig_map, (perfil.get("usuario_dono",""), perfil.get("nome",""), nome))

            lojas[(reg,nome)]["dias_planejados"] += max(0, fim-ini+1)
            lojas[(reg,nome)]["base_mes"]        = dias_mes

            dias_map = entry.get("dias") or {}
            meta_map = entry.get("meta") or {}
            loja_full = {"dias": dias_map, "meta": meta_map, "vigencia": {"ini":ini,"fim":fim}}

            for d in range(1, dias_mes+1):
                if not (ini <= d <= fim): continue
                raw = dias_map.get(str(d)) or ""
                st  = _norm_txt(raw)
                if calendar.weekday(ano, mes_num, d) == 6 and st != "FINALIZADO": continue
                if st == "DOMINGO": continue

                lojas[(reg,nome)]["dias_validos"] += 1
                regionais[reg]["dias_validos"]    += 1
                geral["dias_validos"]             += 1

                cat, pend, niv, _, dias_fora = _classificar_dia(loja_full, ano, mes_num, d, 2)
                if cat is None:
                    if _sem_lancamento_vencido(st, ano, mes_num, d, 2) is not None:
                        lojas[(reg,nome)]["sem_lanc_fora"] += 1
                        regionais[reg]["sem_lanc_fora"]    += 1
                        geral["sem_lanc_fora"]             += 1
                    continue

                lojas[(reg,nome)]["finalizados"] += 1
                regionais[reg]["finalizados"]    += 1
                geral["finalizados"]             += 1
                lojas[(reg,nome)][cat] = lojas[(reg,nome)].get(cat,0)+1
                regionais[reg][cat]    = regionais[reg].get(cat,0)+1
                geral[cat]             = geral.get(cat,0)+1
                chave_soma = "soma_atraso" if cat == "sem_pend_fora" else "soma_idade_pend" if cat == "com_pend_fora" else None
                if chave_soma:
                    lojas[(reg,nome)][chave_soma] += dias_fora
                    regionais[reg][chave_soma]    += dias_fora
                    geral[chave_soma]             += dias_fora

                if pend:
                    pend_geral[pend]                           += 1
                    regionais[reg]["pend_por_rotulo"][pend]    += 1
                    lojas[(reg,nome)]["pend_por_rotulo"][pend] += 1
                    if niv:
                        regionais[reg]["pend_por_nivel"][niv]    += 1
                        lojas[(reg,nome)]["pend_por_nivel"][niv] += 1
                        pend_nivel_geral[niv]                    += 1

    return geral, regionais, lojas, pend_geral, pend_nivel_geral


def agregar_individual(perfis, mes, ano, usuario, incluir_goodcard=True, vig_map=None):
    """{usuario: {"geral": dict, "pend": Counter}} — só quem tem dados no mês.
    Não-admin recebe só o próprio; admin recebe todos."""
    username = (usuario or {}).get("username", "")
    if (usuario or {}).get("role") not in ("admin", "gestor"):
        grupos = {username: list(perfis or [])}
    else:
        grupos = {}
        for p in (perfis or []):
            grupos.setdefault(p.get("usuario_dono") or "(sem dono)", []).append(p)
    out = {}
    for dono, lst in sorted(grupos.items()):
        g, _, _, pend, _ = agregar(lst, mes, ano, incluir_goodcard, vig_map=vig_map)
        if g["finalizados"] > 0:
            out[dono] = {"geral": g, "pend": pend}
    return out


# ─────────────────────────────────────────────────────────────────────────────
# GESTÃO — visão gerencial dos auditores
# ─────────────────────────────────────────────────────────────────────────────

def _metricas(g: dict) -> dict:
    """Indicadores de um conjunto de dias (saída de agregar)."""
    dv        = g.get("dias_validos", 0)
    no_prazo  = g.get("sem_pend_dentro", 0)      # finalizado dentro do prazo
    atrasados = g.get("sem_pend_fora", 0)        # finalizado fora do prazo
    pend_ok   = g.get("com_pend_dentro", 0)      # pendência ainda dentro do prazo
    pend_venc = g.get("com_pend_fora", 0)        # pendência com prazo vencido
    sem_lanc  = g.get("sem_lanc_fora", 0)        # dia sem lançamento com prazo vencido
    concl     = no_prazo + atrasados
    decididos = no_prazo + atrasados + pend_venc + sem_lanc  # dias com "veredito" de prazo
    return {
        "dias_validos":  dv, "concluidos": concl, "no_prazo": no_prazo, "atrasados": atrasados,
        "pend_no_prazo": pend_ok, "pend_vencidas": pend_venc, "pend_abertas": pend_ok + pend_venc,
        "sem_lancamento": sem_lanc,
        "atraso_medio": (g.get("soma_atraso", 0) / atrasados) if atrasados else 0.0,        # dias, dos finalizados fora do prazo
        "idade_pend":   (g.get("soma_idade_pend", 0) / pend_venc) if pend_venc else 0.0,  # dias, das pendências vencidas
        "pct_conclusao": (concl / dv * 100.0) if dv else 0.0,
        "pontualidade":  (no_prazo / decididos * 100.0) if decididos else None,
    }


def _mes_anterior(mes: str, ano: int) -> tuple[str, int]:
    i = MESES_PTBR.index(mes)
    return (MESES_PTBR[i - 1], ano) if i > 0 else (MESES_PTBR[11], ano - 1)


def _por_auditor(perfis, mes, ano, vig_map, incluir_goodcard=True) -> dict:
    """{auditor: (metricas, lojas_dict)} — só quem tem dias lançados no mês."""
    grupos: dict[str, list] = {}
    for p in (perfis or []):
        grupos.setdefault(p.get("usuario_dono") or "(sem dono)", []).append(p)
    out = {}
    for dono, lst in sorted(grupos.items()):
        g, _, lojas, _, _ = agregar(lst, mes, ano, incluir_goodcard, vig_map=vig_map)
        if g["finalizados"] > 0 or g["sem_lanc_fora"] > 0:   # quem não lançou nada também aparece
            out[dono] = (_metricas(g), lojas)
    return out


def calcular_gestao(perfis, mes, ano, incluir_goodcard=True) -> dict:
    """
    Painel gerencial do mês: placar por auditor (com variação vs. mês anterior),
    totais gerais e lojas que exigem atenção. `perfis` = todos os perfis.
    """
    mes_full = f"{mes}/{ano}"
    vig  = inferir_vigencias(perfis, mes_full)
    atual = _por_auditor(perfis, mes, ano, vig, incluir_goodcard)

    mes_p, ano_p = _mes_anterior(mes, ano)
    vig_p = inferir_vigencias(perfis, f"{mes_p}/{ano_p}")
    ant   = _por_auditor(perfis, mes_p, ano_p, vig_p, incluir_goodcard)

    auditores, atencao = [], []
    for dono, (m, lojas) in atual.items():
        n_lojas = sum(1 for d in lojas.values() if d.get("dias_validos", 0) > 0)
        pont_ant = (ant.get(dono) or ({}, {}))[0].get("pontualidade")
        concl_ant = (ant.get(dono) or ({}, {}))[0].get("pct_conclusao") if dono in ant else None
        auditores.append({
            "auditor": dono, "lojas": n_lojas, **m,
            "delta_pont":  (m["pontualidade"] - pont_ant) if (m["pontualidade"] is not None and pont_ant is not None) else None,
            "delta_concl": (m["pct_conclusao"] - concl_ant) if concl_ant is not None else None,
        })
        for (reg, nome), d in lojas.items():
            venc, atras = d.get("com_pend_fora", 0), d.get("sem_pend_fora", 0)
            sem = d.get("sem_lanc_fora", 0)
            if venc + atras + sem > 0:
                mm = _metricas(d)
                atencao.append({"loja": nome, "regional": reg, "auditor": dono,
                                "pend_vencidas": venc, "atrasados": atras, "sem_lancamento": sem,
                                "pontualidade": mm["pontualidade"]})
    atencao.sort(key=lambda r: (-((r["pend_vencidas"] + r["sem_lancamento"]) * 2 + r["atrasados"]), r["loja"]))

    # geral = soma dos auditores (cada dia pertence a um auditor, já com trocas)
    def _somar(dic):
        tot = {k: 0 for k in ("dias_validos", "sem_pend_dentro", "sem_pend_fora", "com_pend_dentro",
                              "com_pend_fora", "soma_atraso", "soma_idade_pend", "sem_lanc_fora")}
        for m, _ in dic.values():
            tot["soma_atraso"]     += m["atraso_medio"] * m["atrasados"]
            tot["soma_idade_pend"] += m["idade_pend"] * m["pend_vencidas"]
            tot["dias_validos"]    += m["dias_validos"];    tot["sem_pend_dentro"] += m["no_prazo"]
            tot["sem_pend_fora"]   += m["atrasados"];       tot["com_pend_dentro"] += m["pend_no_prazo"]
            tot["com_pend_fora"]   += m["pend_vencidas"];   tot["sem_lanc_fora"]   += m["sem_lancamento"]
        return _metricas(tot)

    return {"auditores": auditores, "atencao": atencao, "geral": _somar(atual),
            "geral_ant": _somar(ant) if ant else None, "mes_ant": f"{mes_p}/{ano_p}",
            "mapa": montar_mapa(perfis, mes, ano, vig)}


def montar_mapa(perfis, mes, ano, vig_map) -> dict:
    """
    Planilha consolidada do mês: uma linha por loja, uma coluna por dia, com o status
    lançado pelo auditor RESPONSÁVEL naquele dia (respeita trocas de auditor).
    Retorna {"n_dias", "mes_num", "ano", "linhas": [{loja, regional, auditores, dias:{d:{status,cat,auditor}}}]}.
    """
    import datetime as _dt
    import re as _re
    mes_num  = MESES_PTBR.index(mes) + 1
    n        = calendar.monthrange(ano, mes_num)[1]
    mes_full = f"{mes}/{ano}"
    lojas: dict[str, dict] = {}
    do_mes = [p for p in (perfis or []) if str(p.get("mes", "")).strip() == mes_full]

    # Lojas que algum perfil do mês lançou de verdade. A linha que sobra no perfil do auditor
    # anterior (troca feita na mão) só tem os domingos automáticos: não pode creditar dias a ele.
    com_lancamento = {str(e.get("loja", "")).strip() for p in do_mes for e in (p.get("planilha") or [])
                      if _ultimo_dia_com_dado(e) > 0}

    for perfil in do_mes:
        dono    = perfil.get("usuario_dono") or "(sem dono)"
        regs    = {str(l.get("loja", "")): normalizar_regional(l.get("regional", "") or "")
                   for l in (perfil.get("lojas") or [])}
        for entry in (perfil.get("planilha") or []):
            nome = str(entry.get("loja", "")).strip()
            if not nome:
                continue
            if nome in com_lancamento and _ultimo_dia_com_dado(entry) == 0:
                continue                              # linha que sobrou de troca: só domingos
            ini, fim = vigencia_efetiva(entry, n, vig_map, (perfil.get("usuario_dono", ""), perfil.get("nome", ""), nome))
            dias_map = entry.get("dias") or {}
            loja_full = {"dias": dias_map, "meta": entry.get("meta") or {}}
            row = lojas.setdefault(nome, {"loja": nome, "regional": regs.get(nome) or "OUTROS", "auditores": [], "dias": {}})
            if regs.get(nome) and row["regional"] == "OUTROS":
                row["regional"] = regs[nome]
            for d in range(ini, fim + 1):
                st = str(dias_map.get(str(d)) or "").strip()
                if not st:
                    if _dt.date(ano, mes_num, d).weekday() == 6 and not loja_abre_domingo(nome, _dt.date(ano, mes_num, d)):
                        st = "Domingo"
                    else:
                        continue                      # dia útil sem lançamento: célula vazia
                if d in row["dias"]:
                    continue                          # já preenchido por outro perfil (sobreposição)
                cat = _classificar_dia(loja_full, ano, mes_num, d, 2)[0]
                row["dias"][d] = {"status": st, "cat": cat, "auditor": dono}

    for row in lojas.values():                        # auditores na ordem em que assumiram
        vistos: dict[str, int] = {}
        for d in sorted(row["dias"]):
            vistos.setdefault(row["dias"][d]["auditor"], d)
        row["auditores"] = [a for a, _ in sorted(vistos.items(), key=lambda kv: kv[1])]

    def _chave(r):
        num = _re.sub(r"\D", "", r["loja"])
        return (r["regional"], int(num) if num else 0, r["loja"])
    linhas = sorted((r for r in lojas.values() if r["dias"]), key=_chave)
    return {"n_dias": n, "mes_num": mes_num, "ano": ano, "linhas": linhas}


# ─────────────────────────────────────────────────────────────────────────────
# PAINEL DA TELA INICIAL
# ─────────────────────────────────────────────────────────────────────────────

def resumo_painel(perfis, mes: str, ano: int, top: int = 5) -> dict:
    """
    Resumo do mês para a tela inicial: indicadores gerais (mesmas métricas da Gestão)
    e as lojas com mais pendências vencidas. `tem_dados` é False se não há perfil no mês.
    """
    g, _, lojas, _, _ = agregar(perfis, mes, ano)
    m = _metricas(g)
    atencao = sorted(
        ({"loja": nome, "regional": reg, "pend_vencidas": d["com_pend_fora"],
          "atrasados": d["sem_pend_fora"]}
         for (reg, nome), d in lojas.items()
         if d["com_pend_fora"] > 0 or d["sem_pend_fora"] > 0),
        key=lambda x: (-x["pend_vencidas"], -x["atrasados"], x["loja"]),
    )[:top]
    return {"mes": mes, "ano": ano, "tem_dados": m["dias_validos"] > 0,
            "metricas": m, "lojas_atencao": atencao, "n_lojas": len(lojas)}


# ─────────────────────────────────────────────────────────────────────────────
# MAPA DE LOJAS — responsável por loja e contagens
# ─────────────────────────────────────────────────────────────────────────────

def responsaveis_por_loja(perfis, mes: str, ano: int, dia: int | None = None) -> dict[str, str]:
    """
    {loja: username do auditor responsável} no mês, respeitando trocas de auditor.
    Vale quem responde pela loja no `dia` (padrão: hoje, limitado ao fim do mês); se ninguém
    cobre esse dia, vale o perfil com lançamentos mais recentes. Lojas sem perfil não aparecem.
    """
    from core.controle_logic import _ultimo_dia_com_dado, get_perfis_do_mes, ultimo_dia_mes_from_full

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


def lojas_faltantes(lojas: list[dict], resp: dict[str, str]) -> dict:
    """
    Inconsistências entre a tabela de lojas e os perfis dos auditores:
      sem_responsavel — lojas cadastradas que nenhum auditor atende;
      fora_da_tabela  — lojas que aparecem nos perfis mas não estão cadastradas.
    Se `resp` está vazio (ainda não há perfis), não há o que comparar e nada é apontado.
    """
    if not resp:
        return {"sem_responsavel": [], "fora_da_tabela": []}
    cadastradas = {normalizar_loja_valor(lj.get("loja", "")) for lj in lojas} - {""}

    def _ordem(x: str):
        dig = "".join(ch for ch in x if ch.isdigit())
        return (int(dig) if dig else 10**9, x)

    return {
        "sem_responsavel": sorted((c for c in cadastradas if c not in resp), key=_ordem),
        "fora_da_tabela":  sorted((c for c in resp if c not in cadastradas), key=_ordem),
    }
