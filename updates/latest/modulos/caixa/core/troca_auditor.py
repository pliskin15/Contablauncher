"""
core/troca_auditor.py — troca de auditor de uma loja por DATA DE CORTE (sem interface).

A data de corte é o primeiro dia em que o novo auditor responde pela loja:
    - no mês do corte, quem tinha a loja fica só com os dias ANTES do corte (vigência ini..corte-1) e o
      novo auditor fica com os dias A PARTIR do corte até o fim do mês;
    - nos meses seguintes que já têm perfis, a loja sai de quem a tinha e vai inteira para o novo auditor;
    - os dias já lançados a partir do corte (status e histórico) passam para o perfil do novo auditor;
    - quem fica sem nenhum dia da loja no mês perde a loja daquele perfil.
A vigência gravada na planilha de cada perfil é o que bloqueia o preenchimento (ui/controle_lojas.py) e o
que define o responsável no Mapa de Lojas (core/analise_logic.responsaveis_por_loja).

Tudo é calculado numa cópia: se algum mês não puder ser ajustado (ex.: o novo auditor não tem perfil
naquele mês), nada muda e o erro diz o que falta.

Quem pode trocar: administradores, gestores e os usuários de USUARIOS_TROCA_AUDITOR.
"""
from __future__ import annotations

import copy
from datetime import date, datetime

from config import MESES_PTBR
from core.controle_logic import (
    chave_vigencia, ensure_loja_in_perfil, find_planilha_entry, get_perfis_do_mes, inferir_vigencias,
    mover_faixa_dias, ultimo_dia_mes_from_full, vigencia_efetiva,
)

USUARIOS_TROCA_AUDITOR = {"evandro"}
PAPEIS_TROCA_AUDITOR = {"admin", "gestor"}


def pode_trocar_auditor(usuario: dict | None) -> bool:
    u = usuario or {}
    return u.get("role", "") in PAPEIS_TROCA_AUDITOR or \
        str(u.get("username", "")).strip().lower() in USUARIOS_TROCA_AUDITOR


def mes_full(d: date) -> str:
    return f"{MESES_PTBR[d.month - 1]}/{d.year}"


def chave_mes(mf: str) -> tuple[int, int]:
    try:
        nome, ano = mf.split("/")
        return int(ano), MESES_PTBR.index(nome) + 1
    except (ValueError, AttributeError):
        return 0, 0


def _tem_loja(p: dict, loja: str) -> bool:
    return find_planilha_entry(p, loja) is not None or any(l.get("loja") == loja for l in (p.get("lojas") or []))


def responsaveis_no_mes(perfis: list[dict], mf: str, loja: str) -> list[tuple[str, int, int]]:
    """[(auditor, ini, fim)] da loja no mês, em ordem de dias (para mostrar antes de trocar)."""
    ultimo = ultimo_dia_mes_from_full(mf)
    inf = inferir_vigencias(perfis, mf)
    out = []
    for p in get_perfis_do_mes(perfis, mf):
        if not _tem_loja(p, loja):
            continue
        ent = find_planilha_entry(p, loja) or {}
        ini, fim = vigencia_efetiva(ent, ultimo, inf, chave_vigencia(p, loja))
        if ini <= fim:
            out.append((p.get("usuario_dono", ""), ini, fim))
    return sorted(out, key=lambda x: (x[1], x[2]))


def responsavel_em(perfis: list[dict], loja: str, dia: date) -> str | None:
    for dono, ini, fim in responsaveis_no_mes(perfis, mes_full(dia), loja):
        if ini <= dia.day <= fim:
            return dono
    return None


def meses_afetados(perfis: list[dict], loja: str, data_corte: date) -> list[str]:
    """Mês do corte + meses seguintes em que algum perfil tem a loja."""
    alvo = chave_mes(mes_full(data_corte))
    meses = {mes_full(data_corte)}
    for p in perfis:
        mf = p.get("mes", "")
        if chave_mes(mf) > alvo and _tem_loja(p, loja):
            meses.add(mf)
    return sorted(meses, key=chave_mes)


def _perfil_destino(pm: list[dict], loja: str, destino: str) -> dict | None:
    cands = [p for p in pm if p.get("usuario_dono") == destino]
    return next((p for p in cands if _tem_loja(p, loja)), cands[0] if cands else None)


def _entrada(p: dict, loja: str, lojas: list[dict], cnpj: str = "") -> dict:
    ent = find_planilha_entry(p, loja)
    if ent is None:
        info = next((l for l in (p.get("lojas") or []) if l.get("loja") == loja), None) or \
            next((l for l in (lojas or []) if l.get("loja") == loja), {})
        ent = {"loja": loja, "cnpj": cnpj or info.get("cnpj", ""), "dias": {}, "meta": {}}
        p.setdefault("planilha", []).append(ent)
    return ent


def _remover_loja(p: dict, loja: str) -> None:
    p["planilha"] = [e for e in (p.get("planilha") or []) if e.get("loja") != loja]
    p["lojas"] = [l for l in (p.get("lojas") or []) if l.get("loja") != loja]


def _ajustar_mes(pm: list[dict], mf: str, loja: str, dia: int, destino: str, lojas: list[dict],
                 registro: dict) -> list[str]:
    """Aplica a troca num mês (perfis já copiados). Devolve mensagens de erro (vazia = ok)."""
    ultimo = ultimo_dia_mes_from_full(mf)
    perf_d = _perfil_destino(pm, loja, destino)
    if perf_d is None:
        return [f"{destino} não tem perfil em {mf} — crie o perfil dele nesse mês antes de trocar."]
    inf = inferir_vigencias(pm, mf)
    faixas = {}
    for p in pm:
        if _tem_loja(p, loja):
            ent = find_planilha_entry(p, loja) or {}
            faixas[id(p)] = vigencia_efetiva(ent, ultimo, inf, chave_vigencia(p, loja))

    # o novo auditor já tinha a loja num trecho separado (alguém no meio): a vigência é um intervalo só
    if id(perf_d) in faixas:
        ini_d, fim_d = faixas[id(perf_d)]
        if ini_d <= fim_d and fim_d < dia - 1 and any(
                ini <= fim and fim_d < ini < dia for i, (ini, fim) in faixas.items() if i != id(perf_d)):
            return [f"Em {mf}, {destino} já respondeu pela loja {loja} nos dias {ini_d}–{fim_d} e outro auditor "
                    f"assumiu depois. A loja só pode ter um trecho por auditor no mês: use uma data de corte que "
                    f"emende com o trecho dele ou ajuste o outro auditor antes."]

    cnpj = ""
    novo_ini = dia
    for p in pm:
        if p is perf_d or id(p) not in faixas:
            continue
        ini, fim = faixas[id(p)]
        ent = _entrada(p, loja, lojas)
        cnpj = cnpj or ent.get("cnpj", "")
        if fim >= dia:                                       # tinha dias a partir do corte: passam ao novo
            ent_d = _entrada(perf_d, loja, lojas, ent.get("cnpj", ""))
            mover_faixa_dias(ent, ent_d, max(ini, dia), fim)
        if ini >= dia:                                       # ficou sem nenhum dia da loja neste mês
            _remover_loja(p, loja)
            papel = "origem (sem dias no mês)"
        else:
            ent["vigencia"] = {"ini": ini, "fim": min(fim, dia - 1)}
            papel = "origem"
        p.setdefault("transferencias", []).append({**registro, "mes": mf, "papel": papel, "corte": dia - 1})

    ent_d = _entrada(perf_d, loja, lojas, cnpj)
    if id(perf_d) in faixas:
        ini_d, fim_d = faixas[id(perf_d)]
        # emenda com o trecho que ele já tinha — só se ninguém mais ficou com esses dias antes do corte
        # (perfis que traziam a loja o mês inteiro em dois auditores: o novo passa a valer só do corte em diante)
        outros_antes = any(ini < dia and ini <= fim for i, (ini, fim) in faixas.items()
                           if i != id(perf_d) and fim >= ini_d)
        if ini_d <= fim_d and fim_d >= dia - 1 and not outros_antes:
            novo_ini = min(ini_d, dia)
    ent_d["vigencia"] = {"ini": novo_ini, "fim": ultimo}
    ensure_loja_in_perfil(perf_d, loja, lojas, ent_d.get("cnpj", ""))
    perf_d.setdefault("transferencias", []).append({**registro, "mes": mf, "papel": "destino", "corte": dia - 1})
    return []


def transferir_loja(perfis: list[dict], lojas: list[dict], usuario: dict, loja: str, data_corte: date,
                    destino: str) -> tuple[str, list[dict]]:
    """
    Passa `loja` para `destino` a partir de `data_corte` (inclusive), no mês do corte e nos seguintes.
    Altera os perfis da lista (tudo ou nada) e devolve (mensagem, perfis alterados para gravar).
    ValueError com a explicação se não puder.
    """
    if not pode_trocar_auditor(usuario):
        raise ValueError("Somente administradores, gestores e Evandro podem trocar o auditor de uma loja.")
    loja = str(loja or "").strip()
    if not loja or not destino:
        raise ValueError("Informe a loja e o novo auditor.")
    atual = responsavel_em(perfis, loja, data_corte)
    if atual == destino:
        antes = responsaveis_no_mes(perfis, mes_full(data_corte), loja)
        if all(d == destino for d, ini, fim in antes if fim >= data_corte.day):
            raise ValueError(f"{destino} já é o auditor da loja {loja} a partir de {data_corte:%d/%m/%Y}.")

    copia = copy.deepcopy(perfis)
    registro = {"ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "loja": loja,
                "usuario_exec": (usuario or {}).get("username", ""), "data_corte": data_corte.isoformat(),
                "para": destino}
    erros, resumo = [], []
    for mf in meses_afetados(copia, loja, data_corte):
        dia = data_corte.day if mf == mes_full(data_corte) else 1
        pm = get_perfis_do_mes(copia, mf)
        erros += _ajustar_mes(pm, mf, loja, dia, destino, lojas, registro)
        resumo.append(mf)
    if erros:
        raise ValueError("A troca não foi feita (nada mudou):\n\n" + "\n".join(f"• {e}" for e in erros))

    alterados = []
    for orig, novo in zip(perfis, copia):
        if orig != novo:
            orig.clear()
            orig.update(novo)
            alterados.append(orig)
    de = f"{atual} " if atual else ""
    meses_txt = resumo[0] + (f" e {len(resumo) - 1} mês(es) seguinte(s)" if len(resumo) > 1 else "")
    return (f"Loja {loja}: {de}até {date.fromordinal(data_corte.toordinal() - 1):%d/%m/%Y} → "
            f"{destino} a partir de {data_corte:%d/%m/%Y} ({meses_txt})."
            if atual else f"Loja {loja}: {destino} a partir de {data_corte:%d/%m/%Y} ({meses_txt})."), alterados


def previa(perfis: list[dict], lojas: list[dict], usuario: dict, loja: str, data_corte: date,
           destino: str) -> tuple[list[str], str | None]:
    """Como fica cada mês afetado (simulação numa cópia) e o erro, se a troca não puder ser feita."""
    copia = copy.deepcopy(perfis)
    try:
        transferir_loja(copia, lojas, {**(usuario or {}), "role": "admin"}, loja, data_corte, destino)
    except ValueError as e:
        return [], str(e)
    linhas = []
    for mf in meses_afetados(perfis, loja, data_corte):
        partes = [f"{dono} {ini}–{fim}" for dono, ini, fim in responsaveis_no_mes(copia, mf, loja)]
        linhas.append(f"{mf}: " + ("  ·  ".join(partes) or "—"))
    return linhas, None


def lojas_que_continuam(perfil: dict) -> list[dict]:
    """Lojas do perfil que seguem com o auditor no mês seguinte (a vigência vai até o fim do mês).
    Usado para sugerir as lojas do próximo perfil: quem passou a loja adiante não a recebe de volta."""
    ultimo = ultimo_dia_mes_from_full(perfil.get("mes", ""))
    saida = []
    for l in (perfil.get("lojas") or []):
        ent = find_planilha_entry(perfil, l.get("loja")) or {}
        _ini, fim = vigencia_efetiva(ent, ultimo)
        if fim >= ultimo:
            saida.append(l)
    return saida
