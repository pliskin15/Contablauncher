"""
core/cofre_conciliacao.py — Motor de conciliação do Cofre (Prossegur e Brinks).

Portado de prossegur/painel.py e brinks/painel.py do app Cofre (Contabilidade),
com a mesma lógica; só mudou a origem dos dados (recebidos por parâmetro) e os
feriados, calculados aqui (sem a biblioteca `holidays`). Funções puras: sem rede.

Status de cada linha: ok | divergente | sem_credito | sem_deposito.
"""
from __future__ import annotations

from collections import defaultdict
from datetime import date, datetime, timedelta

HORA_CORTE_CRED = 16     # lançamentos a partir das 16h contam no próximo dia útil
TOL = 0.01


# ─────────────────────────────────────────────────────────────────────────────
# FERIADOS NACIONAIS (iguais ao holidays.Brazil usado no Cofre)
# ─────────────────────────────────────────────────────────────────────────────

def _pascoa(ano: int) -> date:
    a, b, c = ano % 19, ano // 100, ano % 100
    d, e = b // 4, b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = c // 4, c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    mes = (h + l - 7 * m + 114) // 31
    dia = (h + l - 7 * m + 114) % 31 + 1
    return date(ano, mes, dia)


_cache_feriados: dict[int, frozenset] = {}


def feriados_br(ano: int) -> frozenset:
    if ano not in _cache_feriados:
        fixos = [(1, 1), (4, 21), (5, 1), (9, 7), (10, 12), (11, 2), (11, 15), (12, 25)]
        if ano >= 2024:
            fixos.append((11, 20))                       # Consciência Negra (nacional desde 2024)
        dias = {date(ano, m, d) for m, d in fixos}
        dias.add(_pascoa(ano) - timedelta(days=2))       # Sexta-feira Santa
        _cache_feriados[ano] = frozenset(dias)
    return _cache_feriados[ano]


def _eh_feriado(d: date) -> bool:
    return d in feriados_br(d.year)


# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def parse_data(s) -> datetime | None:
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y %H:%M:%S",
                "%d-%m-%Y %H:%M:%S", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(str(s).strip(), fmt)
        except ValueError:
            continue
    return None


def proximo_util(dt: datetime) -> datetime:
    dt = dt + timedelta(days=1)
    while dt.weekday() >= 5 or _eh_feriado(dt.date()):
        dt = dt + timedelta(days=1)
    return dt


def _fmt_date(dt: datetime) -> str:
    return dt.strftime("%d/%m/%Y")


def _iguais(a, b, tol: float = TOL) -> bool:
    return abs(float(a or 0) - float(b or 0)) <= tol


def _loja_int(v) -> str:
    return str(int(str(v)))


def _aplicar_ajustes_manuais(linhas: list[dict], ajustes: dict, prossegur: bool) -> None:
    for linha in linhas:
        aj = ajustes.get((str(linha["loja"]), linha["data_deposito"]))
        if not aj:
            continue
        if prossegur:
            # só sobrescreve o que foi editado manualmente
            if aj.get("status"):
                linha["status"] = aj["status"]
            if aj.get("observacao") is not None:
                linha["observacao"] = aj["observacao"]
            if aj.get("data_credito_esperada"):
                linha["data_credito_esperada"] = aj["data_credito_esperada"]
            for campo in ("total_deposito", "total_credito", "memo_remessa",
                          "dif_dep_memo", "dif_dep_cred"):
                if aj.get(campo) is not None:
                    linha[campo] = aj[campo]
        else:
            linha["total_deposito"] = aj["total_deposito"]
            linha["total_credito"] = aj["total_credito"]
            linha["memo_remessa"] = aj["memo_remessa"]
            linha["dif_dep_memo"] = aj["dif_dep_memo"] or 0.0
            linha["dif_dep_cred"] = aj["dif_dep_cred"] or 0.0
            linha["status"] = aj["status"]
            linha["observacao"] = aj["observacao"] or ""
            if aj.get("data_credito_esperada"):
                linha["data_credito_esperada"] = aj["data_credito_esperada"]


# ─────────────────────────────────────────────────────────────────────────────
# PROSSEGUR
# ─────────────────────────────────────────────────────────────────────────────

def conciliar_prossegur(depositos_resumo: list[dict], lancamentos: list[dict],
                        creditos: list[dict], mem_idx: dict[tuple[str, str], float],
                        ajustes: dict) -> list[dict]:
    """
    Depósito ajustado (corte 16h) × créditos. Por loja, acumula os lançamentos em ordem
    cronológica até igualar cada crédito; cada grupo gera uma linha.

    depositos_resumo — [{data_corte, loja, total}]   (total por loja/dia)
    lancamentos      — [{data_deposito, data_hora, loja, valor}]
    creditos         — [{data, loja, debito}]        (total por loja/dia)
    mem_idx          — {(loja, 'DD/MM/AAAA'): valor do memorando}
    ajustes          — {(loja, data_deposito): dados}  (ajustes manuais salvos)
    """
    mem_idx = dict(mem_idx)
    for (loja, data_dep), aj in ajustes.items():          # memorando digitado à mão vale
        if aj.get("memo_remessa") is not None:
            mem_idx[(loja, data_dep)] = float(aj["memo_remessa"])

    # 1. total documental por (data, loja)
    dep_doc_idx: dict[tuple[str, str], float] = defaultdict(float)
    for d in depositos_resumo:
        dt_d = parse_data(d["data_corte"])
        if dt_d:
            dep_doc_idx[(_fmt_date(dt_d), _loja_int(d["loja"]))] += float(d["total"])

    # 1b. fila de lançamentos individuais por loja
    deps_por_loja: dict[str, list] = defaultdict(list)
    for lanc in lancamentos:
        dt = parse_data(lanc.get("data_hora") or lanc.get("data_deposito") or "")
        if dt:
            deps_por_loja[_loja_int(lanc["loja"])].append((dt, _fmt_date(dt), float(lanc["valor"])))
    for loja in deps_por_loja:
        deps_por_loja[loja].sort(key=lambda x: x[0])

    # 2. créditos por loja
    creds_por_loja: dict[str, list] = defaultdict(list)
    for c in creditos:
        dt = parse_data(c["data"])
        if dt:
            creds_por_loja[_loja_int(c["loja"])].append((dt, _fmt_date(dt), float(c["debito"])))
    for loja in creds_por_loja:
        creds_por_loja[loja].sort(key=lambda x: x[0])

    # 3. agrupamento depósitos -> créditos
    linhas: list[dict] = []
    todas_lojas = set(deps_por_loja) | set(creds_por_loja)

    for loja in sorted(todas_lojas, key=lambda x: int(x) if x.isdigit() else x):
        fila_deps = list(deps_por_loja.get(loja, []))
        fila_creds = list(creds_por_loja.get(loja, []))
        dep_cursor = 0

        for (dt_cred, data_cred_str, valor_cred) in fila_creds:
            acum = 0.0
            deps_do_grupo: list[dict] = []

            i = dep_cursor
            while i < len(fila_deps):
                dt_dep, data_dep_str, valor_dep = fila_deps[i]
                if dt_dep.hour >= HORA_CORTE_CRED:
                    data_efetiva = proximo_util(dt_dep).date()
                else:
                    data_efetiva = dt_dep.date()
                if data_efetiva > dt_cred.date():
                    break
                if acum + valor_dep > valor_cred + TOL:
                    break
                acum += valor_dep
                deps_do_grupo.append({
                    "data_deposito": data_efetiva.strftime("%d/%m/%Y"),
                    "data_doc":      data_dep_str,
                    "valor":         valor_dep,
                })
                i += 1
            dep_cursor = i

            if deps_do_grupo:
                data_ref = deps_do_grupo[-1]["data_deposito"]
                dias_grupo = {d["data_deposito"] for d in deps_do_grupo}
                dias_doc = {d["data_doc"] for d in deps_do_grupo}
            else:
                data_ref, dias_grupo, dias_doc = data_cred_str, set(), set()

            dias_doc_migrados = {d["data_doc"] for d in deps_do_grupo
                                 if d["data_doc"] != d["data_deposito"]}

            data_doc_ref = deps_do_grupo[-1]["data_doc"] if deps_do_grupo else data_ref
            total_dep = dep_doc_idx.get((data_doc_ref, loja), 0.0)
            total_memo = float(mem_idx.get((loja, data_doc_ref), 0.0))
            tem_memo = (loja, data_doc_ref) in mem_idx
            dif_dep_memo = total_dep - total_memo

            g1_ok = tem_memo and _iguais(total_dep, total_memo) and all(
                d in dias_doc_migrados
                or ((loja, d) in mem_idx
                    and _iguais(dep_doc_idx.get((d, loja), 0.0), float(mem_idx.get((loja, d), 0.0))))
                for d in dias_doc
            )

            # status individual de cada dia do grupo
            status_por_dia: dict[str, str] = {}
            ef_para_doc = {d["data_deposito"]: d["data_doc"] for d in deps_do_grupo}
            for dia_ef in dias_grupo:
                dia_doc = ef_para_doc.get(dia_ef, dia_ef)
                dep_dia = dep_doc_idx.get((dia_doc, loja), 0.0)
                memo_dia = float(mem_idx.get((loja, dia_doc), 0.0))
                tem_memo_dia = (loja, dia_doc) in mem_idx
                if dia_doc != dia_ef:                       # dia migrado (depósito após o corte)
                    memo_ef = float(mem_idx.get((loja, dia_ef), 0.0))
                    tem_ef = (loja, dia_ef) in mem_idx
                    dep_ef = dep_doc_idx.get((dia_ef, loja), 0.0)
                    if tem_ef and _iguais(dep_ef, memo_ef) and dep_ef > 0:
                        status_por_dia[dia_ef] = "ok"
                    else:
                        status_por_dia[dia_ef] = "divergente"
                elif not tem_memo_dia:
                    status_por_dia[dia_ef] = "divergente"
                elif _iguais(dep_dia, memo_dia) and dep_dia > 0:
                    status_por_dia[dia_ef] = "ok"
                else:
                    status_por_dia[dia_ef] = "divergente"

            total_dep_ajust = acum
            dif_dep_cred = total_dep_ajust - valor_cred
            g2_ok = _iguais(total_dep_ajust, valor_cred) and total_dep_ajust > 0

            if total_dep_ajust == 0.0:
                status = "sem_credito"
            elif not tem_memo:
                status = "divergente"
            elif g1_ok and g2_ok:
                status, dif_dep_memo, dif_dep_cred = "ok", 0.0, 0.0
            else:
                status = "divergente"

            status_por_dia[data_ref] = status
            linhas.append({
                "data_deposito":         data_ref,
                "data_credito_esperada": data_cred_str,
                "loja":                  loja,
                "datas_grupo":           sorted(dias_grupo) if dias_grupo else [data_ref],
                "status_por_dia":        status_por_dia,
                "total_deposito":        total_dep,
                "memo_remessa":          total_memo,
                "dif_dep_memo":          dif_dep_memo,
                "total_deposito_cred":   total_dep_ajust,
                "total_credito":         valor_cred,
                "dif_dep_cred":          dif_dep_cred,
                "depositos_ajust":       deps_do_grupo,
                "status":                status,
                "observacao":            "",
            })

        # depósitos que sobraram (sem crédito)
        # Uma linha por dia: o painel tem um quadrinho por loja/dia, então com uma linha por lançamento só o
        # último aparecia (loja 39, 01/12/2026: R$ 205,00 em vez de R$ 505,00).
        sobras_por_dia: dict[str, list[float]] = defaultdict(list)
        for (_dt, data_dep_str, valor_dep) in fila_deps[dep_cursor:]:
            sobras_por_dia[data_dep_str].append(valor_dep)

        for data_dep_str, valores in sobras_por_dia.items():
            total_dep   = round(dep_doc_idx.get((data_dep_str, loja), 0.0), 2)   # o dia todo, como o memorando
            sem_credito = round(sum(valores), 2)                                 # só o que o banco não creditou
            total_memo  = float(mem_idx.get((loja, data_dep_str)) or 0.0)
            linhas.append({
                "data_deposito":         data_dep_str,
                "data_credito_esperada": "",
                "loja":                  loja,
                "total_deposito":        total_dep,
                "memo_remessa":          total_memo,
                "dif_dep_memo":          total_dep - total_memo,
                "total_deposito_cred":   sem_credito,
                "total_credito":         0.0,
                "dif_dep_cred":          sem_credito,
                "depositos_ajust":       [{"data_deposito": data_dep_str, "valor": v} for v in valores],
                "status":                "sem_credito",
                "observacao":            "",
            })

    _aplicar_ajustes_manuais(linhas, ajustes, prossegur=True)

    def _chave(l):
        d = parse_data(l["data_deposito"]) if l["data_deposito"] != "—" else datetime.max
        n = int(l["loja"]) if str(l["loja"]).isdigit() else 0
        return (d, n)

    linhas.sort(key=_chave)
    return linhas


# ─────────────────────────────────────────────────────────────────────────────
# BRINKS
# ─────────────────────────────────────────────────────────────────────────────

def conciliar_brinks(depositos: list[dict], creditos: list[dict],
                     mem_idx: dict[tuple[str, str], float], ajustes: dict) -> list[dict]:
    """
    Depósito × memorando (dia a dia) e depósito × crédito (agrupado pelo próximo dia útil).

    depositos — [{data_corte, loja, total}]   (total por data/loja/serial)
    creditos  — [{data, loja, debito}]
    """
    cred_idx: dict[tuple, float] = {}
    for c in creditos:
        key = (c["data"], c["loja"])
        cred_idx[key] = cred_idx.get(key, 0.0) + c["debito"]

    dep_idx: dict[tuple, float] = {}
    for d in depositos:
        loja_norm = _loja_int(d["loja"])
        dt_corte = parse_data(d["data_corte"])
        data_fmt = _fmt_date(dt_corte) if dt_corte else d["data_corte"]
        key = (data_fmt, loja_norm)
        dep_idx[key] = dep_idx.get(key, 0.0) + d["total"]

    grupo_idx: dict[tuple, dict] = {}
    for (data_dep_str, loja), total_dep in dep_idx.items():
        dt_dep = parse_data(data_dep_str)
        if dt_dep is None:
            continue
        key_cred = (_fmt_date(proximo_util(dt_dep)), loja)
        g = grupo_idx.setdefault(key_cred, {"datas_deposito": [], "total_deposito": 0.0})
        g["datas_deposito"].append(data_dep_str)
        g["total_deposito"] += total_dep

    linhas: list[dict] = []
    processados_cred: set = set()

    for (data_cred_str, loja), grupo in sorted(grupo_idx.items()):
        total_dep = grupo["total_deposito"]
        datas_dep = sorted(grupo["datas_deposito"], key=lambda s: parse_data(s) or datetime.max)

        total_memo, tem_memo = 0.0, False
        for data_dep_str in datas_dep:
            memo_val = mem_idx.get((loja, data_dep_str))
            if memo_val is not None:
                total_memo += float(memo_val or 0)
                tem_memo = True

        key_cred = (data_cred_str, loja)
        total_cred = cred_idx.get(key_cred, 0.0)
        processados_cred.add(key_cred)

        dif_dep_memo = total_dep - total_memo
        dif_dep_cred = total_dep - total_cred
        g1_ok = tem_memo and _iguais(total_dep, total_memo)
        g2_ok = total_cred > 0 and _iguais(total_dep, total_cred)

        if total_cred == 0.0:
            status = "sem_credito"
        elif not tem_memo:
            status = "divergente"
        elif g1_ok and g2_ok:
            status, dif_dep_memo, dif_dep_cred = "ok", 0.0, 0.0
        else:
            status = "divergente"

        for idx_d, data_dep_str in enumerate(datas_dep):
            linhas.append({
                "data_deposito":         data_dep_str,
                "data_credito_esperada": data_cred_str,
                "loja":                  loja,
                "total_deposito":        dep_idx[(data_dep_str, loja)],
                "total_deposito_grupo":  total_dep,
                "total_credito":         total_cred if idx_d == 0 else 0.0,
                "memo_remessa":          mem_idx.get((loja, data_dep_str)),
                "memo_remessa_grupo":    total_memo,
                "dif_dep_memo":          dif_dep_memo if idx_d == 0 else 0.0,
                "dif_dep_cred":          dif_dep_cred if idx_d == 0 else 0.0,
                "status":                status,
                "grupo_size":            len(datas_dep),
                "observacao":            "",
            })

    for (data_cred_str, loja), total_cred in cred_idx.items():
        if (data_cred_str, loja) not in processados_cred:
            linhas.append({
                "data_deposito":         "—",
                "data_credito_esperada": data_cred_str,
                "loja":                  loja,
                "total_deposito":        0.0,
                "total_deposito_grupo":  0.0,
                "total_credito":         total_cred,
                "memo_remessa":          None,
                "memo_remessa_grupo":    0.0,
                "dif_dep_memo":          0.0,
                "dif_dep_cred":          total_cred,
                "status":                "sem_deposito",
                "grupo_size":            1,
                "observacao":            "",
            })

    _aplicar_ajustes_manuais(linhas, ajustes, prossegur=False)
    return linhas


# ─────────────────────────────────────────────────────────────────────────────
# DETALHE DE UMA CÉLULA (o que o Cofre mostra ao clicar num quadrado)
# ─────────────────────────────────────────────────────────────────────────────

def detalhe_prossegur(linha: dict, data_clicada: str | None, dep_dia: dict, memos: dict) -> dict:
    """
    Valores do detalhe da Prossegur. Ao clicar num dia intermediário do grupo, o total
    depositado e o memorando são os daquele dia; o bloco depósito ajustado × crédito é
    sempre o do grupo. O status é recalculado ao abrir, como no Cofre.

    dep_dia — {(loja, 'DD/MM/AAAA'): soma dos lançamentos daquela data documental}
    memos   — {(loja, 'DD/MM/AAAA'): memorando}
    """
    data_exibida = data_clicada or linha["data_deposito"]
    intermediario = bool(data_clicada and data_clicada != linha.get("data_deposito"))
    if intermediario:
        loja = _loja_int(linha["loja"])
        dep = float(dep_dia.get((loja, data_clicada), 0.0))
        memo = float(memos.get((loja, data_clicada), 0.0))
    else:
        dep = linha.get("total_deposito", 0.0)
        memo = linha.get("memo_remessa") or 0.0
    dep_cred = linha.get("total_deposito_cred", linha.get("total_deposito", 0.0))
    cred = linha.get("total_credito", 0.0)

    g1_ok = memo > 0 and _iguais(dep, memo)
    g2_ok = cred > 0 and _iguais(dep_cred, cred)
    if intermediario:
        status = "ok" if (memo != 0.0 and g1_ok) else "divergente"
    elif cred == 0.0:
        status = "sem_credito"
    elif memo == 0.0:
        status = "divergente"
    elif g1_ok and g2_ok:
        status = "ok"
    else:
        status = "divergente"

    return {
        "data_exibida": data_exibida, "data_credito": linha.get("data_credito_esperada", ""),
        "dep": dep, "memo": memo, "dep_cred": dep_cred, "cred": cred,
        "dif_memo": 0.0 if g1_ok else abs(dep - memo),
        "dif_cred": 0.0 if g2_ok else abs(dep_cred - cred),
        "status": status, "observacao": linha.get("observacao", "") or "",
        "depositos": linha.get("depositos_ajust") or [],
        "grupo_size": 1, "total_grupo": None,
    }


def detalhe_brinks(linha: dict) -> dict:
    """Valores do detalhe da Brinks (mostra o que está na linha; sem recalcular)."""
    grupo_size = linha.get("grupo_size", 1)
    return {
        "data_exibida": linha["data_deposito"], "data_credito": linha.get("data_credito_esperada", ""),
        "dep": linha.get("total_deposito", 0.0), "memo": linha.get("memo_remessa") or 0.0,
        "dep_cred": None, "cred": linha.get("total_credito", 0.0),
        "dif_memo": linha.get("dif_dep_memo", 0.0) or 0.0,
        "dif_cred": linha.get("dif_dep_cred", 0.0) or 0.0,
        "status": linha["status"], "observacao": linha.get("observacao", "") or "",
        "depositos": [], "grupo_size": grupo_size,
        "total_grupo": linha.get("total_deposito_grupo", linha.get("total_deposito", 0.0)),
    }
