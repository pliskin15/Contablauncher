"""
cofre/brinks_regras.py — conciliação do Cofre Brinks (sem interface).

    conciliar   — depósitos × memorandos × créditos: dias de depósito em fila pelo crédito previsto (próximo dia
                  útil após a inclusão no cofre; crédito atrasado pode juntar dias),
                  com os ajustes manuais salvos por cima
    recalcular  — status e diferenças do detalhe quando o usuário edita os valores
    ler_depositos — planilha de depósitos (styles.xml corrigido antes de ler)
    salvar_ajuste — grava o ajuste manual do detalhe

Usado pela tela antiga (brinks/) e pela nova (ui_qt/cofre.py).
"""
from __future__ import annotations

import os
import shutil
import tempfile
import zipfile
from datetime import datetime, timedelta

import holidays
import pandas as pd

from cofre.comum import ColunasFaltando, MESES_PT, carregar_mapa, iguais  # noqa: F401
from core import database as db
from core.memorando_service import get_memorandos_por_loja_dia

TRANSPORTADORA = "brinks"

# ──────────────────────────────────────────────────────────────────────────── #
#  Helpers de data                                                              #
# ──────────────────────────────────────────────────────────────────────────── #

FERIADOS_BR = holidays.Brazil(years=range(2024, 2030))

def _parse(s: str) -> datetime | None:
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y %H:%M:%S"):
        try:
            return datetime.strptime(s.strip(), fmt)
        except ValueError:
            continue
    return None

def _proximo_util(dt: datetime) -> datetime:
    dt = dt + timedelta(days=1)
    while dt.weekday() >= 5 or dt.date() in FERIADOS_BR:
        dt = dt + timedelta(days=1)
    return dt

def _credito_esperado(dt: datetime) -> datetime:
    return _proximo_util(dt)

def _fmt_brl(v: float) -> str:
    return (
        f"R$ {abs(v):,.2f}"
        .replace(",", "X").replace(".", ",").replace("X", ".")
    )

def _fmt_date(dt: datetime) -> str:
    return dt.strftime("%d/%m/%Y")


# ──────────────────────────────────────────────────────────────────────────── #
#  Motor de conciliação                                                         #
# ──────────────────────────────────────────────────────────────────────────── #

def _carregar_memorandos_para(depositos: list[dict]) -> dict[tuple[str, str], float]:
    meses: set[tuple[int, int]] = set()
    lojas: set[str] = set()
    for d in depositos:
        dt = _parse(d.get("data_corte", ""))
        if dt:
            meses.add((dt.year, dt.month))
            lojas.add(str(int(str(d["loja"]))))
    mem_idx: dict[tuple[str, str], float] = {}
    for (ano, mes) in meses:
        parcial = get_memorandos_por_loja_dia(ano, mes, list(lojas))
        mem_idx.update(parcial)
    return mem_idx


def _ultima_inclusao(dias: set) -> dict[tuple[str, str], datetime]:
    """(data_deposito, loja) → data da última inclusão no cofre daquele dia. Só para os dias pedidos."""
    buscar = getattr(db, "get_inclusoes_brinks", None)
    if buscar is None:
        return {}
    saida: dict[tuple[str, str], datetime] = {}
    for r in buscar():
        try:
            chave = (_fmt_date(_parse(str(r["data_deposito"])[:10])), str(int(str(r["loja"]))))
            dt = _parse(str(r["data_inclusao"])[:10])
        except (TypeError, ValueError, AttributeError):
            continue
        if dt is None or chave not in dias:
            continue
        if chave not in saida or dt > saida[chave]:
            saida[chave] = dt
    return saida


def _casar_dias(dias: list, cred: dict, tol: float = 0.01):
    """
    Casa os dias de depósito de uma loja com os créditos do banco (mesma ideia da Prosegur).

    dias = [(data_deposito: date, crédito previsto: date, total)] em ordem de data. O banco
    credita os dias em fila: cada crédito é uma sequência seguida de dias, todos anteriores à
    data do crédito — normalmente só o dia anterior, mas quando o banco atrasa um crédito junta
    dois ou três dias. Duas passadas:
      1. sequência que soma exatamente o crédito, a partir do fim da última casada (pode pular
         dias que já deviam ter sido creditados); crédito que não fecha NÃO move a fila;
      2. crédito que não fechou fica com os dias que sobraram entre as vizinhas e cujo crédito
         previsto é aquela data (divergente).
    Retorna ({data do crédito: [índices dos dias]}, [índices sem crédito]).
    """
    casado: dict = {}
    cursor = 0
    for d in sorted(cred):
        inicio = cursor
        while inicio < len(dias):
            acum, fim = 0.0, None
            for j in range(inicio, len(dias)):
                if dias[j][0] >= d:
                    break
                acum += dias[j][2]
                if abs(acum - cred[d]) <= tol:
                    fim = j + 1
                    break
                if acum > cred[d] + tol:
                    break
            if fim is not None:
                casado[d] = (inicio, fim)
                cursor = fim
                break
            if dias[inicio][1] > d:
                break
            inicio += 1

    usado = [False] * len(dias)
    for (i, f) in casado.values():
        for j in range(i, f):
            usado[j] = True
    datas = sorted(cred)
    grupos: dict = {}
    for k, d in enumerate(datas):
        if d in casado:
            grupos[d] = list(range(*casado[d]))
            continue
        de = max((casado[x][1] for x in datas[:k] if x in casado), default=0)
        ate = min((casado[x][0] for x in datas[k + 1:] if x in casado), default=len(dias))
        idx = [j for j in range(de, ate) if not usado[j] and dias[j][1] == d]
        for j in idx:
            usado[j] = True
        grupos[d] = idx
    return grupos, [j for j in range(len(dias)) if not usado[j]]


def conciliar() -> list[dict]:
    """
    Depósitos × memorandos × créditos. O banco credita no próximo dia útil depois da INCLUSÃO no
    cofre (depósito das 00:15 vale como do dia da inclusão, não da "Data do Depósito" da Brinks) e,
    quando atrasa, junta dias num crédito só — ver _casar_dias. O memorando é conferido pela data
    do depósito.
    """
    depositos = db.get_resumo_depositos_brinks()
    creditos  = db.get_creditos_brinks()

    def _iguais(a, b, tol=0.01):
        return abs(float(a or 0) - float(b or 0)) <= tol

    # ── memorandos Supabase ────────────────────────────────────────────────
    mem_idx = _carregar_memorandos_para(depositos)

    # ── créditos por loja: data → total ───────────────────────────────────
    cred_loja: dict[str, dict] = {}
    for c in creditos:
        dt = _parse(str(c["data"]))
        if dt is None:
            continue
        lj = str(c["loja"])
        cred_loja.setdefault(lj, {})
        cred_loja[lj][dt.date()] = cred_loja[lj].get(dt.date(), 0.0) + float(c["debito"])

    # ── índice de depósitos: (data_deposito DD/MM/YYYY, loja) → total ─────
    dep_idx: dict[tuple, float] = {}
    for d in depositos:
        try:
            loja_norm = str(int(str(d["loja"])))
        except ValueError:
            loja_norm = str(d["loja"])
        dt_corte  = _parse(d["data_corte"])
        data_fmt  = _fmt_date(dt_corte) if dt_corte else d["data_corte"]
        key = (data_fmt, loja_norm)
        dep_idx[key] = dep_idx.get(key, 0.0) + d["total"]

    inclusao = _ultima_inclusao(set(dep_idx))

    dias_loja: dict[str, list] = {}
    for (data_dep_str, loja), total in dep_idx.items():
        dt_dep = _parse(data_dep_str)
        if dt_dep is None:
            continue
        base = max(dt_dep, inclusao.get((data_dep_str, loja), dt_dep))
        dias_loja.setdefault(loja, []).append((dt_dep.date(), _credito_esperado(base).date(), total))

    linhas = []

    def _linhas_grupo(loja, data_cred_str, datas_dep, total_cred, tem_credito):
        total_dep = sum(dep_idx[(d, loja)] for d in datas_dep)

        # ── Grupo 1: Depósito × Memorando (soma dos dias do grupo) ────────
        total_memo = 0.0
        tem_memo   = False
        for data_dep_str in datas_dep:
            memo_val = mem_idx.get((loja, data_dep_str))
            if memo_val is not None:
                total_memo += float(memo_val or 0)
                tem_memo = True

        dif_dep_memo = total_dep - total_memo   # positivo = depósito maior
        dif_dep_cred = total_dep - total_cred   # positivo = depósito maior

        # ── Status: verde só se AMBOS os grupos batem ─────────────────────
        g1_ok = tem_memo and _iguais(total_dep, total_memo)
        g2_ok = total_cred > 0 and _iguais(total_dep, total_cred)

        if not tem_credito or total_cred == 0.0:
            status = "sem_credito"
        elif not tem_memo:
            status = "divergente"
        elif g1_ok and g2_ok:
            status = "ok"
            dif_dep_memo = 0.0
            dif_dep_cred = 0.0
        else:
            status = "divergente"

        # Gera uma linha por data de depósito do grupo
        for idx_d, data_dep_str in enumerate(datas_dep):
            memo_val = mem_idx.get((loja, data_dep_str))
            linhas.append({
                "data_deposito":         data_dep_str,
                "data_credito_esperada": data_cred_str,
                "loja":                  loja,
                "total_deposito":        dep_idx[(data_dep_str, loja)],
                "total_deposito_grupo":  total_dep,
                "total_credito":         total_cred if idx_d == 0 else 0.0,
                "memo_remessa":          memo_val,
                "memo_remessa_grupo":    total_memo,
                # diferenças separadas por grupo
                "dif_dep_memo":          dif_dep_memo if idx_d == 0 else 0.0,
                "dif_dep_cred":          dif_dep_cred if idx_d == 0 else 0.0,
                "status":                status,
                "grupo_size":            len(datas_dep),
                "observacao":            "",
            })

    def _fmt(d) -> str:
        return d.strftime("%d/%m/%Y")

    for loja in sorted(set(dias_loja) | set(cred_loja), key=lambda x: int(x) if x.isdigit() else 0):
        dias = sorted(dias_loja.get(loja, []))
        cred = cred_loja.get(loja, {})
        grupos, sobras = _casar_dias(dias, cred)
        for d in sorted(cred):
            if not grupos[d]:
                # crédito sem depósito correspondente
                linhas.append({
                    "data_deposito":         "—",
                    "data_credito_esperada": _fmt(d),
                    "loja":                  loja,
                    "total_deposito":        0.0,
                    "total_deposito_grupo":  0.0,
                    "total_credito":         cred[d],
                    "memo_remessa":          None,
                    "memo_remessa_grupo":    0.0,
                    "dif_dep_memo":          0.0,
                    "dif_dep_cred":          cred[d],
                    "status":                "sem_deposito",
                    "grupo_size":            1,
                    "observacao":            "",
                })
                continue
            _linhas_grupo(loja, _fmt(d), [_fmt(dias[j][0]) for j in grupos[d]], cred[d], True)
        # dias sem crédito: agrupados pelo crédito previsto
        sem: dict = {}
        for j in sobras:
            sem.setdefault(dias[j][1], []).append(_fmt(dias[j][0]))
        for prev in sorted(sem):
            _linhas_grupo(loja, _fmt(prev), sem[prev], 0.0, False)

    # ── Aplica ajustes manuais salvos ────────────────────────────
    ajustes = db.get_ajustes("brinks")
    for linha in linhas:
        key = (linha["loja"], linha["data_deposito"])
        if key in ajustes:
            aj = ajustes[key]
            linha["total_deposito"]        = aj["total_deposito"]
            linha["total_credito"]         = aj["total_credito"]
            linha["memo_remessa"]          = aj["memo_remessa"]
            linha["dif_dep_memo"]          = aj["dif_dep_memo"] or 0.0
            linha["dif_dep_cred"]          = aj["dif_dep_cred"] or 0.0
            linha["status"]                = aj["status"]
            linha["observacao"]            = aj["observacao"] or ""
            if aj.get("data_credito_esperada"):
                linha["data_credito_esperada"] = aj["data_credito_esperada"]

    return linhas


# ──────────────────────────────────────────────────────────────────────────── #
#  Detalhe (edição manual)                                                      #
# ──────────────────────────────────────────────────────────────────────────── #

def recalcular(dep: float, cred: float, memo: float) -> tuple[str, float, float]:
    """(status, dif dep×memo, dif dep×crédito) depois de editar os valores no detalhe."""
    g1_ok = memo > 0 and iguais(dep, memo)
    g2_ok = cred > 0 and iguais(dep, cred)

    if cred == 0.0:
        status = "sem_credito"
    elif memo == 0.0:
        status = "divergente"
    elif g1_ok and g2_ok:
        status = "ok"
    else:
        status = "divergente"

    dif_memo = 0.0 if (status == "ok") else abs(dep - memo)
    dif_cred = 0.0 if (status == "ok") else abs(dep - cred)
    return status, dif_memo, dif_cred


def salvar_ajuste(linha: dict, dep: float, cred: float, memo: float, status: str, dif_memo: float,
                  dif_cred: float, observacao: str, data_credito: str) -> None:
    """Atualiza a linha e grava o ajuste (chave: loja + data do depósito)."""
    linha["total_deposito"]        = dep
    linha["total_credito"]         = cred
    linha["memo_remessa"]          = memo or None
    linha["dif_dep_memo"]          = dif_memo
    linha["dif_dep_cred"]          = dif_cred
    linha["status"]                = status
    linha["observacao"]            = observacao.strip()
    linha["data_credito_esperada"] = data_credito
    db.salvar_ajuste(TRANSPORTADORA, linha["loja"], linha["data_deposito"], {
        "total_deposito":        linha["total_deposito"],
        "total_credito":         linha["total_credito"],
        "memo_remessa":          linha["memo_remessa"],
        "dif_dep_memo":          dif_memo,
        "dif_dep_cred":          dif_cred,
        "status":                status,
        "observacao":            linha["observacao"],
        "data_credito_esperada": data_credito,
    })


# ──────────────────────────────────────────────────────────────────────────── #
#  Painel: filtros                                                              #
# ──────────────────────────────────────────────────────────────────────────── #

def filtrar(linhas: list[dict], status: str, uf: str, mes: int | None, ano: int | None,
            loja_uf: dict[str, str]) -> list[dict]:
    """status 'todos' | ok | divergente | sem_credito; uf 'Todas' | UF; mes/ano None = todos."""
    exibir = []
    for l in linhas:
        if status != "todos" and l["status"] != status:
            continue
        if uf != "Todas":
            if loja_uf.get(str(l["loja"]), "") != uf:
                continue
        if mes is not None or ano is not None:
            dt = _parse(l["data_deposito"])
            if dt is None:
                continue
            if mes is not None and dt.month != mes:
                continue
            if ano is not None and dt.year != ano:
                continue
        exibir.append(l)
    return exibir


def anos(linhas: list[dict]) -> list[str]:
    a = set()
    for l in linhas:
        dt = _parse(l["data_deposito"])
        if dt:
            a.add(str(dt.year))
    return sorted(a, reverse=True)


# ──────────────────────────────────────────────────────────────────────────── #
#  Depósitos (planilha)                                                         #
# ──────────────────────────────────────────────────────────────────────────── #

def loja_por_serial(serial: str, mapa: dict | None = None) -> str:
    mapa = carregar_mapa() if mapa is None else mapa
    loja = mapa.get("brinks_map", {}).get(str(serial).strip())
    return loja if loja else f"({serial})"


def ler_excel_seguro(path: str) -> pd.DataFrame:
    """Lê o xlsx trocando o styles.xml (que vem corrompido do portal) por um mínimo válido."""
    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = os.path.join(tmp, "planilha.xlsx")
        shutil.copy2(path, tmp_path)

        with zipfile.ZipFile(tmp_path, "r") as z:
            names = z.namelist()
            contents = {name: z.read(name) for name in names}

        styles_corrigido = (
            '<?xml version="1.0" encoding="utf-8"?>'
            '<x:styleSheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<x:fonts><x:font /><x:font><x:b /><x:sz val="12" /><x:name val="Arial" /></x:font></x:fonts>'
            '<x:fills>'
            '<x:fill><x:patternFill patternType="none" /></x:fill>'
            '<x:fill><x:patternFill patternType="gray125" /></x:fill>'
            '</x:fills>'
            '<x:borders><x:border /></x:borders>'
            '<x:cellXfs>'
            '<x:xf fontId="0" fillId="0" borderId="0" />'
            '<x:xf fontId="1" fillId="0" borderId="0" />'
            '</x:cellXfs>'
            '</x:styleSheet>'
        )
        contents["xl/styles.xml"] = styles_corrigido.encode("utf-8")

        new_path = os.path.join(tmp, "planilha_fixed.xlsx")
        with zipfile.ZipFile(new_path, "w", zipfile.ZIP_DEFLATED) as z:
            for name, data in contents.items():
                z.writestr(name, data)

        return pd.read_excel(new_path, dtype=str)


def ler_depositos(path: str) -> list[dict]:
    """Registros para db.insert_depositos_brinks. ColunasFaltando se faltar coluna obrigatória."""
    df = ler_excel_seguro(path)
    df.columns = [c.strip() for c in df.columns]

    required = {
        "Data do Depósito", "Data de Inclusão",
        "Valor do Depósito", "Nr Serial do Equipamento", "Depositante",
    }
    missing = required - set(df.columns)
    if missing:
        raise ColunasFaltando(f"Faltando: {', '.join(missing)}")

    df["Valor do Depósito"] = (
        pd.to_numeric(df["Valor do Depósito"], errors="coerce").fillna(0.0)
    )
    mapa = carregar_mapa()
    registros = []
    for _, row in df.iterrows():
        serial = str(row["Nr Serial do Equipamento"]).strip()
        registros.append({
            "data_deposito": str(row["Data do Depósito"]).strip(),
            "data_inclusao": str(row["Data de Inclusão"]).strip(),
            "nr_serial":     serial,
            "loja":          loja_por_serial(serial, mapa),
            "valor":         float(row["Valor do Depósito"]),
            "depositante":   str(row.get("Depositante", "")).strip(),
            "nr_envelope":   str(row.get("Número do Envelope", "")).strip(),
            "sequencia":     str(row.get("Sequência Numérica", "")).strip(),
            "identificador": str(row.get("Identificador do Depósito", "")).strip(),
            "sigla_filial":  str(row.get("Sigla Filial", "")).strip(),
            "razao_social":  str(row.get("Razão Social Cliente", "")).strip(),
        })
    return registros
