"""
cofre/brinks_regras.py — conciliação do Cofre Brinks (sem interface).

    conciliar   — depósitos × memorandos × créditos, agrupados pelo dia de crédito esperado (próximo dia útil),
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


def conciliar() -> list[dict]:
    depositos = db.get_resumo_depositos_brinks()
    creditos  = db.get_creditos_brinks()

    def _iguais(a, b, tol=0.01):
        return abs(float(a or 0) - float(b or 0)) <= tol

    # ── memorandos Supabase ────────────────────────────────────────────────
    mem_idx = _carregar_memorandos_para(depositos)

    # ── índice de créditos: (data_credito, loja) → total ──────────────────
    cred_idx: dict[tuple, float] = {}
    for c in creditos:
        key = (c["data"], c["loja"])
        cred_idx[key] = cred_idx.get(key, 0.0) + c["debito"]

    # ── índice de depósitos: (data_deposito DD/MM/YYYY, loja) → total ─────
    dep_idx: dict[tuple, float] = {}
    for d in depositos:
        loja_norm = str(int(str(d["loja"])))
        dt_corte  = _parse(d["data_corte"])
        data_fmt  = _fmt_date(dt_corte) if dt_corte else d["data_corte"]
        key = (data_fmt, loja_norm)
        dep_idx[key] = dep_idx.get(key, 0.0) + d["total"]

    # ── Grupo crédito: agrupa depósitos pelo dia de crédito esperado ───────
    grupo_idx: dict[tuple, dict] = {}
    for (data_dep_str, loja), total_dep in dep_idx.items():
        dt_dep = _parse(data_dep_str)
        if dt_dep is None:
            continue
        data_cred_str = _fmt_date(_credito_esperado(dt_dep))
        key_cred = (data_cred_str, loja)
        if key_cred not in grupo_idx:
            grupo_idx[key_cred] = {"datas_deposito": [], "total_deposito": 0.0}
        grupo_idx[key_cred]["datas_deposito"].append(data_dep_str)
        grupo_idx[key_cred]["total_deposito"] += total_dep

    linhas = []
    processados_cred: set = set()

    for (data_cred_str, loja), grupo in sorted(grupo_idx.items()):
        total_dep = grupo["total_deposito"]
        datas_dep = sorted(grupo["datas_deposito"], key=lambda s: _parse(s) or datetime.max)

        # ── Grupo 1: Depósito × Memorando (cada dia individualmente) ──────
        # Soma os memorandos de todos os dias do grupo
        total_memo = 0.0
        tem_memo   = False
        for data_dep_str in datas_dep:
            memo_val = mem_idx.get((loja, data_dep_str))
            if memo_val is not None:
                total_memo += float(memo_val or 0)
                tem_memo = True

        # ── Grupo 2: Depósito × Crédito (agrupado pela data de crédito) ───
        key_cred   = (data_cred_str, loja)
        total_cred = cred_idx.get(key_cred, 0.0)
        processados_cred.add(key_cred)

        # Diferenças individuais por grupo
        dif_dep_memo = total_dep - total_memo   # positivo = depósito maior
        dif_dep_cred = total_dep - total_cred   # positivo = depósito maior

        # ── Status: verde só se AMBOS os grupos batem ─────────────────────
        g1_ok = tem_memo and _iguais(total_dep, total_memo)
        g2_ok = total_cred > 0 and _iguais(total_dep, total_cred)

        if total_cred == 0.0 and not tem_memo:
            status = "sem_credito"
        elif total_cred == 0.0:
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

    # créditos sem depósito correspondente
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
