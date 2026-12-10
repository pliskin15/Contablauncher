"""
cofre/comum.py — peças do Cofre (Brinks e Prossegur) que não dependem de interface.

    carregar_mapa / loja_uf — codigos_cofres.json (lojas → UF, serial Brinks → loja, cofre Prossegur → lojas)
    ler_creditos            — Razão Modelo I: só as linhas "NOSSO DEPOSITO - LOJA.XX" (igual nas duas)
    ler_valor               — o que se digita nos valores do detalhe ("R$ 1.234,56", "1234.56"...)
    datas_mes, montar_grade — a grade lojas × datas do painel
    mensagem_importacao     — "✔ N novo(s) inserido(s) · M duplicata(s) ignorada(s)"

Usado pelas telas antigas (brinks/, prossegur/) e pela nova (ui_qt/cofre.py).
"""
from __future__ import annotations

import calendar
import json
import os
import re
import sys
from datetime import datetime

import pandas as pd

ARQUIVO_MAPA = "codigos_cofres.json"
MESES_PT = {
    1: "Janeiro", 2: "Fevereiro", 3: "Março", 4: "Abril",
    5: "Maio", 6: "Junho", 7: "Julho", 8: "Agosto",
    9: "Setembro", 10: "Outubro", 11: "Novembro", 12: "Dezembro",
}
STATUS = ("ok", "divergente", "sem_credito", "sem_deposito")
STATUS_LABEL = {
    "ok":           "✔  OK",
    "divergente":   "⚠  Divergente",
    "sem_credito":  "✘  Sem crédito",
    "sem_deposito": "?  Sem depósito",
}


class ColunasFaltando(ValueError):
    """A planilha não tem as colunas obrigatórias (a mensagem lista o que falta)."""


# ──────────────────────────────────────────────────────────────────────────── #
#  codigos_cofres.json                                                          #
# ──────────────────────────────────────────────────────────────────────────── #

def caminho_mapa() -> str:
    """Primeiro codigos_cofres.json encontrado: pasta do executável (e a de cima), pasta do módulo
    Contabilidade, diretório de trabalho — os mesmos lugares em que as telas antigas procuravam."""
    raiz = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    candidatos = []
    if getattr(sys, "frozen", False):
        exe = os.path.dirname(sys.executable)
        candidatos += [os.path.join(exe, ARQUIVO_MAPA), os.path.join(exe, "..", ARQUIVO_MAPA)]
    candidatos += [os.path.join(raiz, ARQUIVO_MAPA), os.path.join(os.getcwd(), ARQUIVO_MAPA)]
    for p in candidatos:
        if os.path.exists(p):
            return os.path.normpath(p)
    return os.path.normpath(candidatos[0])


def carregar_mapa() -> dict:
    caminho = caminho_mapa()          # reavalia em tempo de execução
    if os.path.exists(caminho):
        with open(caminho, encoding="utf-8") as f:
            return json.load(f)
    return {"brinks_map": {}, "prossegur_map": {}}


def loja_uf() -> dict[str, str]:
    try:
        return {str(e["loja"]): e["uf"] for e in carregar_mapa().get("lojas", [])}
    except Exception:
        return {}


# ──────────────────────────────────────────────────────────────────────────── #
#  Créditos (Razão Modelo I) — igual para Brinks e Prossegur                    #
# ──────────────────────────────────────────────────────────────────────────── #

# aceita "LOJA.57", "LOJA. 57", "LOJA 39" e "REF. NOSSO DEPOSITO LOJA 18" (o extrato varia espaço, ponto e traço)
_RE_LOJA = re.compile(r"NOSSO DEPOSITO\s*-?\s*LOJA\s*\.?\s*(\d+)", re.IGNORECASE)
# Razão novo, filial 04 (loja 54) a partir de out/2026: "REF.DEPOSITO LJ 54"
_RE_LOJA_LJ = re.compile(r"REF\.?\s*DEPOSITO\s+LJ\s*\.?\s*(\d+)", re.IGNORECASE)


def extrair_loja(historico: str) -> str | None:
    """Retorna '1', '12', etc., ou None se não bater o padrão."""
    m = _RE_LOJA.search(str(historico)) or _RE_LOJA_LJ.search(str(historico))
    if m:
        return str(int(m.group(1)))   # remove zero à esquerda → '1', '12'
    return None


_COLS_RAZAO_NOVO = {"Data Lancamento", "Historico", "Debito"}


def _eh_razao_novo(path: str) -> bool:
    """Razão Contábil novo (a partir de set/2026): cabeçalho na linha 1 com "Data Lancamento"."""
    topo = pd.read_excel(path, header=None, nrows=1, dtype=str)
    return _COLS_RAZAO_NOVO <= {str(c).strip() for c in topo.iloc[0].tolist()} if len(topo) else False


def _data_br(v) -> str | None:
    if isinstance(v, datetime) or hasattr(v, "strftime"):
        return v.strftime("%d/%m/%Y")
    m = re.match(r"\s*(\d{2}/\d{2}/\d{4})", str(v))
    return m.group(1) if m else None


def _ler_creditos_razao_novo(path: str) -> list[dict]:
    """Razão Contábil novo: 1 aba, cabeçalho na linha 1, blocos "Filial: NN" / "Codigo da Conta: ...".

    Brinks: a partir de out/2026 a filial 01 tem os depósitos duas vezes — no lote "BRINKS" (data do crédito
    no banco, loja como o banco informa; é o que bate com a conciliação manual de set/2026) e de novo num lote
    "AAAAMM" no formato antigo "LOJA.XX", com dias juntados (06/10 lançado em 08/10), lançamentos repetidos e
    lojas trocadas (ex.: "LOJA.44"). Por isso, em cada filial e mês em que existe o lote "BRINKS", só ele conta.
    As demais filiais (02, 04, 05, 06) e a Prosegur não têm lote "BRINKS" e entram inteiras."""
    df = pd.read_excel(path, header=0)
    df.columns = [str(c).strip() for c in df.columns]
    falta = _COLS_RAZAO_NOVO - set(df.columns)
    if falta:
        raise ColunasFaltando(f"Faltando: {', '.join(sorted(falta))}\n\nColunas detectadas:\n{', '.join(df.columns)}")

    def txt(row, col):
        v = row.get(col, "")
        if v is None or (isinstance(v, float) and pd.isna(v)):
            return ""
        if isinstance(v, float) and v.is_integer():   # célula numérica: 261001.0 → "261001"
            v = int(v)
        return str(v).strip()

    filial, linhas = "", []
    for _, row in df.iterrows():
        bruto = row["Data Lancamento"]
        if isinstance(bruto, str) and bruto.strip().startswith("Filial:"):
            filial = bruto.split(":", 1)[1].split("(")[0].strip()
            continue
        data = _data_br(bruto)
        loja = extrair_loja(row["Historico"])
        if not loja and txt(row, "Historico").upper() == "BRINKSPAY":
            loja = "?"          # crédito sem número de loja: resolvido pela filial logo abaixo
        if not data or not loja:
            continue
        debito = pd.to_numeric(row["Debito"], errors="coerce")
        linhas.append({
            "data":           data,
            "loja":           loja,
            "historico":      txt(row, "Historico"),
            "debito":         0.0 if pd.isna(debito) else float(debito),
            "sequencia":      txt(row, "Linha"),
            "lote":           txt(row, "Lote"),
            "voucher":        txt(row, "Documento"),
            "doc_nro":        txt(row, "Filial Origem"),
            "centro_custo":   filial,
            "conta_partida":  txt(row, "Contra Partida Masc"),
            "arquivo_origem": os.path.basename(path),
        })

    # "BRINKSPAY" sem loja (filial 04, loja 54, de 15/09/2026 em diante, lote FIN000): é da única loja da filial
    lojas_filial: dict[str, set] = {}
    for r in linhas:
        if r["loja"] != "?":
            lojas_filial.setdefault(r["centro_custo"], set()).add(r["loja"])
    for r in linhas:
        if r["loja"] == "?":
            unica = lojas_filial.get(r["centro_custo"], set())
            r["loja"] = next(iter(unica)) if len(unica) == 1 and r["debito"] > 0 else None
    linhas = [r for r in linhas if r["loja"]]

    com_lote_brinks = {(r["centro_custo"], r["data"][3:]) for r in linhas if r["lote"].upper() == "BRINKS"}
    return [r for r in linhas
            if (r["centro_custo"], r["data"][3:]) not in com_lote_brinks or r["lote"].upper() == "BRINKS"]


def ler_creditos(path: str) -> list[dict]:
    """Registros para o banco; [] se nenhuma linha "NOSSO DEPOSITO - LOJA.XX". ColunasFaltando se faltar coluna.
    Aceita o Razão Contábil novo (cabeçalho "Data Lancamento" na linha 1) e o Razão Modelo I antigo."""
    if _eh_razao_novo(path):
        return _ler_creditos_razao_novo(path)
    # Modelo I antigo: cabeçalho nas primeiras linhas de metadata;
    # a linha 4 (índice 3) contém os nomes das colunas reais.
    df = pd.read_excel(path, header=3, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]

    required = {"DATA", "HISTORICO", "DEBITO"}
    missing = required - set(df.columns)
    if missing:
        raise ColunasFaltando(f"Faltando: {', '.join(missing)}\n\n"
                              f"Colunas detectadas:\n{', '.join(df.columns)}")

    df["_loja"] = df["HISTORICO"].apply(extrair_loja)
    df = df[df["_loja"].notna()].copy()
    if df.empty:
        return []

    df["DEBITO"] = pd.to_numeric(df["DEBITO"], errors="coerce").fillna(0.0)
    registros = []
    for _, row in df.iterrows():
        registros.append({
            "data":            str(row["DATA"]).strip(),
            "loja":            row["_loja"],
            "historico":       str(row["HISTORICO"]).strip(),
            "debito":          float(row["DEBITO"]),
            "sequencia":       str(row.get("SEQUENCIA", row.get("SEQUENCI/", ""))).strip(),
            "lote":            str(row.get("LOTE", "")).strip(),
            "voucher":         str(row.get("VOUCHER", "")).strip(),
            "doc_nro":         str(row.get("DOC. NRO.", row.get("DOC.NRO.", ""))).strip(),
            "centro_custo":    str(row.get("CENTRO DE CUSTO", "")).strip(),
            "conta_partida":   str(row.get("CONTA PARTIDA", "")).strip(),
            "arquivo_origem":  os.path.basename(path),
        })
    return registros


def mensagem_importacao(inseridos: int, ignorados: int, nao_mapeados: int = 0) -> str:
    msg = f"✔  {inseridos} novo(s) inserido(s)"
    if ignorados:
        msg += f"   ·   {ignorados} duplicata(s) ignorada(s)"
    if nao_mapeados:
        msg += f"   ·   ⚠ {nao_mapeados} cofre(s) sem mapeamento"
    return msg


# ──────────────────────────────────────────────────────────────────────────── #
#  Detalhe: valores digitados                                                   #
# ──────────────────────────────────────────────────────────────────────────── #

def ler_valor(txt: str, anterior: float) -> float:
    """'R$ 1.234,56' → 1234.56; texto inválido mantém o valor anterior."""
    try:
        raw = str(txt).strip().replace("R$", "").strip()
        if "," in raw:
            raw = raw.replace(".", "").replace(",", ".")
        return float(raw)
    except ValueError:
        return anterior


def data_valida(txt: str) -> bool:
    try:
        datetime.strptime(txt.strip(), "%d/%m/%Y")
        return True
    except ValueError:
        return False


def iguais(a, b, tol=0.01) -> bool:
    return abs(float(a or 0) - float(b or 0)) <= tol


def fmt_dif(v: float) -> str:
    """Diferença no detalhe: 'Zerado' abaixo de 2 centavos; senão o valor absoluto."""
    if abs(v) < 0.02:
        return "Zerado"
    return f"R$ {abs(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


# ──────────────────────────────────────────────────────────────────────────── #
#  Grade do painel                                                              #
# ──────────────────────────────────────────────────────────────────────────── #

def datas_mes(mes: int, ano: int | None) -> list[str]:
    if ano is None:
        ano = datetime.now().year
    _, num_dias = calendar.monthrange(ano, mes)
    return [f"{d:02d}/{mes:02d}/{ano}" for d in range(1, num_dias + 1)]


def _data_ordem(s):
    try:
        return datetime.strptime(s, "%d/%m/%Y")
    except Exception:
        return datetime.max


def montar_grade(linhas: list[dict], datas_extras: list[str] | None, por_grupo: bool):
    """(datas, lojas, células). células[(data, loja)] = (linha, status do quadrinho).
    por_grupo (Prossegur): a linha ocupa todos os dias do grupo, cada um com o seu status."""
    datas_dados = {l["data_deposito"] for l in linhas if l["data_deposito"] != "—"}
    if datas_extras:
        datas_todas = sorted(datas_dados | set(datas_extras), key=_data_ordem)
    else:
        datas_todas = sorted(datas_dados, key=_data_ordem)
    lojas = sorted({l["loja"] for l in linhas}, key=lambda x: int(x) if str(x).isdigit() else x)
    celulas: dict[tuple[str, str], tuple[dict, str]] = {}
    for l in linhas:
        if por_grupo:
            for d in (l.get("datas_grupo") or [l["data_deposito"]]):
                celulas[(d, l["loja"])] = l
        else:
            celulas[(l["data_deposito"], l["loja"])] = l
    celulas = {k: (l, l.get("status_por_dia", {}).get(k[0], l["status"]) if por_grupo else l["status"])
               for k, l in celulas.items()}
    return datas_todas, lojas, celulas


def contar(linhas: list[dict]) -> dict[str, int]:
    return {"total": len(linhas), **{s: sum(1 for l in linhas if l["status"] == s) for s in STATUS}}
