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


def extrair_loja(historico: str) -> str | None:
    """Retorna '1', '12', etc., ou None se não bater o padrão."""
    m = _RE_LOJA.search(str(historico))
    if m:
        return str(int(m.group(1)))   # remove zero à esquerda → '1', '12'
    return None


def ler_creditos(path: str) -> list[dict]:
    """Registros para o banco; [] se nenhuma linha "NOSSO DEPOSITO - LOJA.XX". ColunasFaltando se faltar coluna."""
    # A planilha tem cabeçalho nas primeiras linhas de metadata;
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
