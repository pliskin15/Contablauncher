"""
notas/regras_pendentes.py — Notas pendentes (sem interface): notas que estão na tabela de comparação
(Excel, colunas Num NF / Série NF / Data Emissão) e não estão na base (CSV ou Excel, NOTA / SERIE /
EMISSAO). Chave = número + série (sem zeros à esquerda) + data de emissão.

Usado pela tela nova (ui_qt/notas.py) e pela antiga (notas/pendentes.py).
"""
from pathlib import Path

import pandas as pd

COLUNAS = ["Chave NF-e", "Série NF", "Num NF", "Data Emissão", "Vlr Total NF", "Nome Emitente"]


def comparar_tabelas(path_base, path_comp, log=lambda m: None):
    """Retorna {resultado: DataFrame, total_base, total_comp, total_match, total_novos}."""
    log("Lendo tabela base...")
    if Path(path_base).suffix.lower() == ".csv":
        df_base = pd.read_csv(path_base, dtype=str, sep=None, engine="python")
    else:
        df_base = pd.read_excel(path_base, dtype=str)
    log(f"  → {len(df_base):,} registros carregados.")
    log("Lendo tabela de comparação...")
    df_comp = pd.read_excel(path_comp, dtype=str)
    log(f"  → {len(df_comp):,} registros carregados.")

    for col in ["NOTA", "SERIE", "EMISSAO"]:
        if col not in df_base.columns:
            raise ValueError(f"Coluna '{col}' não encontrada na tabela base.\nColunas: {list(df_base.columns)}")
    for col in ["Num NF", "Série NF", "Data Emissão"]:
        if col not in df_comp.columns:
            raise ValueError(f"Coluna '{col}' não encontrada na tabela comparar.\nColunas: {list(df_comp.columns)}")

    log("Normalizando chaves...")
    df_base["_NOTA"] = df_base["NOTA"].str.strip().str.lstrip("0")
    df_base["_SERIE"] = df_base["SERIE"].str.strip().str.lstrip("0")
    df_base["_EMISSAO"] = pd.to_datetime(df_base["EMISSAO"].str.strip(), dayfirst=True,
                                         errors="coerce").dt.strftime("%Y-%m-%d")
    df_comp["_NOTA"] = df_comp["Num NF"].str.strip().str.lstrip("0")
    df_comp["_SERIE"] = df_comp["Série NF"].str.strip().str.lstrip("0")
    df_comp["_EMISSAO"] = pd.to_datetime(df_comp["Data Emissão"].str.strip(), errors="coerce").dt.strftime("%Y-%m-%d")
    df_base["__chave__"] = df_base["_NOTA"] + "|" + df_base["_SERIE"] + "|" + df_base["_EMISSAO"]
    df_comp["__chave__"] = df_comp["_NOTA"] + "|" + df_comp["_SERIE"] + "|" + df_comp["_EMISSAO"]

    log("Comparando...")
    mask = ~df_comp["__chave__"].isin(set(df_base["__chave__"]))
    resultado = df_comp.loc[mask, COLUNAS].copy()
    r = {"resultado": resultado, "total_base": len(df_base), "total_comp": len(df_comp),
         "total_match": len(df_comp) - len(resultado), "total_novos": len(resultado)}
    log("")
    log("=" * 42)
    log(f"  Registros na base:          {r['total_base']:>8,}")
    log(f"  Registros na comparação:    {r['total_comp']:>8,}")
    log(f"  ✔ Match na base:            {r['total_match']:>8,}")
    log(f"  ✗ Apenas na 2ª tabela:      {r['total_novos']:>8,}")
    log("=" * 42)
    return r


def comparar(path_base, path_comp, callback_log, callback_done):
    """Assinatura da tela antiga (callbacks)."""
    try:
        r = comparar_tabelas(path_base, path_comp, callback_log)
        callback_done(r["resultado"], r["total_novos"])
    except Exception as e:
        callback_log(f"\n❌ ERRO: {e}")
        callback_done(None, -1)
