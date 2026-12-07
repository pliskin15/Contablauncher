"""
core/calculos_memorando.py
Cálculos de vendas, recebimentos detalhados, saídas diversas
e devoluções a partir do DataFrame do memorando de caixa.
Sem dependências de UI.
"""

from __future__ import annotations

import re

import pandas as pd
from unidecode import unidecode

from core.helpers import preparar_dados


# ─────────────────────────────────────────────────────────────────────────────
# VENDAS
# ─────────────────────────────────────────────────────────────────────────────

def calcular_vendas(df: pd.DataFrame) -> tuple[dict, float, float, float]:
    """
    Calcula totais de venda por forma de pagamento.
    Retorna (resultados, total_cupom, total_nota, total_geral).
    """
    cupom = df[df["DESCRIÇÃO"].str.contains("CUPOM FISCAL", na=False)]
    nota  = df[df["DESCRIÇÃO"].str.contains("NOTA FISCAL",  na=False)]
    resultados: dict = {}

    # Dinheiro (com variantes: sucata e devolução de estoque)
    din_cupom_base = cupom[cupom["DESCRIÇÃO"].str.contains("DINHEIRO", na=False)]["SAÍDA"].sum()
    din_cupom_dev  = cupom[cupom["DESCRIÇÃO"].str.contains("DEVOLUCAO ACERTO DE ESTOQUE", na=False)]["SAÍDA"].sum()
    din_cupom_suc  = cupom[
        cupom["DESCRIÇÃO"].str.contains("SUCATA SMARTINS", na=False) |
        cupom["DESCRIÇÃO"].str.contains("SUCATA PMZ",      na=False)
    ]["SAÍDA"].sum()
    din_nota = nota[nota["DESCRIÇÃO"].str.contains("DINHEIRO", na=False)]["SAÍDA"].sum()
    total_cupom_din = din_cupom_base + din_cupom_dev + din_cupom_suc
    resultados["DINHEIRO"] = {
        "Cupom": float(total_cupom_din),
        "Nota":  float(din_nota),
        "Total": float(total_cupom_din + din_nota),
    }

    # Formas simples
    for forma in ["CARTAO CREDITO", "CARTAO DEBITO", "DEPOSITO", "DEVCAR"]:
        tc = cupom[cupom["DESCRIÇÃO"].str.contains(forma, na=False)]["SAÍDA"].sum()
        tn = nota [nota ["DESCRIÇÃO"].str.contains(forma, na=False)]["SAÍDA"].sum()
        resultados[forma] = {"Cupom": float(tc), "Nota": float(tn), "Total": float(tc + tn)}

    # PIX Maquineta
    tc = cupom[cupom["DESCRIÇÃO"].str.contains("PIX MAQUINETA", na=False)]["SAÍDA"].sum()
    tn = nota [nota ["DESCRIÇÃO"].str.contains("PIX MAQUINETA", na=False)]["SAÍDA"].sum()
    resultados["PIX MAQUINETA"] = {"Cupom": float(tc), "Nota": float(tn), "Total": float(tc + tn)}

    # PIX (exceto maquineta)
    tc = cupom[
        cupom["DESCRIÇÃO"].str.contains("PIX", na=False) &
        ~cupom["DESCRIÇÃO"].str.contains("MAQUINETA", na=False)
    ]["SAÍDA"].sum()
    tn = nota[
        nota["DESCRIÇÃO"].str.contains("PIX", na=False) &
        ~nota["DESCRIÇÃO"].str.contains("MAQUINETA", na=False)
    ]["SAÍDA"].sum()
    resultados["PIX"] = {"Cupom": float(tc), "Nota": float(tn), "Total": float(tc + tn)}

    # Cartão consolidado
    cartao_cupom = (
        resultados["CARTAO CREDITO"]["Cupom"] +
        resultados["CARTAO DEBITO"]["Cupom"] +
        resultados["DEVCAR"]["Cupom"]
    )
    cartao_nota = (
        resultados["CARTAO CREDITO"]["Nota"] +
        resultados["CARTAO DEBITO"]["Nota"] +
        resultados["DEVCAR"]["Nota"]
    )
    resultados["CARTÃO"] = {
        "Cupom": float(cartao_cupom),
        "Nota":  float(cartao_nota),
        "Total": float(cartao_cupom + cartao_nota),
    }

    total_cupom = float(cupom["SAÍDA"].sum())
    total_nota  = float(nota["SAÍDA"].sum())
    return resultados, total_cupom, total_nota, float(total_cupom + total_nota)


# ─────────────────────────────────────────────────────────────────────────────
# RECEBIMENTOS DETALHADOS
# ─────────────────────────────────────────────────────────────────────────────

def calcular_recebimentos_detalhados(df: pd.DataFrame) -> tuple[dict, float]:
    """
    Calcula antecipados, duplicatas, abatimento e depósito.
    Retorna (resultados, total_geral).
    """
    resultados: dict = {"ANTECIPADOS": {}, "DUPLICATAS": {}, "ABATIMENTO": 0.0, "DEPÓSITO": 0.0}

    df = df.copy()
    df["DESCRIÇÃO"] = (
        df["DESCRIÇÃO"]
        .astype(str)
        .map(unidecode)
        .str.upper()
        .str.strip()
        .apply(lambda x: re.sub(r"\s+", " ", x))
    )
    df["SAÍDA"] = pd.to_numeric(df.get("SAÍDA", 0.0), errors="coerce").fillna(0.0)

    antecipados = df[df["DESCRIÇÃO"].str.contains("RECEB. ANTECIP|ANTECIPADO", na=False)]
    resultados["ANTECIPADOS"]["DINHEIRO"]      = float(antecipados[antecipados["DESCRIÇÃO"].str.contains("DINHEIRO",    na=False)]["SAÍDA"].sum())
    resultados["ANTECIPADOS"]["DEPOSITO"]      = float(antecipados[antecipados["DESCRIÇÃO"].str.contains("DEPOSITO",    na=False)]["SAÍDA"].sum())
    resultados["ANTECIPADOS"]["CARTAO"]        = float(antecipados[antecipados["DESCRIÇÃO"].str.contains("CARTAO|DEVCAR", na=False)]["SAÍDA"].sum())
    resultados["ANTECIPADOS"]["PIX QRCODE"]    = float(antecipados[antecipados["DESCRIÇÃO"].str.contains("PIX QRCODE",  na=False)]["SAÍDA"].sum())
    resultados["ANTECIPADOS"]["PIX"]           = float(antecipados[
        antecipados["DESCRIÇÃO"].str.contains(r"\bPIX\b", regex=True, na=False) &
        ~antecipados["DESCRIÇÃO"].str.contains("MAQUINETA", na=False) &
        ~antecipados["DESCRIÇÃO"].str.contains("QRCODE",   na=False)
    ]["SAÍDA"].sum())
    resultados["ANTECIPADOS"]["PIX MAQUINETA"] = float(antecipados[antecipados["DESCRIÇÃO"].str.contains("PIX MAQUINETA", na=False)]["SAÍDA"].sum())

    duplicatas = df[df["DESCRIÇÃO"].str.contains("RECEB. DUP", na=False)]
    resultados["DUPLICATAS"]["DINHEIRO"]      = float(duplicatas[duplicatas["DESCRIÇÃO"].str.contains("DINHEIRO",     na=False)]["SAÍDA"].sum())
    resultados["DUPLICATAS"]["PIX"]           = float(duplicatas[
        duplicatas["DESCRIÇÃO"].str.contains(r"\bPIX\b", regex=True, na=False) &
        ~duplicatas["DESCRIÇÃO"].str.contains("MAQUINETA", na=False)
    ]["SAÍDA"].sum())
    resultados["DUPLICATAS"]["PIX MAQUINETA"] = float(duplicatas[duplicatas["DESCRIÇÃO"].str.contains("PIX MAQUINETA", na=False)]["SAÍDA"].sum())
    resultados["DUPLICATAS"]["CARTAO"]        = float(duplicatas[duplicatas["DESCRIÇÃO"].str.contains("CARTAO",        na=False)]["SAÍDA"].sum())

    resultados["ABATIMENTO"] = float(df[df["DESCRIÇÃO"].str.contains("RECEB. ABATIMENTO ANTECIPADO|ABATIMENTO", na=False)]["SAÍDA"].sum())
    resultados["DEPÓSITO"]   = float(df[df["DESCRIÇÃO"].str.contains("RECEBIMENTO EM DEPOSITO", na=False)]["SAÍDA"].sum())

    total = (
        sum(resultados["ANTECIPADOS"].values()) +
        sum(resultados["DUPLICATAS"].values()) +
        resultados["ABATIMENTO"] +
        resultados["DEPÓSITO"]
    )
    return resultados, float(total)


# ─────────────────────────────────────────────────────────────────────────────
# SAÍDAS DIVERSAS
# ─────────────────────────────────────────────────────────────────────────────

def calcular_saidas_diversas(df: pd.DataFrame) -> tuple[dict, float]:
    """
    Consolida saídas diversas: sucata, resgates, devoluções, SPM, reembolso, etc.
    Retorna (resultados, total_geral).
    """
    desc_raw   = df["DESCRIÇÃO"].astype(str)
    desc       = desc_raw.str.upper().str.strip()
    desc_noacc = desc_raw.map(unidecode).str.upper().str.strip()
    saida      = df["SAÍDA"]

    sucata_smartins      = saida[desc.str.contains("SUCATA SMARTINS",            na=False)].sum()
    sucata_pmz           = saida[desc.str.contains("SUCATA PMZ",                  na=False)].sum()
    total_sucata         = sucata_smartins + sucata_pmz
    resgate_vale         = saida[desc.str.contains("RESGATE DE VALE",             na=False)].sum()
    devol_comp_consumo   = saida[
        desc.str.contains("DEVOLUCAO DE COMPRA",           na=False) |
        desc.str.contains("DEVOLUCAO DE CONSUMO",          na=False) |
        desc.str.contains("DEVOLUCAO DE COMPRA / CONSUMO", na=False)
    ].sum()
    receb_spm_cartao     = saida[desc.str.contains("RECEBIMENTOS SPM CARTAO",    na=False)].sum()
    receb_spm_dh_pix     = saida[desc.str.contains("RECEBIMENTOS SPM DH/PIX",    na=False)].sum()
    reembolso_fin_manaus = saida[desc.str.contains("REEMBOLSO FINANCEIRO MANAUS", na=False)].sum()
    sucata_pgto_fin      = saida[desc.str.contains("SUCATA BATERIA-PGTO FINANCEIRO", na=False)].sum()
    devolucao_acerto     = saida[desc.str.contains("DEVOLUCAO ACERTO DE ESTOQUE", na=False)].sum()
    pneu_oleo_usado      = saida[
        desc.str.contains("VENDA DE PNEU/OLEO - USADO",   na=False) |
        desc.str.contains("VENDA DE PNEU/ÓLEO - USADO",   na=False) |
        desc_noacc.str.contains("VENDA DE PNEU/OLEO - USADO", na=False)
    ].sum()

    resultados = {
        "SUCATA BATERIA-PGTO FINANCEIRO": float(sucata_pgto_fin),
        "SUCATA SMARTINS":                float(sucata_smartins),
        "SUCATA PMZ":                     float(sucata_pmz),
        "TOTAL SUCATA":                   float(total_sucata),
        "RESGATE DE VALE":                float(resgate_vale),
        "DEVOLUÇÃO COMPRA/CONSUMO":       float(devol_comp_consumo),
        "RECEBIMENTOS SPM CARTAO":        float(receb_spm_cartao),
        "RECEBIMENTOS SPM DH/PIX":        float(receb_spm_dh_pix),
        "REEMBOLSO FINANCEIRO MANAUS":    float(reembolso_fin_manaus),
        "DEVOLUCAO ACERTO DE ESTOQUE":    float(devolucao_acerto),
        "VENDA DE PNEU/ÓLEO - USADO":    float(pneu_oleo_usado),
    }
    total = (
        resultados["TOTAL SUCATA"] +
        resultados["RESGATE DE VALE"] +
        resultados["DEVOLUÇÃO COMPRA/CONSUMO"] +
        resultados["RECEBIMENTOS SPM CARTAO"] +
        resultados["RECEBIMENTOS SPM DH/PIX"] +
        resultados["REEMBOLSO FINANCEIRO MANAUS"] +
        resultados["SUCATA BATERIA-PGTO FINANCEIRO"] +
        resultados["DEVOLUCAO ACERTO DE ESTOQUE"] +
        resultados["VENDA DE PNEU/ÓLEO - USADO"]
    )
    return resultados, float(total)


# ─────────────────────────────────────────────────────────────────────────────
# DEVOLUÇÕES E SUCATA (ENTRADAS)
# ─────────────────────────────────────────────────────────────────────────────

def calcular_devolucoes_e_sucata_entradas(df: pd.DataFrame) -> tuple[dict, float]:
    """
    Consolida devoluções, sucata, despesas e outros a partir das entradas do DataFrame.
    Mantém a ordem de apresentação definida.
    Retorna (resultados, total).
    """
    desc_raw   = df["DESCRIÇÃO"].astype(str)
    desc_up    = desc_raw.str.upper().str.strip().str.replace(r"\s+", " ", regex=True)
    desc_noacc = desc_raw.map(unidecode).str.upper().str.strip().str.replace(r"\s+", " ", regex=True)
    entrada    = df.get("ENTRADA", pd.Series(0.0, index=df.index)).fillna(0.0)
    saida      = df.get("SAÍDA",   pd.Series(0.0, index=df.index)).fillna(0.0)

    devolucoes: dict = {}
    devolucoes["DEVOLUCOES CARTAO CREDITO"]     = float(entrada[desc_up.str.contains("DEVOLUCOES CARTAO CREDITO",      na=False)].sum())
    devolucoes["DEVOLUCOES A VISTA"]            = float(entrada[desc_up.str.contains("DEVOLUCOES A VISTA",             na=False)].sum())
    devolucoes["DEVOLUCOES DO CLIENTE A VISTA"] = float(entrada[desc_up.str.contains("DEVOLUCOES DO CLIENTE A VISTA",  na=False)].sum())
    devolucoes["DEVOLUCOES DO CLIENTE CARTAO"]  = float(entrada[desc_up.str.contains("DEVOLUCOES DO CLIENTE CARTAO",   na=False)].sum())
    devolucoes["DEVOLUCAO ACERTO DE ESTOQUE"]   = float(entrada[desc_up.str.contains("DEVOLUCAO ACERTO DE ESTOQUE",    na=False)].sum())

    pad_portal = (
        desc_up.str.contains(r"\bDEV\.?\s*CARTAO\s*CRED\.?\s*CANC\s*PORTAL\b",    regex=True, na=False) |
        desc_noacc.str.contains(r"\bDEV\.?\s*CARTAO\s*CRED\.?\s*CANC\s*PORTAL\b", regex=True, na=False)
    )
    devolucoes["DEV CARTAO CRED CANC PORTAL"] = float((entrada + saida)[pad_portal].sum())

    sucata: dict = {}
    sucata["SUCATA DE BATERIA"] = float(entrada[desc_up.str.contains("SUCATA DE BATERIA", na=False)].sum())
    sucata["SUCATA OUTROS"]     = float(entrada[
        desc_up.str.contains("SUCATA", na=False) &
        ~desc_up.str.contains("SUCATA SMARTINS|SUCATA PMZ|SUCATA DE BATERIA", na=False)
    ].sum())

    despesas: dict = {}
    despesas["FRETE - DESPESA"] = float(entrada[desc_up.str.contains("FRETE - DESPESA",        na=False)].sum())
    despesas["DESPESAS"]        = float(entrada[desc_up.str.contains(r"\bDESPESAS\b", regex=True, na=False)].sum())

    outros: dict = {}
    outros["REEMBOLSO"]                  = float(entrada[desc_up.str.contains("REEMBOLSO",                    na=False)].sum())
    outros["PAGAMENTO FOLHA FUNCIONARIOS"] = float(entrada[desc_up.str.contains("PAGAMENTO FOLHA FUNCIONARIOS", na=False)].sum())
    outros["VALES"]                      = float(entrada[desc_up.str.contains("VALES",                        na=False)].sum())
    outros["REMESSA DINHEIRO FINAL"]     = float(entrada[desc_up.str.contains("REMESSA DINHEIRO FINAL",       na=False)].sum())
    outros["RECEB. ABATIMENTO ANTECIPADO"] = float(entrada[desc_up.str.contains("RECEB. ABATIMENTO ANTECIPADO", na=False)].sum())

    resultados: dict = {}
    resultados.update(devolucoes)
    resultados.update(sucata)
    resultados.update(despesas)
    resultados.update(outros)

    return resultados, float(sum(resultados.values()))


# ─────────────────────────────────────────────────────────────────────────────
# ACERTO DE ESTOQUE (só para alertar o auditor)
# ─────────────────────────────────────────────────────────────────────────────

def valores_acerto_estoque(df: pd.DataFrame) -> dict[str, float]:
    """
    Valores das linhas DEVOLUCAO ACERTO DE ESTOQUE e VENDA - ACERTO DE ESTOQUE.

    No memorando cada uma aparece duas vezes (uma como saída, outra como entrada,
    com o mesmo valor): vale o maior dos dois lados. Aceita o texto grudado de
    alguns PDFs ("DEVOLUCAOACERTODEESTOQUE").
    """
    chave   = df["DESCRIÇÃO"].astype(str).map(unidecode).str.upper().str.replace(r"[\s\-]+", "", regex=True)
    entrada = pd.to_numeric(df.get("ENTRADA", 0.0), errors="coerce").fillna(0.0)
    saida   = pd.to_numeric(df.get("SAÍDA",   0.0), errors="coerce").fillna(0.0)
    res: dict[str, float] = {}
    for nome, padrao in [("DEVOLUÇÃO", "DEVOLUCAOACERTODEESTOQUE"), ("VENDA", "VENDAACERTODEESTOQUE")]:
        m = chave.str.contains(padrao, regex=False, na=False)
        res[nome] = round(float(max(entrada[m].sum(), saida[m].sum())), 2)
    return res
