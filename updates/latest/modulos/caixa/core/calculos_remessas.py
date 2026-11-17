"""
core/calculos_remessas.py
Cálculo de remessas por forma de pagamento, comparando
entradas do memorando com saídas calculadas.
Sem dependências de UI.
"""

from __future__ import annotations

import pandas as pd
from unidecode import unidecode


def calcular_remessas(
    df: pd.DataFrame,
    resultados_vendas: dict,
    resultados_receb:  dict,
    resultados_saidas: dict,
) -> dict:
    """
    Cruza entradas do memorando com totais de vendas, recebimentos e saídas.
    Retorna dict com Remessa, Saídas e Diferença por forma de pagamento.
    """
    desc_raw   = df["DESCRIÇÃO"].astype(str)
    desc       = desc_raw.str.upper().str.strip()
    desc_noacc = desc_raw.map(unidecode).str.upper().str.strip()
    entrada    = df["ENTRADA"]

    resultados: dict = {}

    # ── PIX QR Code ──────────────────────────────────────────────────────────
    remessa_pix = entrada[
        desc.str.contains(r"REMESSA DE PIX", na=False) &
        ~desc.str.contains("MAQUINETA", na=False)
    ].sum()
    saida_pix = (
        resultados_vendas.get("PIX", {}).get("Total", 0.0) +
        resultados_receb.get("DUPLICATAS", {}).get("PIX", 0.0) +
        resultados_receb.get("ANTECIPADOS", {}).get("PIX QRCODE", 0.0)
    )
    resultados["PIX"] = {
        "Remessa":   float(remessa_pix),
        "Saídas":    float(saida_pix),
        "Diferença": float(remessa_pix - saida_pix),
    }

    # ── PIX Maquineta ─────────────────────────────────────────────────────────
    remessa_pixmaq = entrada[desc.str.contains("REMESSA DE PIX MAQUINETA", na=False)].sum()
    saida_pixmaq = (
        resultados_vendas.get("PIX MAQUINETA", {}).get("Total", 0.0) +
        resultados_receb.get("ANTECIPADOS", {}).get("PIX MAQUINETA", 0.0) +
        resultados_receb.get("DUPLICATAS", {}).get("PIX MAQUINETA", 0.0)
    )
    resultados["PIX MAQUINETA"] = {
        "Remessa":   float(remessa_pixmaq),
        "Saídas":    float(saida_pixmaq),
        "Diferença": float(remessa_pixmaq - saida_pixmaq),
    }

    # ── Cartão ────────────────────────────────────────────────────────────────
    remessa_cartao_base = entrada[
        desc.str.contains("REMESSA CARTAO",   na=False) |
        desc.str.contains("REMESSA GOOD CARD", na=False)
    ].sum()
    dev_credito  = entrada[desc.str.contains("DEVOLUCOES CARTAO CREDITO",     na=False)].sum()
    dev_cliente  = entrada[desc.str.contains("DEVOLUCOES DO CLIENTE CARTAO",  na=False)].sum()
    remessa_cartao = remessa_cartao_base + dev_credito + dev_cliente
    saida_cartao = (
        resultados_vendas.get("CARTÃO", {}).get("Total", 0.0) +
        resultados_receb.get("ANTECIPADOS", {}).get("CARTAO", 0.0) +
        resultados_receb.get("DUPLICATAS", {}).get("CARTAO", 0.0) +
        resultados_saidas.get("RECEBIMENTOS SPM CARTAO", 0.0)
    )
    resultados["CARTÃO"] = {
        "Remessa":   float(remessa_cartao),
        "Saídas":    float(saida_cartao),
        "Diferença": float(remessa_cartao - saida_cartao),
    }

    # ── Dinheiro ──────────────────────────────────────────────────────────────
    remessa_dinheiro = (
        entrada[desc.str.contains("REMESSA DE DINHEIRO",           na=False)].sum() +
        entrada[desc.str.contains("DEVOLUCOES A VISTA",            na=False)].sum() +
        entrada[desc.str.contains("DEVOLUCOES DO CLIENTE A VISTA", na=False)].sum() +
        entrada[desc.str.contains("DEVOLUCAO ACERTO DE ESTOQUE",   na=False)].sum() +
        entrada[desc.str.contains("SUCATA DE BATERIA",             na=False)].sum() +
        entrada[desc.str.contains("FRETE - DESPESA",               na=False)].sum() +
        entrada[desc.str.contains("DESPESAS",                      na=False)].sum() +
        entrada[desc.str.contains("REEMBOLSO FINANCEIRO MANAUS",   na=False)].sum() +
        entrada[desc.str.contains("REEMBOLSO",                     na=False)].sum() +
        entrada[desc.str.contains("PAGAMENTO FOLHA FUNCIONARIOS",  na=False)].sum() +
        entrada[desc.str.contains("VALES",                         na=False)].sum() +
        entrada[desc.str.contains("REMESSA DINHEIRO FINAL",        na=False)].sum() +
        entrada[desc.str.contains("RECEB. ABATIMENTO ANTECIPADO",  na=False)].sum()
    )
    saida_dinheiro = (
        resultados_vendas.get("DINHEIRO", {}).get("Total", 0.0) +
        resultados_receb.get("ANTECIPADOS", {}).get("DINHEIRO", 0.0) +
        resultados_receb.get("DUPLICATAS", {}).get("DINHEIRO", 0.0) +
        resultados_saidas.get("TOTAL SUCATA", 0.0) +
        resultados_saidas.get("RECEBIMENTOS SPM DH/PIX", 0.0) +
        resultados_saidas.get("REEMBOLSO FINANCEIRO MANAUS", 0.0) +
        resultados_saidas.get("SUCATA BATERIA-PGTO FINANCEIRO", 0.0) +
        resultados_saidas.get("DEVOLUCAO ACERTO DE ESTOQUE", 0.0) +
        float(resultados_receb.get("ABATIMENTO", 0.0)) +
        resultados_saidas.get("VENDA DE PNEU/ÓLEO - USADO", 0.0) +
        resultados_saidas.get("RESGATE DE VALE", 0.0)
    )
    resultados["DINHEIRO"] = {
        "Remessa":   float(remessa_dinheiro),
        "Saídas":    float(saida_dinheiro),
        "Diferença": float(remessa_dinheiro - saida_dinheiro),
    }

    # ── Depósito ──────────────────────────────────────────────────────────────
    remessa_deposito = entrada[desc.str.contains("REMESSA DE DEPOSITO", na=False)].sum()
    saida_deposito = (
        resultados_vendas.get("DEPOSITO", {}).get("Total", 0.0) +
        resultados_receb.get("ANTECIPADOS", {}).get("DEPOSITO", 0.0) +
        resultados_receb.get("DUPLICATAS", {}).get("DEPOSITO", 0.0) +
        resultados_receb.get("DEPÓSITO", 0.0)
    )
    resultados["DEPÓSITO"] = {
        "Remessa":   float(remessa_deposito),
        "Saídas":    float(saida_deposito),
        "Diferença": float(remessa_deposito - saida_deposito),
    }

    # ── Consolidado ───────────────────────────────────────────────────────────
    total_consolidado = (
        resultados["PIX MAQUINETA"]["Diferença"] +
        resultados["DEPÓSITO"]["Diferença"] +
        resultados["DINHEIRO"]["Diferença"]
    )
    resultados["CONSOLIDADO (PIX MAQ + DEPÓSITO + DINHEIRO)"] = {
        "Remessa": 0.0, "Saídas": 0.0, "Diferença": float(total_consolidado),
    }

    # ── Total Final ───────────────────────────────────────────────────────────
    total_final = sum(
        resultados.get(k, {}).get("Remessa", 0.0)
        for k in ("PIX", "PIX MAQUINETA", "CARTÃO", "DINHEIRO", "DEPÓSITO")
    )
    resultados["TOTAL FINAL REMESSAS"] = {
        "Remessa": float(total_final), "Saídas": 0.0, "Diferença": 0.0,
    }

    return resultados
