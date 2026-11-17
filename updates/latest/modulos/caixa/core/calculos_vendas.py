"""
core/calculos_vendas.py
Cálculo de dinheiro remetido a partir do Excel contábil (livro fiscal).
Sem dependências de UI.
"""

from __future__ import annotations

import pandas as pd

from core.helpers import to_number_safe


def calcular_dinheiro_remetido(
    caminho: str,
    ini_str: str = "",
    fim_str: str = "",
) -> tuple:
    """
    Lê o Excel contábil e calcula o dinheiro remetido por dia no período.

    Retorna:
        (por_dia, total_periodo, total_anterior_val, total_saldo_final_val,
         sucata_total, valor_lancado_dr, valor_ajustado, status_dr, linhas_dr)
    """
    df = pd.read_excel(caminho, header=None)

    COL_DATA          = 0
    COL_HISTORICO     = 5
    COL_CONTA_PARTIDA = 7
    COL_DEBITO        = 8
    COL_CREDITO       = 9
    COL_E             = 2
    COL_G             = 6

    deb   = to_number_safe(df[COL_DEBITO])
    cred  = to_number_safe(df[COL_CREDITO])
    col_E = to_number_safe(df[COL_E])
    col_G = to_number_safe(df[COL_G])

    linha_texto = (
        df.apply(lambda s: " ".join("" if pd.isna(v) else str(v) for v in s), axis=1)
        .str.upper()
        .str.strip()
    )
    historico_col = df[COL_HISTORICO].astype(str).str.upper().str.strip()

    # ── 1. Captura rodapés ────────────────────────────────────────────────────
    mask_total_anterior = linha_texto.str.contains(r"\bTOTAL\s+ANTERIOR\b",      regex=True, na=False)
    mask_saldo_final    = linha_texto.str.contains(r"\bTOTAL\s+SALDO\s+FINAL\b", regex=True, na=False)
    eh_dev_total        = linha_texto.str.contains(r"\bDEV\.?\s*TOTAL\b",         regex=True, na=False)

    total_anterior_val    = float(col_E.where(mask_total_anterior).sum()) if mask_total_anterior.any() else None
    total_saldo_final_val = float(col_G.where(mask_saldo_final).sum())    if mask_saldo_final.any()    else None

    padrao_rodape = (
        r"(?:^\s)TOTAL\s+ANTERIOR\b"
        r"|(?:^\s)TOTAL\s+SALDO\s+FINAL\b"
        r"|(?:^\s)TOTAL\s+DEB\s*/\s*CRED\b"
        r"|^\s*TOTAL\s"
    )
    eh_rodape = linha_texto.str.contains(padrao_rodape, regex=True, na=False) & ~eh_dev_total

    # ── 2. Identifica linhas "DINHEIRO REMETIDO" ─────────────────────────────
    mask_dr = historico_col.str.contains(r"DINHEIRO\s+REMETIDO", regex=True, na=False)

    # ── 3. Exclui rodapés e linhas DR do cálculo ─────────────────────────────
    mask_valor = (deb.notna() & (deb != 0)) | (cred.notna() & (cred != 0))
    mask_valid = mask_valor & ~eh_rodape & ~mask_dr

    deb_calc  = deb.where(mask_valid, other=0.0).fillna(0.0)
    cred_calc = cred.where(mask_valid, other=0.0).fillna(0.0)

    # ── 4. Filtro de datas ────────────────────────────────────────────────────
    datas_raw = df[COL_DATA]
    datas = (
        pd.to_datetime(datas_raw, errors="coerce", dayfirst=True)
        if not pd.api.types.is_datetime64_any_dtype(datas_raw)
        else pd.to_datetime(datas_raw)
    )

    data_ini = pd.to_datetime(ini_str, dayfirst=True, errors="coerce") if ini_str else None
    data_fim = pd.to_datetime(fim_str, dayfirst=True, errors="coerce") if fim_str else None

    mask_data = datas.notna()
    if data_ini is not None:
        mask_data &= datas >= data_ini
    if data_fim is not None:
        mask_data &= datas <= data_fim

    deb_filtrado  = deb_calc.where(mask_data, other=0.0)
    cred_filtrado = cred_calc.where(mask_data, other=0.0)

    df_calc = pd.DataFrame({
        "data": datas.dt.date,
        "deb":  deb_filtrado,
        "cred": cred_filtrado,
    })
    df_calc = df_calc[
        df_calc["data"].notna() &
        ((df_calc["deb"] != 0) | (df_calc["cred"] != 0))
    ]

    por_dia = (
        df_calc
        .groupby("data")
        .apply(lambda x: float(x["deb"].sum() - x["cred"].sum()))
        .reset_index(name="remetido")
    )
    total_periodo = float(por_dia["remetido"].sum()) if not por_dia.empty else 0.0

    # ── 5. Sucata ─────────────────────────────────────────────────────────────
    mask_sucata  = historico_col.str.contains(r"SUCATA", regex=True, na=False) & ~eh_rodape
    sucata_deb   = deb.where(mask_sucata & mask_data, other=0.0).fillna(0.0)
    sucata_cred  = cred.where(mask_sucata & mask_data, other=0.0).fillna(0.0)
    sucata_total = float(sucata_deb.sum() - sucata_cred.sum())

    # ── 6. Captura linhas "DINHEIRO REMETIDO" no período ─────────────────────
    mask_dr_periodo = mask_dr & mask_data
    linhas_dr: list[dict] = []

    if mask_dr_periodo.any():
        for idx in df[mask_dr_periodo].index:
            row = df.loc[idx]
            linhas_dr.append({
                "data":          pd.to_datetime(datas[idx]).strftime("%d/%m/%Y") if pd.notna(datas[idx]) else "",
                "sequencia":     row[1],
                "lote":          row[2],
                "voucher":       row[3],
                "doc_nro":       row[4],
                "conta_partida": row[7],
                "debito":        float(deb[idx])  if pd.notna(deb[idx])  else 0.0,
                "credito":       float(cred[idx]) if pd.notna(cred[idx]) else 0.0,
            })

        valor_lancado_dr = sum(l["debito"] - l["credito"] for l in linhas_dr)
        # valor exato: compara em centavos (round só elimina ruído de ponto flutuante)
        if round(abs(valor_lancado_dr), 2) == round(abs(total_periodo), 2):
            status_dr      = "correto"
            valor_ajustado = None
        else:
            status_dr      = "divergente"
            valor_ajustado = total_periodo
    else:
        valor_lancado_dr = None
        valor_ajustado   = total_periodo
        status_dr        = "sem_lancamento"

    return (
        por_dia,
        total_periodo,
        total_anterior_val,
        total_saldo_final_val,
        sucata_total,
        valor_lancado_dr,
        valor_ajustado,
        status_dr,
        linhas_dr,
    )
