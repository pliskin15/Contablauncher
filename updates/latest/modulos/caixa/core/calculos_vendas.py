"""
core/calculos_vendas.py
Cálculo de dinheiro remetido a partir do Excel contábil (livro fiscal).
Sem dependências de UI.
"""

from __future__ import annotations

import pandas as pd

from core.helpers import to_number_safe


def _filial_do_cabecalho(df: pd.DataFrame) -> str:
    """Número da filial na linha 'FILIAL' do cabeçalho do Razão Modelo I ('' se não achar)."""
    for i in range(min(len(df), 10)):
        if str(df.iat[i, 0]).strip().upper() == "FILIAL" and df.shape[1] > 1:
            v = df.iat[i, 1]
            if pd.isna(v):
                return ""
            s = str(v).strip()
            return s[:-2] if s.endswith(".0") else s
    return ""


def ler_cabecalho_razao(caminho: str) -> dict:
    """Filial e saldo anterior do Razão (para a tela sugerir o fundo de troco antes do cálculo)."""
    df = pd.read_excel(caminho, header=None)
    texto = (
        df.apply(lambda s: " ".join("" if pd.isna(v) else str(v) for v in s), axis=1)
        .str.upper()
    )
    mask = texto.str.contains(r"\bTOTAL\s+ANTERIOR\b", regex=True, na=False)
    saldo = float(to_number_safe(df[2]).where(mask).sum()) if mask.any() else None
    return {"filial": _filial_do_cabecalho(df), "saldo_anterior": saldo}


def calcular_dinheiro_remetido(
    caminho: str,
    ini_str: str = "",
    fim_str: str = "",
    fundo_troco: float | None = None,
) -> tuple:
    """
    Lê o Excel contábil e calcula o dinheiro remetido por dia no período.

    O saldo anterior da conta 6 é o fundo de troco da loja mais o que sobrou sem
    remeter de dias anteriores. Essa sobra (saldo anterior − fundo_troco) também
    precisa ser remetida e entra no primeiro dia do período, de modo que o saldo
    final volte ao fundo. Sem fundo_troco informado, considera fundo = saldo
    anterior (sobra zero).

    Retorna:
        (por_dia, total_periodo, total_anterior_val, total_saldo_final_val,
         sucata_total, valor_lancado_dr, valor_ajustado, status_dr, linhas_dr,
         sobra_anterior, fundo_troco, filial)
    """
    df = pd.read_excel(caminho, header=None)
    filial = _filial_do_cabecalho(df)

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
    # ── 4b. Sobra do saldo anterior (acima do fundo de troco) ────────────────
    if fundo_troco is None or total_anterior_val is None:
        sobra_anterior = 0.0
    else:
        sobra_anterior = round(float(total_anterior_val) - float(fundo_troco), 2)
    if sobra_anterior != 0:
        if por_dia.empty:
            dia1 = data_ini.date() if data_ini is not None and pd.notna(data_ini) else None
            if dia1 is not None:
                por_dia = pd.DataFrame({"data": [dia1], "remetido": [sobra_anterior]})
        else:
            por_dia = por_dia.sort_values("data").reset_index(drop=True)
            por_dia.loc[0, "remetido"] = float(por_dia.loc[0, "remetido"]) + sobra_anterior

    total_periodo = (float(por_dia["remetido"].sum()) if not por_dia.empty else 0.0)
    if por_dia.empty:
        total_periodo += sobra_anterior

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
        sobra_anterior,
        fundo_troco,
        filial,
    )
