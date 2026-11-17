"""
core/exportacao.py
Exportação padronizada para Excel: mesmo cabeçalho, formatos de moeda/data, filtros,
largura de colunas e uma aba "Resumo" (quem gerou, quando, indicadores).
Sem dependências de UI.
"""

from __future__ import annotations

import re
from datetime import datetime

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

FMT_MOEDA = "#,##0.00"
FMT_DATA  = "DD/MM/YYYY"
FMT_PCT   = "0.0"
_COR_CAB  = "1F2A44"
_RE_MOEDA = re.compile(r"valor|saldo|total|r\$|cr[eé]dito|d[eé]bito|entrada|sa[ií]da", re.I)


def _nome_aba(nome: str, usados: set[str]) -> str:
    """Nome válido para o Excel (≤31 caracteres, sem \\ / * ? : [ ]) e sem repetição."""
    base = re.sub(r"[\\/*?:\[\]]", "-", str(nome)).strip()[:31] or "Dados"
    n, i = base, 2
    while n.lower() in usados:
        suf = f" ({i})"
        n, i = base[:31 - len(suf)] + suf, i + 1
    usados.add(n.lower())
    return n


def _formato(col: str, serie: pd.Series) -> str | None:
    if pd.api.types.is_datetime64_any_dtype(serie):
        return FMT_DATA
    if pd.api.types.is_float_dtype(serie) and _RE_MOEDA.search(str(col)):
        return FMT_MOEDA
    if pd.api.types.is_float_dtype(serie) and "%" in str(col):
        return FMT_PCT
    return None


def limpar_df(df: pd.DataFrame) -> pd.DataFrame:
    """Remove colunas internas (prefixo '_') antes de exportar."""
    return df.loc[:, [c for c in df.columns if not str(c).startswith("_")]].copy()


def exportar_excel(
    path: str,
    abas: dict[str, pd.DataFrame],
    resumo: dict[str, object] | None = None,
    titulo: str = "Prisma",
    usuario: str | None = None,
) -> None:
    """Grava `abas` em `path`. A primeira aba é sempre o "Resumo"."""
    usados: set[str] = set()
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        ws_res = w.book.create_sheet(_nome_aba("Resumo", usados), 0)
        linhas = [
            ("Relatório", titulo),
            ("Gerado em", datetime.now().strftime("%d/%m/%Y %H:%M")),
            ("Gerado por", usuario or "—"),
        ] + list((resumo or {}).items())
        for i, (k, v) in enumerate(linhas, start=1):
            ws_res.cell(i, 1, k).font = Font(bold=True)
            c = ws_res.cell(i, 2, v)
            if isinstance(v, float):
                c.number_format = FMT_MOEDA
            c.alignment = Alignment(horizontal="left")
        ws_res.column_dimensions["A"].width = 28
        ws_res.column_dimensions["B"].width = 40

        for nome, df in abas.items():
            df = limpar_df(df)
            aba = _nome_aba(nome, usados)
            df.to_excel(w, index=False, sheet_name=aba)
            ws = w.sheets[aba]
            for j, col in enumerate(df.columns, start=1):
                cab = ws.cell(1, j)
                cab.font = Font(bold=True, color="FFFFFF")
                cab.fill = PatternFill("solid", fgColor=_COR_CAB)
                cab.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                texto_max = max(
                    [len(str(col))] + [len(str(v)) for v in df[col].head(500) if v is not None]
                )
                ws.column_dimensions[get_column_letter(j)].width = min(max(texto_max + 2, 10), 50)
                fmt = _formato(col, df[col])
                if fmt:
                    for r in range(2, len(df) + 2):
                        ws.cell(r, j).number_format = fmt
            ws.freeze_panes = "A2"
            if len(df.columns):
                ws.auto_filter.ref = ws.dimensions
