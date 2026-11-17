"""
energia_regras.py — Conciliação de Energia (sem interface): Razão × Relatório de NF (PDF) por filial.

    X = débitos do Razão Modelo I da filial
    Y = TOTAL FILIAL do relatório de NF em PDF
    Z = débitos com conta partida xx-1365
    resultado = X − Y − Z  (OK quando |resultado| < 0,02)

Usado pela tela nova (ui_qt/energia.py) e pela antiga (energia.py) — mesmas regras.
"""
import re
from collections import defaultdict

import pandas as pd

TOL_OK = 0.02           # |X − Y − Z| abaixo disto = filial OK
TOL_TOTAL = 0.05        # resultado geral considerado zerado no resumo


# ── parsing ─────────────────────────────────────────────────────
def parse_razao(path):
    """Retorna dois dicts: total_por_filial e z_por_filial (conta partida xx-1365).

    Suporta o formato Razão Modelo I (.xls/.xlsx) com uma sheet por filial.
    Cada sheet tem:
      - Linha com col0='FILIAL ', col1=número da filial
      - Linha de cabeçalho com col0='DATA'
      - Lançamentos abaixo do cabeçalho
    """
    engine = "xlrd" if str(path).lower().endswith(".xls") else None
    kwargs = {"engine": engine} if engine else {}

    xl = pd.ExcelFile(path, **kwargs)
    # ignora sheet de resumo
    sheet_names = [s for s in xl.sheet_names
                   if "RESUMO" not in s.upper()]

    total  = defaultdict(float)
    z_vals = defaultdict(float)

    for sheet in sheet_names:
        df_raw = xl.parse(sheet, header=None, dtype=str)

        current_filial = None
        in_data        = False
        idx_cp         = None
        idx_debito     = None

        for _, row in df_raw.iterrows():
            vals  = row.tolist()
            first = str(vals[0]).strip() if pd.notna(vals[0]) else ""

            # ── linha de identificação de filial ──
            if first.upper().startswith("FILIAL"):
                try:
                    current_filial = int(float(str(vals[1]).strip()))
                except (ValueError, TypeError, IndexError):
                    pass
                in_data = False
                continue

            # ── linha de cabeçalho da tabela ──
            if first.upper() == "DATA":
                col_names = [str(v).strip().lower() for v in vals]
                try:
                    idx_cp     = col_names.index("conta partida")
                    idx_debito = col_names.index("debito")
                    in_data    = True
                except ValueError:
                    in_data = False
                continue

            # ── linhas de total / rodapé — ignorar ──
            if "TOTAL" in first.upper():
                continue

            # ── linha de lançamento ──
            if in_data and current_filial is not None:
                try:
                    cp  = str(vals[idx_cp]).strip()
                    deb = float(str(vals[idx_debito]).replace(",", "."))
                except (ValueError, TypeError, IndexError):
                    continue

                total[current_filial] += deb
                if re.search(r"-\s*1365\s*$", cp):
                    z_vals[current_filial] += deb

    if not total:
        raise ValueError(
            "Nenhum lançamento encontrado no Razão. "
            "Verifique se o arquivo está no formato Razão Modelo I."
        )

    return dict(total), dict(z_vals)


def parse_pdf(path):
    """Extrai filial → total_filial do PDF, linha a linha.
    Filiais sem número explícito: 1ª ocorrência = 29, 2ª = 61."""
    filial_totals = {}
    UNNAMED_SEQUENCE = [29, 61]   # ordem de aparição no PDF
    unnamed_idx = 0

    import pdfplumber
    with pdfplumber.open(path) as pdf:
        full_text = "\n".join(p.extract_text() or "" for p in pdf.pages)

    HEADER_LINE   = re.compile(
        r"^(?:Emiss|Hora|Usu|Data Contabil|Filial|Data Documento|Pagina)",
        re.IGNORECASE)
    FILIAL_NUMBERED   = re.compile(r"^(\d+)\s+[A-ZÁÉÍÓÚ]")
    FILIAL_UNNUMBERED = re.compile(r"^[A-ZÁÉÍÓÚ].*:")   # endereço sem número na frente
    TOTAL_FILIAL      = re.compile(r"TOTAL FILIAL\s+([\d\.,]+)")

    current_filial = None

    for line in full_text.splitlines():
        line = line.strip()
        if not line or HEADER_LINE.match(line):
            continue

        # filial com número
        mf = FILIAL_NUMBERED.match(line)
        if mf:
            current_filial = int(mf.group(1))
            continue

        # filial sem número (endereço direto, ex.: "AV. XPTO : BAIRRO - CIDADE")
        if FILIAL_UNNUMBERED.match(line) and current_filial is None:
            if unnamed_idx < len(UNNAMED_SEQUENCE):
                current_filial = UNNAMED_SEQUENCE[unnamed_idx]
                unnamed_idx += 1
            continue

        # total filial
        mt = TOTAL_FILIAL.search(line)
        if mt and current_filial is not None:
            val_str = mt.group(1).replace(".", "").replace(",", ".")
            try:
                filial_totals[current_filial] = float(val_str)
            except ValueError:
                pass
            current_filial = None

    return filial_totals


# ── exportação Excel ────────────────────────────────────────────
def exportar_excel(rows, path):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "Conciliação Energia"

    # cores
    C_HDR_BG  = "2F3655"
    C_HDR_FG  = "FFFFFF"
    C_OK      = "C6EFCE"
    C_DIV     = "FFC7CE"
    C_SEMPDF  = "FFEB9C"
    C_SEMRAZ  = "EDEDED"
    C_TOTAL   = "D9E1F2"

    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = ["Filial", "X — Razão", "Y — PDF", "Z — Cta 1365", "X - Y - Z", "Status"]
    col_widths = [10, 18, 18, 18, 18, 16]

    # cabeçalho
    for col, (h, w) in enumerate(zip(headers, col_widths), 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font      = Font(bold=True, color=C_HDR_FG, name="Arial", size=10)
        cell.fill      = PatternFill("solid", fgColor=C_HDR_BG)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border    = border
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.row_dimensions[1].height = 22

    TAG_COLOR = {"ok": C_OK, "diverg": C_DIV, "sem_pdf": C_SEMPDF, "sem_raz": C_SEMRAZ}
    FMT_BRL   = '#,##0.00'

    for r_idx, r in enumerate(rows, 2):
        bg = TAG_COLOR.get(r["tag"], "FFFFFF")
        fill = PatternFill("solid", fgColor=bg)

        def cell(col, val, fmt=None, align="center"):
            c = ws.cell(row=r_idx, column=col, value=val)
            c.font      = Font(name="Arial", size=10)
            c.fill      = fill
            c.border    = border
            c.alignment = Alignment(horizontal=align)
            if fmt:
                c.number_format = fmt
            return c

        cell(1, r["filial"])
        cell(2, r["x_razao"],   FMT_BRL)
        cell(3, r["y_pdf"],     FMT_BRL)
        cell(4, r["z_1365"],    FMT_BRL)
        cell(5, r["resultado"], FMT_BRL)
        cell(6, r["status"])

    # linha de totais
    n = len(rows)
    tot_row = n + 2
    fill_tot = PatternFill("solid", fgColor=C_TOTAL)

    def tot_cell(col, val, fmt=None):
        c = ws.cell(row=tot_row, column=col, value=val)
        c.font      = Font(bold=True, name="Arial", size=10)
        c.fill      = fill_tot
        c.border    = border
        c.alignment = Alignment(horizontal="center")
        if fmt: c.number_format = fmt
        return c

    tot_cell(1, "TOTAL")
    for col_letter, col_idx in [("B", 2), ("C", 3), ("D", 4), ("E", 5)]:
        tot_cell(col_idx, f"=SUM({col_letter}2:{col_letter}{n+1})", FMT_BRL)
    tot_cell(6, "")

    # freeze e auto-filter
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:F{n+1}"

    wb.save(path)


# ── linhas da conciliação (antes dentro da tela Tk) ─────────────
def montar_linhas(razao_data: dict, pdf_data: dict, z_data: dict) -> list[dict]:
    """Uma linha por filial (Razão ∪ PDF), em ordem, com X, Y, Z, X−Y−Z e o status."""
    rows = []
    for f in sorted(set(razao_data) | set(pdf_data)):
        x = razao_data.get(f, 0.0)
        y = pdf_data.get(f, 0.0)
        z = z_data.get(f, 0.0)
        res = x - y - z
        if f not in pdf_data:
            status, tag = "Sem PDF", "sem_pdf"
        elif f not in razao_data:
            status, tag = "Sem Razão", "sem_raz"
        elif abs(res) < TOL_OK:
            status, tag = "OK ✓", "ok"
        else:
            status, tag = "Divergência", "diverg"
        rows.append({"filial": f, "x_razao": x, "y_pdf": y, "z_1365": z, "resultado": res,
                     "status": status, "tag": tag})
    return rows


def resumo(razao_data: dict, pdf_data: dict, z_data: dict, rows: list[dict]) -> dict:
    """Totais e contagens do resumo da tela."""
    tx, ty, tz = sum(razao_data.values()), sum(pdf_data.values()), sum(z_data.values())
    return {"x": tx, "y": ty, "z": tz, "resultado": tx - ty - tz,
            "ok": sum(1 for r in rows if r["tag"] == "ok"),
            "diverg": sum(1 for r in rows if r["tag"] == "diverg"),
            "sem_pdf": sum(1 for r in rows if r["tag"] == "sem_pdf"),
            "sem_raz": sum(1 for r in rows if r["tag"] == "sem_raz"),
            "filiais": len(rows)}


def conciliar_arquivos(p_razao: str, p_pdf: str) -> dict:
    razao_data, z_data = parse_razao(p_razao)
    pdf_data = parse_pdf(p_pdf)
    rows = montar_linhas(razao_data, pdf_data, z_data)
    return {"rows": rows, "resumo": resumo(razao_data, pdf_data, z_data, rows)}
