"""
Cruzamento de Notas - Notas Geral x Notas Entrada
---------------------------------------------------
Identifica quais notas fiscais presentes em "Notas Geral" NAO foram
encontradas em "Notas Entrada", comparando por Numero + Serie + Data
de Emissao, e exporta o resultado em XLSX.

Antes da comparacao, Notas Geral passa por dois filtros:
    - CNPJ Emitente presente na planilha de referencia -> nota ignorada
    - CFOP fora da lista de CFOPs considerados -> nota ignorada

Chave de comparacao:
    Notas Geral            Notas Entrada
    ------------------     --------------
    Num NF          <->    Documento
    Serie NF         <->    Serie
    Data Emissao     <->    DT Emissao

Colunas exportadas (extraidas de Notas Geral, para as notas NAO encontradas):
    Num NF; Serie NF; Data Emissao; Chave NF-e; UF Emitente; Nat. Operacao;
    Nome Emitente
"""

import os
import re
import threading
import traceback
from datetime import datetime

import pandas as pd
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# ----------------------------------------------------------------------
# Configuracao / Tema
# ----------------------------------------------------------------------

APP_TITLE = "Cruzamento de Notas — Geral x Entrada"

COLOR_BG = "#1e1e2e"
COLOR_BG_PANEL = "#282838"
COLOR_BG_CARD = "#313145"
COLOR_FG = "#e4e4ef"
COLOR_FG_MUTED = "#9b9bb0"
COLOR_ACCENT = "#7c9eff"
COLOR_ACCENT_HOVER = "#6a8aef"
COLOR_OK = "#5fd68a"
COLOR_WARN = "#f2c14e"
COLOR_ERR = "#ef6b6b"
COLOR_BORDER = "#3d3d54"

FONT_FAMILY = "Segoe UI"

# Nomes das colunas esperadas em cada planilha de origem.
COL_GERAL_NUM = "Num NF"
COL_GERAL_SERIE = "Série NF"
COL_GERAL_DATA = "Data Emissão"
COL_GERAL_CHAVE = "Chave NF-e"
COL_GERAL_UF = "UF Emitente"
COL_GERAL_NAT_OP = "Nat. Operação"
COL_GERAL_CFOP = "CFOP"
COL_GERAL_CNPJ = "CNPJ Emitente"
COL_GERAL_NOME_EMIT = "Nome Emitente"

COL_ENTRADA_NUM = "Documento"
COL_ENTRADA_SERIE = "Serie"
COL_ENTRADA_DATA = "DT Emissao"

REQUIRED_GERAL_COLS = [
    COL_GERAL_NUM, COL_GERAL_SERIE, COL_GERAL_DATA, COL_GERAL_CHAVE,
    COL_GERAL_UF, COL_GERAL_NAT_OP, COL_GERAL_CFOP, COL_GERAL_CNPJ,
    COL_GERAL_NOME_EMIT,
]
REQUIRED_ENTRADA_COLS = [COL_ENTRADA_NUM, COL_ENTRADA_SERIE, COL_ENTRADA_DATA]

# Coluna, na planilha de referencia de CNPJs, que contem o CNPJ formatado
# (ex: "22.763.502/0017-74"). As demais colunas dessa planilha sao ignoradas -
# ela serve apenas como lista de CNPJs a excluir do cruzamento.
COL_CNPJ_REF = "CNPJ"

# CFOPs considerados no cruzamento. Notas de Notas Geral com CFOP fora desta
# lista sao completamente ignoradas: nao contam no total, nao sao comparadas
# com Notas Entrada e nunca aparecem no resultado exportado.
CFOPS_CONSIDERADOS = {
    "5102", "5108", "5403", "5405", "5551", "5655", "5656", "5922",
    "6102", "6108", "6110", "6403", "6656",
}

OUTPUT_COLS = [
    "Num NF", "Série NF", "Data Emissão", "Chave NF-e", "UF Emitente",
    "Nat. Operação", "Nome Emitente",
]


def _norm_cfop(series: pd.Series) -> pd.Series:
    """
    Normaliza CFOP para comparar com CFOPS_CONSIDERADOS: string, sem espacos,
    sem ".0" residual de leitura como float. CFOP nao leva zero a esquerda
    removido (e sempre um codigo de 4 digitos, ex: "5102").
    """
    s = series.fillna("").astype(str).str.strip()
    s = s.replace("nan", "")
    s = s.str.replace(r"\.0$", "", regex=True)
    return s


def _norm_cnpj(series: pd.Series) -> pd.Series:
    """
    Normaliza CNPJ para comparacao: mantem so digitos (remove pontos, barra,
    hifen e espacos). Funciona tanto para CNPJ ja formatado
    ("22.763.502/0017-74", como na planilha de referencia) quanto para CNPJ
    em numeros corridos ("22763502001774", como em Notas Geral).
    """
    s = series.fillna("").astype(str).str.strip()
    s = s.replace("nan", "")
    s = s.str.replace(r"\D", "", regex=True)
    return s


# ----------------------------------------------------------------------
# Normalizacao / logica de cruzamento
# ----------------------------------------------------------------------

def _norm_num(series: pd.Series) -> pd.Series:
    """Normaliza numero de nota: remove decimais/zeros a esquerda, mantem so digitos."""
    # fillna("") antes do astype(str) - ver comentario equivalente em _norm_serie.
    s = series.fillna("").astype(str).str.strip()
    # Remove ".0" que aparece quando a coluna veio como float (ex: 12345.0)
    s = s.str.replace(r"\.0$", "", regex=True)
    # Mantem apenas digitos (remove pontos de milhar, espacos, etc.)
    s = s.str.replace(r"\D", "", regex=True)
    # Remove zeros a esquerda para comparar numericamente (mas preserva "0" puro)
    s = s.str.lstrip("0")
    s = s.replace("", "0")
    return s


def _norm_serie(series: pd.Series) -> pd.Series:
    """Normaliza serie: string, sem espacos, sem zeros a esquerda, maiusculo."""
    # fillna("") ANTES do astype(str): Series.astype(str) em pandas nao converte
    # NaN para string vazia, e sim para o texto literal "nan" (ou preserva o
    # float NaN em certos casos), o que quebra qualquer .isdigit()/.strip()
    # subsequente em celulas vazias (comum na coluna Serie de relatorios de ERP).
    s = series.fillna("").astype(str).str.strip().str.upper()
    s = s.replace("NAN", "")
    s = s.str.replace(r"\.0$", "", regex=True)
    # Serie pode ser alfanumerica (ex: "1", "01", "U", "SU"). So tira zeros
    # a esquerda quando for puramente numerica.
    def strip_leading_zeros(v: str) -> str:
        if v.isdigit():
            v2 = v.lstrip("0")
            return v2 if v2 != "" else "0"
        return v
    return s.map(strip_leading_zeros)


def _norm_data(series: pd.Series) -> pd.Series:
    """
    Normaliza data de emissao para AAAA-MM-DD (string), independente de vir como:
    - datetime/Timestamp do pandas (quando a planilha ja tem a celula formatada como data)
    - texto 'DD/MM/AAAA' ou 'DD/MM/AAAA HH:MM:SS'  (formato brasileiro)
    - texto 'AAAA-MM-DD' ou 'AAAA-MM-DDTHH:MM:SS'  (formato ISO)
    Datas invalidas viram pd.NaT -> string vazia (nunca vao "casar" por engano).

    Importante: strings ISO (AAAA-MM-DD...) sao interpretadas SEM dayfirst e
    strings no formato brasileiro (DD/MM/AAAA ou similar) SAO interpretadas
    COM dayfirst. Misturar os dois modos numa unica chamada a pd.to_datetime
    causa inversao silenciosa de dia/mes em datas ja em formato ISO.
    """
    # fillna("") antes do astype(str) - ver comentario equivalente em _norm_serie.
    s = series.fillna("").astype(str).str.strip()
    is_iso = s.str.match(r"^\d{4}-\d{2}-\d{2}")

    # Conversao elemento a elemento (nao em lote): pd.to_datetime aplicado a uma
    # Series inteira com formatos mistos (ex: 'DD/MM/AAAA' e 'DD/MM/AAAA HH:MM:SS'
    # juntos) pode devolver NaT em linhas validas devido a inferencia de formato
    # em lote do pandas. Elemento a elemento e mais lento, mas sempre correto.
    def _parse_one(value: str, iso: bool):
        return pd.to_datetime(value, errors="coerce", dayfirst=not iso)

    parsed = [
        _parse_one(value, iso)
        for value, iso in zip(s.tolist(), is_iso.tolist())
    ]
    # dtype="datetime64[ns]" explicito: uma lista vazia (planilha sem linhas)
    # cria por padrao uma Series dtype=object, que nao possui o acessor .dt.
    result = pd.Series(parsed, index=s.index, dtype="datetime64[ns]")

    return result.dt.strftime("%Y-%m-%d").fillna("")


def build_key(df: pd.DataFrame, col_num: str, col_serie: str, col_data: str) -> pd.Series:
    num = _norm_num(df[col_num])
    serie = _norm_serie(df[col_serie])
    data = _norm_data(df[col_data])
    return num + "|" + serie + "|" + data


def validate_columns(df: pd.DataFrame, required: list, label: str):
    missing = [c for c in required if c not in df.columns]
    if missing:
        found = ", ".join(df.columns.astype(str))
        raise ValueError(
            f"A planilha '{label}' nao contem as colunas esperadas: {', '.join(missing)}.\n\n"
            f"Colunas encontradas no arquivo: {found}"
        )


def _find_header_row(path: str, sheet_name, required_cols: list, max_scan_rows: int = 20) -> int:
    """
    Varre as primeiras `max_scan_rows` linhas da planilha (sem cabecalho fixo)
    e retorna o indice (0-based) da linha que contem mais colunas esperadas.
    Cobre o caso comum de relatorios com titulo/linha em branco antes do
    cabecalho real (ex: uma celula "SD1" na linha 1, cabecalho so na linha 3).

    Levanta ValueError se nenhuma linha varrida contiver ao menos uma coluna
    esperada, para nao mascarar um arquivo genuinamente sem essas colunas.
    """
    raw = pd.read_excel(path, sheet_name=sheet_name, header=None, nrows=max_scan_rows, dtype=str)

    best_row = 0
    best_hits = -1
    required_lower = {c.strip().lower() for c in required_cols}

    for row_idx in range(len(raw)):
        row_values = [str(v).strip().lower() for v in raw.iloc[row_idx].tolist() if pd.notna(v)]
        hits = sum(1 for v in row_values if v in required_lower)
        if hits > best_hits:
            best_hits = hits
            best_row = row_idx

    if best_hits <= 0:
        raise ValueError(
            f"Nao foi possivel localizar a linha de cabecalho nas primeiras "
            f"{max_scan_rows} linhas da planilha. Verifique se as colunas "
            f"esperadas ({', '.join(required_cols)}) realmente existem no arquivo."
        )

    return best_row


def carregar_cnpjs_referencia(path: str, sheet_name=0) -> set:
    """
    Le uma planilha de referencia de CNPJs a excluir do cruzamento. O formato
    esperado (visto em arquivos reais de origem) e um relatorio com VARIOS
    blocos empilhados na mesma aba, cada um com seu proprio cabecalho de
    colunas (ex: "LOJA | <titulo do bloco> | UF | CNPJ") repetido ao longo do
    arquivo, sem cabecalho fixo na linha 1.

    Estrategia: varre a planilha inteira sem cabecalho fixo e coleta toda
    celula cujo TEXTO bate no formato de CNPJ (14 digitos numericos apos
    normalizar), ignorando cabecalhos e celulas vazias — simples e robusto
    a blocos repetidos, sem depender de posicao fixa de linha/coluna.
    """
    raw = pd.read_excel(path, sheet_name=sheet_name, header=None, dtype=str)

    cnpjs = set()
    for value in raw.values.flatten():
        if pd.isna(value):
            continue
        text = str(value).strip()
        if not text or text.upper() == COL_CNPJ_REF.upper():
            continue
        digits = re.sub(r"\D", "", text)
        if len(digits) == 14:
            cnpjs.add(digits)

    if not cnpjs:
        raise ValueError(
            f"Nao foi encontrado nenhum CNPJ valido (14 digitos) na planilha de "
            f"referencia. Verifique se o arquivo esta correto."
        )

    return cnpjs


def _read_sheet_smart(path: str, sheet_name, required_cols: list) -> pd.DataFrame:
    """
    Le a planilha detectando automaticamente em qual linha esta o cabecalho
    real (cobrindo titulos/linhas em branco no topo do arquivo, comuns em
    exportacoes de ERP como o Protheus).
    """
    header_row = _find_header_row(path, sheet_name, required_cols)
    df = pd.read_excel(path, sheet_name=sheet_name, header=header_row, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def cruzar_notas(path_geral: str, sheet_geral: str, path_entrada: str, sheet_entrada: str,
                  path_cnpj_ref: str, sheet_cnpj_ref=0):
    """
    Le as duas planilhas, cruza por chave (Num+Serie+Data) e retorna:
        df_resultado: DataFrame pronto para exportar (notas do Geral ausentes no Entrada)
        stats: dict com contagens para exibir ao usuario

    path_cnpj_ref: planilha de referencia com os CNPJs a IGNORAR no cruzamento.
    Notas de Notas Geral cujo CNPJ Emitente esteja nessa lista sao descartadas
    completamente, antes de qualquer outra etapa (CFOP, comparacao, etc).
    """
    df_geral = _read_sheet_smart(path_geral, sheet_geral, REQUIRED_GERAL_COLS)
    df_entrada = _read_sheet_smart(path_entrada, sheet_entrada, REQUIRED_ENTRADA_COLS)
    cnpjs_ignorados = carregar_cnpjs_referencia(path_cnpj_ref, sheet_cnpj_ref)

    validate_columns(df_geral, REQUIRED_GERAL_COLS, "Notas Geral")
    validate_columns(df_entrada, REQUIRED_ENTRADA_COLS, "Notas Entrada")

    total_geral_linhas_bruto = len(df_geral)

    # Filtra Notas Geral pelos CNPJs de referencia: notas cujo CNPJ Emitente
    # esteja na lista de referencia sao ignoradas completamente (nao contam
    # nas estatisticas, nao entram na comparacao, nunca aparecem no resultado).
    df_geral["_cnpj_norm"] = _norm_cnpj(df_geral[COL_GERAL_CNPJ])
    df_geral = df_geral[~df_geral["_cnpj_norm"].isin(cnpjs_ignorados)].copy()
    descartadas_cnpj = total_geral_linhas_bruto - len(df_geral)

    # Filtra Notas Geral pelos CFOPs considerados no cruzamento. Notas com CFOP
    # fora da lista sao descartadas completamente: nao contam nas estatisticas,
    # nao entram na comparacao e nunca aparecem no resultado exportado.
    df_geral["_cfop_norm"] = _norm_cfop(df_geral[COL_GERAL_CFOP])
    df_geral = df_geral[df_geral["_cfop_norm"].isin(CFOPS_CONSIDERADOS)].copy()
    descartadas_cfop = (total_geral_linhas_bruto - descartadas_cnpj) - len(df_geral)

    df_geral["_chave"] = build_key(df_geral, COL_GERAL_NUM, COL_GERAL_SERIE, COL_GERAL_DATA)
    df_entrada["_chave"] = build_key(df_entrada, COL_ENTRADA_NUM, COL_ENTRADA_SERIE, COL_ENTRADA_DATA)

    chaves_entrada = set(df_entrada["_chave"])

    # Deduplica Notas Geral por chave (Num NF + Série NF + Data Emissão) antes
    # de comparar: a planilha pode ter varias linhas para a mesma nota (ex:
    # um item por linha), mas cada nota deve ser contada e listada uma unica vez.
    df_geral_unico = df_geral.drop_duplicates(subset="_chave", keep="first")

    # Notas Entrada tambem pode ter linhas repetidas para a mesma nota. Isso ja
    # nao afeta a comparacao (chaves_entrada e um set), mas contamos as notas
    # unicas aqui para que a estatistica exibida seja coerente com a do Geral.
    total_entrada_unico = len(chaves_entrada)

    nao_encontradas = df_geral_unico[~df_geral_unico["_chave"].isin(chaves_entrada)]

    df_resultado = pd.DataFrame({
        "Num NF": df_geral.loc[nao_encontradas.index, COL_GERAL_NUM],
        "Série NF": df_geral.loc[nao_encontradas.index, COL_GERAL_SERIE],
        "Data Emissão": df_geral.loc[nao_encontradas.index, COL_GERAL_DATA],
        "Chave NF-e": df_geral.loc[nao_encontradas.index, COL_GERAL_CHAVE],
        "UF Emitente": df_geral.loc[nao_encontradas.index, COL_GERAL_UF],
        "Nat. Operação": df_geral.loc[nao_encontradas.index, COL_GERAL_NAT_OP],
        "Nome Emitente": df_geral.loc[nao_encontradas.index, COL_GERAL_NOME_EMIT],
    }).reset_index(drop=True)

    stats = {
        "total_geral": len(df_geral_unico),
        "total_geral_linhas": len(df_geral),
        "total_geral_linhas_bruto": total_geral_linhas_bruto,
        "descartadas_cfop": descartadas_cfop,
        "descartadas_cnpj": descartadas_cnpj,
        "total_entrada": total_entrada_unico,
        "total_entrada_linhas": len(df_entrada),
        "nao_encontradas": len(df_resultado),
        "encontradas": len(df_geral_unico) - len(df_resultado),
    }

    return df_resultado, stats


def exportar_xlsx(df_resultado: pd.DataFrame, output_path: str):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "Notas Nao Encontradas"

    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    body_font = Font(name="Arial", size=10)
    center = Alignment(horizontal="center", vertical="center")
    left = Alignment(horizontal="left", vertical="center")

    for col_idx, col_name in enumerate(OUTPUT_COLS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center

    for row_idx, row in enumerate(df_resultado.itertuples(index=False), start=2):
        for col_idx, value in enumerate(row, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = body_font
            cell.alignment = center if col_idx in (1, 2, 3, 5) else left

    widths = [14, 12, 16, 46, 12, 28, 42]
    for col_idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(OUTPUT_COLS))}{len(df_resultado) + 1}"

    wb.save(output_path)


# ----------------------------------------------------------------------
# Interface Tkinter
# ----------------------------------------------------------------------

class FilePickerRow(ttk.Frame):
    """Linha com label, campo de caminho (readonly) e botao Selecionar."""

    def __init__(self, parent, label_text, on_change=None, **kwargs):
        super().__init__(parent, style="Card.TFrame", **kwargs)
        self.on_change = on_change
        self.path_var = tk.StringVar(value="")
        self.sheet_var = tk.StringVar(value="")
        self._sheet_names = []

        self.columnconfigure(1, weight=1)

        title = ttk.Label(self, text=label_text, style="CardTitle.TLabel")
        title.grid(row=0, column=0, columnspan=3, sticky="w", padx=14, pady=(12, 4))

        self.path_entry = ttk.Entry(self, textvariable=self.path_var, state="readonly")
        self.path_entry.grid(row=1, column=0, columnspan=2, sticky="ew", padx=(14, 8), pady=(0, 8))

        btn = ttk.Button(self, text="Selecionar arquivo...", style="Accent.TButton",
                          command=self._pick_file)
        btn.grid(row=1, column=2, sticky="e", padx=(0, 14), pady=(0, 8))

        sheet_label = ttk.Label(self, text="Aba:", style="CardMuted.TLabel")
        sheet_label.grid(row=2, column=0, sticky="w", padx=(14, 4), pady=(0, 12))

        self.sheet_combo = ttk.Combobox(self, textvariable=self.sheet_var, state="disabled",
                                         values=[])
        self.sheet_combo.grid(row=2, column=1, columnspan=2, sticky="ew", padx=(0, 14), pady=(0, 12))
        self.sheet_combo.bind("<<ComboboxSelected>>", lambda e: self._notify())

    def _pick_file(self):
        path = filedialog.askopenfilename(
            title="Selecione a planilha",
            filetypes=[("Arquivos Excel", "*.xlsx *.xlsm"), ("Todos os arquivos", "*.*")],
        )
        if not path:
            return
        self.path_var.set(path)
        try:
            xls = pd.ExcelFile(path)
            self._sheet_names = xls.sheet_names
            self.sheet_combo["values"] = self._sheet_names
            self.sheet_combo["state"] = "readonly"
            self.sheet_var.set(self._sheet_names[0])
        except Exception as e:
            messagebox.showerror("Erro ao abrir arquivo", f"Nao foi possivel ler o arquivo:\n\n{e}")
            self.path_var.set("")
            self.sheet_combo["values"] = []
            self.sheet_combo["state"] = "disabled"
            self.sheet_var.set("")
        self._notify()

    def _notify(self):
        if self.on_change:
            self.on_change()

    def get_path(self):
        return self.path_var.get().strip()

    def get_sheet(self):
        return self.sheet_var.get().strip()

    def is_ready(self):
        return bool(self.get_path()) and bool(self.get_sheet())


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("760x640")
        self.minsize(680, 580)
        self.configure(bg=COLOR_BG)

        self._build_style()
        self._build_layout()
        self._df_resultado = None
        self._stats = None

    # ------------------------------------------------------------------
    def _build_style(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure(".", background=COLOR_BG, foreground=COLOR_FG,
                         font=(FONT_FAMILY, 10))

        style.configure("TFrame", background=COLOR_BG)
        style.configure("Card.TFrame", background=COLOR_BG_CARD)
        style.configure("Panel.TFrame", background=COLOR_BG_PANEL)

        style.configure("Header.TLabel", background=COLOR_BG, foreground=COLOR_FG,
                         font=(FONT_FAMILY, 17, "bold"))
        style.configure("SubHeader.TLabel", background=COLOR_BG, foreground=COLOR_FG_MUTED,
                         font=(FONT_FAMILY, 10))
        style.configure("CardTitle.TLabel", background=COLOR_BG_CARD, foreground=COLOR_FG,
                         font=(FONT_FAMILY, 11, "bold"))
        style.configure("CardMuted.TLabel", background=COLOR_BG_CARD, foreground=COLOR_FG_MUTED,
                         font=(FONT_FAMILY, 9))
        style.configure("Status.TLabel", background=COLOR_BG, foreground=COLOR_FG_MUTED,
                         font=(FONT_FAMILY, 9))
        style.configure("StatOk.TLabel", background=COLOR_BG_PANEL, foreground=COLOR_OK,
                         font=(FONT_FAMILY, 20, "bold"))
        style.configure("StatWarn.TLabel", background=COLOR_BG_PANEL, foreground=COLOR_WARN,
                         font=(FONT_FAMILY, 20, "bold"))
        style.configure("StatLabel.TLabel", background=COLOR_BG_PANEL, foreground=COLOR_FG_MUTED,
                         font=(FONT_FAMILY, 9))

        style.configure("TEntry", fieldbackground=COLOR_BG_PANEL, foreground=COLOR_FG,
                         insertcolor=COLOR_FG, bordercolor=COLOR_BORDER, lightcolor=COLOR_BORDER,
                         darkcolor=COLOR_BORDER)
        style.map("TEntry", fieldbackground=[("readonly", COLOR_BG_PANEL)])

        style.configure("TCombobox", fieldbackground=COLOR_BG_PANEL, background=COLOR_BG_PANEL,
                         foreground=COLOR_FG, arrowcolor=COLOR_FG)
        style.map("TCombobox", fieldbackground=[("readonly", COLOR_BG_PANEL)],
                  foreground=[("readonly", COLOR_FG)])

        style.configure("Accent.TButton", background=COLOR_ACCENT, foreground="#101018",
                         font=(FONT_FAMILY, 10, "bold"), padding=(12, 7), borderwidth=0)
        style.map("Accent.TButton", background=[("active", COLOR_ACCENT_HOVER),
                                                  ("disabled", "#4a4a5e")],
                  foreground=[("disabled", "#8a8a9a")])

        style.configure("Big.Accent.TButton", background=COLOR_ACCENT, foreground="#101018",
                         font=(FONT_FAMILY, 12, "bold"), padding=(16, 12), borderwidth=0)
        style.map("Big.Accent.TButton", background=[("active", COLOR_ACCENT_HOVER),
                                                      ("disabled", "#4a4a5e")],
                  foreground=[("disabled", "#8a8a9a")])

        style.configure("Secondary.TButton", background=COLOR_BG_CARD, foreground=COLOR_FG,
                         font=(FONT_FAMILY, 10), padding=(12, 7), borderwidth=1)
        style.map("Secondary.TButton", background=[("active", COLOR_BORDER),
                                                     ("disabled", COLOR_BG_CARD)])

        style.configure("Horizontal.TProgressbar", background=COLOR_ACCENT,
                         troughcolor=COLOR_BG_PANEL, bordercolor=COLOR_BG_PANEL,
                         lightcolor=COLOR_ACCENT, darkcolor=COLOR_ACCENT)

    # ------------------------------------------------------------------
    def _build_layout(self):
        outer = ttk.Frame(self, style="TFrame")
        outer.pack(fill="both", expand=True, padx=22, pady=18)

        header = ttk.Label(outer, text="Cruzamento de Notas", style="Header.TLabel")
        header.pack(anchor="w")
        sub = ttk.Label(
            outer,
            text="Compara Notas Geral x Notas Entrada por Num NF + Série + Data Emissão "
                 "e lista o que está no Geral e não foi encontrado no Entrada.",
            style="SubHeader.TLabel", wraplength=700, justify="left",
        )
        sub.pack(anchor="w", pady=(2, 16))

        # --- Cartao Notas Geral ---
        self.row_geral = FilePickerRow(outer, "1. Notas Geral  (colunas: Num NF, Série NF, "
                                               "Data Emissão, Chave NF-e, UF Emitente, "
                                               "Nat. Operação, CFOP, CNPJ Emitente, "
                                               "Nome Emitente)",
                                        on_change=self._update_run_state)
        self.row_geral.pack(fill="x", pady=(0, 10))

        # --- Cartao Notas Entrada ---
        self.row_entrada = FilePickerRow(outer, "2. Notas Entrada  (colunas: Documento, Serie, "
                                                 "DT Emissao)",
                                          on_change=self._update_run_state)
        self.row_entrada.pack(fill="x", pady=(0, 10))

        # --- Cartao CNPJs a ignorar ---
        self.row_cnpj = FilePickerRow(outer, "3. CNPJs a ignorar no cruzamento  (planilha de "
                                              "referência — qualquer coluna com CNPJs)",
                                       on_change=self._update_run_state)
        self.row_cnpj.pack(fill="x", pady=(0, 16))

        # --- Botao executar ---
        action_frame = ttk.Frame(outer, style="TFrame")
        action_frame.pack(fill="x", pady=(0, 14))
        self.run_btn = ttk.Button(action_frame, text="Cruzar notas", style="Big.Accent.TButton",
                                   command=self._on_run_clicked, state="disabled")
        self.run_btn.pack(side="left")

        self.progress = ttk.Progressbar(action_frame, mode="indeterminate", length=220)
        # empacotado dinamicamente durante o processamento

        # --- Painel de status/estatisticas ---
        self.stats_panel = ttk.Frame(outer, style="Panel.TFrame")
        self.stats_panel.pack(fill="x", pady=(4, 14))
        self._build_stats_placeholders()

        # --- Log / mensagens ---
        log_label = ttk.Label(outer, text="Mensagens", style="SubHeader.TLabel")
        log_label.pack(anchor="w")

        log_frame = ttk.Frame(outer, style="Card.TFrame")
        log_frame.pack(fill="both", expand=True, pady=(4, 12))

        self.log_text = tk.Text(log_frame, bg=COLOR_BG_CARD, fg=COLOR_FG, relief="flat",
                                 font=("Consolas", 9), wrap="word", height=8,
                                 insertbackground=COLOR_FG, padx=10, pady=10)
        self.log_text.pack(fill="both", expand=True)
        self.log_text.configure(state="disabled")

        # --- Rodape com exportar ---
        footer = ttk.Frame(outer, style="TFrame")
        footer.pack(fill="x")
        self.export_btn = ttk.Button(footer, text="Exportar XLSX...", style="Accent.TButton",
                                      command=self._on_export_clicked, state="disabled")
        self.export_btn.pack(side="right")

        self.status_label = ttk.Label(footer, text="Selecione os dois arquivos para comecar.",
                                       style="Status.TLabel")
        self.status_label.pack(side="left")

    def _build_stats_placeholders(self):
        for w in self.stats_panel.winfo_children():
            w.destroy()

        specs = [
            ("total_geral", "Notas em Geral"),
            ("total_entrada", "Notas em Entrada"),
            ("encontradas", "Encontradas"),
            ("nao_encontradas", "Não encontradas"),
        ]
        self._stat_value_labels = {}
        for i, (key, label) in enumerate(specs):
            cell = ttk.Frame(self.stats_panel, style="Panel.TFrame")
            cell.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 1, 0), pady=14)
            self.stats_panel.columnconfigure(i, weight=1)

            style_name = "StatWarn.TLabel" if key == "nao_encontradas" else "StatOk.TLabel"
            val = ttk.Label(cell, text="—", style=style_name, anchor="center")
            val.pack(pady=(4, 0))
            lab = ttk.Label(cell, text=label, style="StatLabel.TLabel", anchor="center")
            lab.pack(pady=(0, 4))
            self._stat_value_labels[key] = val

    # ------------------------------------------------------------------
    def _log(self, message: str, level: str = "info"):
        prefix = {"info": "•", "ok": "✓", "warn": "⚠", "error": "✗"}.get(level, "•")
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"[{timestamp}] {prefix} {message}\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _update_run_state(self):
        ready = (self.row_geral.is_ready() and self.row_entrada.is_ready()
                 and self.row_cnpj.is_ready())
        self.run_btn.configure(state="normal" if ready else "disabled")
        if ready:
            self.status_label.configure(text="Pronto para cruzar. Clique em 'Cruzar notas'.")

    # ------------------------------------------------------------------
    def _on_run_clicked(self):
        path_geral = self.row_geral.get_path()
        sheet_geral = self.row_geral.get_sheet()
        path_entrada = self.row_entrada.get_path()
        sheet_entrada = self.row_entrada.get_sheet()
        path_cnpj = self.row_cnpj.get_path()
        sheet_cnpj = self.row_cnpj.get_sheet()

        self.run_btn.configure(state="disabled")
        self.export_btn.configure(state="disabled")
        self.progress.pack(side="left", padx=(14, 0))
        self.progress.start(12)
        self.status_label.configure(text="Processando...")
        self._log(f"Lendo 'Notas Geral' de: {os.path.basename(path_geral)} (aba: {sheet_geral})")
        self._log(f"Lendo 'Notas Entrada' de: {os.path.basename(path_entrada)} (aba: {sheet_entrada})")
        self._log(f"Lendo 'CNPJs a ignorar' de: {os.path.basename(path_cnpj)} (aba: {sheet_cnpj})")

        thread = threading.Thread(
            target=self._run_cruzamento_thread,
            args=(path_geral, sheet_geral, path_entrada, sheet_entrada, path_cnpj, sheet_cnpj),
            daemon=True,
        )
        thread.start()

    def _run_cruzamento_thread(self, path_geral, sheet_geral, path_entrada, sheet_entrada,
                                path_cnpj, sheet_cnpj):
        try:
            df_resultado, stats = cruzar_notas(
                path_geral, sheet_geral, path_entrada, sheet_entrada, path_cnpj, sheet_cnpj,
            )
            self.after(0, self._on_cruzamento_done, df_resultado, stats, None)
        except Exception as e:
            tb = traceback.format_exc()
            self.after(0, self._on_cruzamento_done, None, None, (e, tb))

    def _on_cruzamento_done(self, df_resultado, stats, error):
        self.progress.stop()
        self.progress.pack_forget()
        self.run_btn.configure(state="normal")

        if error is not None:
            e, tb = error
            self._log(f"Erro ao processar: {e}", level="error")
            self.status_label.configure(text="Erro ao processar. Veja as mensagens acima.")
            messagebox.showerror("Erro ao cruzar notas", str(e))
            return

        self._df_resultado = df_resultado
        self._stats = stats

        self._stat_value_labels["total_geral"].configure(text=str(stats["total_geral"]))
        self._stat_value_labels["total_entrada"].configure(text=str(stats["total_entrada"]))
        self._stat_value_labels["encontradas"].configure(text=str(stats["encontradas"]))
        self._stat_value_labels["nao_encontradas"].configure(text=str(stats["nao_encontradas"]))

        if stats["descartadas_cnpj"] > 0:
            self._log(f"Geral: {stats['descartadas_cnpj']} linha(s) com CNPJ Emitente presente "
                       f"na lista de referência foram ignoradas.", level="info")
        if stats["descartadas_cfop"] > 0:
            self._log(f"Geral: {stats['descartadas_cfop']} linha(s) com CFOP fora da lista "
                       f"considerada foram descartadas antes do cruzamento.", level="info")

        self._log(f"Notas em Geral: {stats['total_geral']} nota(s) única(s) "
                   f"({stats['total_geral_linhas']} linha(s) na planilha, após filtros de "
                   f"CNPJ e CFOP)", level="info")
        self._log(f"Notas em Entrada: {stats['total_entrada']} nota(s) única(s) "
                   f"({stats['total_entrada_linhas']} linha(s) na planilha)", level="info")
        self._log(f"Encontradas em ambas: {stats['encontradas']}", level="ok")
        self._log(f"Não encontradas em Entrada: {stats['nao_encontradas']}",
                   level="warn" if stats["nao_encontradas"] > 0 else "ok")

        dup_geral = stats["total_geral_linhas"] - stats["total_geral"]
        dup_entrada = stats["total_entrada_linhas"] - stats["total_entrada"]
        if dup_geral > 0:
            self._log(f"Geral: {dup_geral} linha(s) duplicada(s) (mesma Num NF + Série + Data) "
                       f"desconsideradas, contando cada nota uma única vez.", level="info")
        if dup_entrada > 0:
            self._log(f"Entrada: {dup_entrada} linha(s) duplicada(s) (mesma Documento + Série + "
                       f"DT Emissão) desconsideradas na comparação.", level="info")

        if stats["nao_encontradas"] == 0:
            self.status_label.configure(text="Concluído — todas as notas do Geral foram encontradas em Entrada.")
        else:
            self.status_label.configure(text=f"Concluído — {stats['nao_encontradas']} nota(s) sem correspondência.")

        self.export_btn.configure(state="normal")

    # ------------------------------------------------------------------
    def _on_export_clicked(self):
        if self._df_resultado is None:
            return

        default_name = f"notas_nao_encontradas_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        output_path = filedialog.asksaveasfilename(
            title="Salvar resultado como",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Arquivo Excel", "*.xlsx")],
        )
        if not output_path:
            return

        try:
            exportar_xlsx(self._df_resultado, output_path)
            self._log(f"Arquivo exportado: {output_path}", level="ok")
            self.status_label.configure(text="Arquivo exportado com sucesso.")
            resp = messagebox.askyesno(
                "Exportado com sucesso",
                f"Arquivo salvo em:\n{output_path}\n\nDeseja abrir a pasta agora?",
            )
            if resp:
                self._open_folder(os.path.dirname(output_path))
        except Exception as e:
            self._log(f"Erro ao exportar: {e}", level="error")
            messagebox.showerror("Erro ao exportar", str(e))

    @staticmethod
    def _open_folder(folder_path: str):
        try:
            if os.name == "nt":
                os.startfile(folder_path)
            elif os.uname().sysname == "Darwin":
                os.system(f'open "{folder_path}"')
            else:
                os.system(f'xdg-open "{folder_path}"')
        except Exception:
            pass


def main():
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()