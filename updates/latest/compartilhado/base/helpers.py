"""
core/helpers.py
Funções utilitárias compartilhadas por todo o projeto.
Sem dependências de UI.
"""

from __future__ import annotations

import re
from datetime import datetime

import pandas as pd
import pdfplumber
from pandas.api.types import is_numeric_dtype
from unidecode import unidecode
from compartilhado.base.cancelamento import checar


# ─────────────────────────────────────────────────────────────────────────────
# CONVERSÃO NUMÉRICA
# ─────────────────────────────────────────────────────────────────────────────

def num(val) -> float:
    """Converte string/float para float seguro. Suporta formato BR (1.234,56)."""
    if val is None:
        return 0.0
    s = str(val).strip()
    if re.search(r"\d\.\d{3},\d", s):
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", ".")
    s = re.sub(r"[^\d.\-]", "", s)
    try:
        return float(s)
    except ValueError:
        return 0.0


def parse_brl_to_float(s: str) -> float:
    """Converte string no formato BRL ('1.234,56') para float."""
    if not s:
        return 0.0
    s = str(s).strip().replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def to_number_safe(col: pd.Series) -> pd.Series:
    """
    Converte coluna pandas para numérico de forma robusta.
    Suporta strings com formato BR e separadores mistos.
    """
    if is_numeric_dtype(col):
        return pd.to_numeric(col, errors="coerce")
    s = (
        col.astype(str)
        .str.strip()
        .str.replace(r"[^\d,.\-]", "", regex=True)
    )
    has_comma = s.str.contains(",", regex=False)
    has_dot   = s.str.contains(".", regex=False)
    mask_both = has_comma & has_dot
    s.loc[mask_both] = (
        s.loc[mask_both]
        .str.replace(".", "", regex=False)
        .str.replace(",", ".", regex=False)
    )
    mask_only_comma = has_comma & ~has_dot
    s.loc[mask_only_comma] = s.loc[mask_only_comma].str.replace(",", ".", regex=False)
    return pd.to_numeric(s, errors="coerce")


# ─────────────────────────────────────────────────────────────────────────────
# CONVERSÃO DE DATAS
# ─────────────────────────────────────────────────────────────────────────────

def to_iso(data_txt: str) -> str:
    """Converte 'dd/mm/aaaa' ou 'aaaa-mm-dd' para 'aaaa-mm-dd'."""
    try:
        return datetime.strptime(data_txt, "%Y-%m-%d").strftime("%Y-%m-%d")
    except ValueError:
        return datetime.strptime(data_txt, "%d/%m/%Y").strftime("%Y-%m-%d")


# ─────────────────────────────────────────────────────────────────────────────
# NORMALIZAÇÃO DE LOJAS / REGIONAIS
# ─────────────────────────────────────────────────────────────────────────────

MAPA_REGIONAIS: dict[str, str] = {
    "AMAZONAS": "AM", "AM": "AM",
    "RORAIMA":  "RR", "RR": "RR",
    "PARÁ":     "PA", "PA": "PA",
    "MARANHÃO": "MA", "MA": "MA",
    "MATO GROSSO": "MT", "MT": "MT",
    "AMAPÁ":    "AP", "AP": "AP",
}


def normalizar_loja_valor(v) -> str:
    """Converte qualquer valor de 'Loja' (str/int/float) para string numérica limpa."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def formatar_cnpj(valor) -> str:
    """Formata como 00.000.000/0000-00. Valores que não têm 14 dígitos voltam como estão."""
    digitos = re.sub(r"\D", "", str(valor or ""))
    if len(digitos) != 14:
        return str(valor or "").strip()
    return f"{digitos[:2]}.{digitos[2:5]}.{digitos[5:8]}/{digitos[8:12]}-{digitos[12:]}"


def normalizar_regional(nome: str) -> str:
    if not nome:
        return "OUTROS"
    return MAPA_REGIONAIS.get(nome.strip().upper(), "OUTROS")


# ─────────────────────────────────────────────────────────────────────────────
# PDF — EXTRAÇÃO DE LINHAS
# ─────────────────────────────────────────────────────────────────────────────

def extrair_linhas_pdf(path: str) -> list[str]:
    """Retorna lista de linhas de texto extraídas de todas as páginas do PDF."""
    linhas: list[str] = []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            checar()
            texto = page.extract_text(layout=True) or ""
            linhas.extend(texto.splitlines())
    return linhas


def ultimo_num_linha(linha: str) -> float:
    """Retorna o último número válido encontrado em uma linha de texto."""
    tokens = re.findall(r"\d{1,3}(?:\.\d{3})*,\d{2}|\d+,\d{2}|\d+\.\d{2}|\d+", linha)
    for tok in reversed(tokens):
        n = num(tok)
        if n > 0:
            return n
    return 0.0


# ─────────────────────────────────────────────────────────────────────────────
# CLASSIFICAÇÃO DE DOCUMENTOS
# ─────────────────────────────────────────────────────────────────────────────

def classificar_1575_por_codigo_final(doc_str: str) -> str | None:
    """
    Para DOC no formato 'número - xxx -':
      - xxx < 025  → 'Cupom Fiscal'
      - xxx >= 025 → 'Nota Fiscal'
    Retorna None se não encontrar o padrão.
    """
    try:
        m = re.search(r"(\d+)\s*-\s*(\d{3})\s*-?", str(doc_str))
        if not m:
            return None
        return "Cupom Fiscal" if int(m.group(2)) < 25 else "Nota Fiscal"
    except Exception:
        return None


# ─────────────────────────────────────────────────────────────────────────────
# PREPARAÇÃO DE DATAFRAME DO MEMORANDO
# ─────────────────────────────────────────────────────────────────────────────

def preparar_dados(df: pd.DataFrame) -> pd.DataFrame:
    """Normaliza o DataFrame do memorando: tipos, colunas obrigatórias e descrições."""
    df = df.dropna(how="all").copy()
    for col in ["DESCRIÇÃO", "ENTRADA", "SAÍDA"]:
        if col not in df.columns:
            df[col] = 0.0 if col in ("ENTRADA", "SAÍDA") else ""
    for col in ["ENTRADA", "SAÍDA"]:
        df[col] = (
            df[col]
            .astype(str)
            .str.replace(".", "", regex=False)
            .str.replace(",", ".", regex=False)
        )
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)
    df["DESCRIÇÃO"] = df["DESCRIÇÃO"].astype(str).str.upper().str.strip()
    return df
