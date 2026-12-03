"""
core/extratores_pdf.py
Funções de extração de texto e dados dos PDFs do memorando de caixa.
Sem dependências de UI.
"""

from __future__ import annotations

import re

import pdfplumber
from unidecode import unidecode

from core.helpers import parse_brl_to_float

import logging
from core.cancelamento import checar
log = logging.getLogger(__name__)

# Alguns PDFs do sistema saem com as letras mais juntas (≈2,8 pt entre as palavras) e o pdfplumber, que só
# põe espaço a partir de 3 pt, grudaria tudo ("MEMORANDODOCAIXALOJA 63", "CUPOMFISCALDINHEIRO"): o cabeçalho
# não seria achado e os cálculos (que procuram "CUPOM FISCAL" etc.) dariam zero. Para esses PDFs, toda a
# leitura usa esta tolerância (ver tolerancia_do_pdf). Os PDFs normais seguem a leitura padrão.
TOLERANCIA_GRUDADO = 1.5


def _texto(pagina, x_tol: float | None = None) -> str:
    """Texto da página; com `x_tol`, menor tolerância de espaço entre letras."""
    return (pagina.extract_text(x_tolerance=x_tol) if x_tol else pagina.extract_text()) or ""


def tolerancia_do_pdf(pdf_path: str) -> float | None:
    """None para o PDF normal; TOLERANCIA_GRUDADO quando o cabeçalho só aparece com ela (palavras grudadas).
    Passe o resultado para extrair_cabecalho_memorando, extrair_tabelas e os extratores de texto."""
    if all(extrair_cabecalho_memorando(pdf_path)):
        return None
    if all(extrair_cabecalho_memorando(pdf_path, TOLERANCIA_GRUDADO)):
        return TOLERANCIA_GRUDADO
    return None


# ─────────────────────────────────────────────────────────────────────────────
# CABEÇALHO DO MEMORANDO
# ─────────────────────────────────────────────────────────────────────────────

def extrair_cabecalho_memorando(pdf_path: str, x_tol: float | None = None) -> tuple[str | None, str | None]:
    """
    Retorna (loja, data_ddmmyyyy) da 1ª página do PDF.
    Ambos podem ser None se não encontrados.
    """
    try:
        with pdfplumber.open(pdf_path) as pdf:
            if not pdf.pages:
                return None, None
            raw = _texto(pdf.pages[0], x_tol)
    except Exception:
        return None, None

    txt = " ".join(raw.split())
    up  = unidecode(txt).upper()

    loja = None
    m = re.search(r"\bLOJA\s+(\d{1,4})\b", up) or \
        re.search(r"\bMEMORANDO\s+DE\s+CAIXA\s+LOJA\s+(\d{1,4})\b", up)
    if m:
        loja = m.group(1)

    data_br = None
    m = re.search(r"\bDATA\s+DO\s+CAIXA\s*:\s*(\d{2}/\d{2}/\d{4})\b", up) or \
        re.search(r"\bEMISSAO\s*[: ]\s*(\d{2}/\d{2}/\d{4})\b", up)
    if m:
        data_br = m.group(1)

    return loja, data_br


# ─────────────────────────────────────────────────────────────────────────────
# DEV. CARTÃO CRÉDITO CANC PORTAL
# ─────────────────────────────────────────────────────────────────────────────

def extrair_dev_cartao_canc_portal_texto(pdf_path: str, x_tol: float | None = None) -> str | None:
    """
    Procura no texto do PDF a linha:
      DEV. CARTAO CRED CANC PORTAL 373,00
    Tolerante a variações de espaços, pontos e quebras de linha.
    Retorna a string do valor ('373,00') ou None.
    """
    padroes = [
        re.compile(
            r"DEV\.?\s*CARTAO\s*CRED(?:ITO)?\.?\s*CANC\s*PORTAL\s*([0-9\.,]+)",
            re.IGNORECASE,
        ),
        re.compile(
            r"DEV\.?\s*CARTAO\s*CRED(?:ITO)?\.?\s*CANC\s*PORTAL[\s\n\r]*([0-9\.,]+)",
            re.IGNORECASE,
        ),
        re.compile(
            r"DEV\.?\s*CARTAO.*?CRED(?:ITO)?\.?.*?CANC.*?PORTAL\s*([0-9\.,]+)",
            re.IGNORECASE | re.DOTALL,
        ),
    ]

    try:
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                checar()
                raw   = _texto(page, x_tol)
                texto = re.sub(r"[ \t]+", " ", raw)

                for rgx in padroes:
                    m = rgx.search(texto)
                    if m:
                        return m.group(1)

                for linha in raw.splitlines():
                    up = linha.upper()
                    if "DEV" in up and "CARTAO" in up and "CANC" in up and "PORTAL" in up:
                        for rgx in padroes:
                            m = rgx.search(linha)
                            if m:
                                return m.group(1)
    except Exception:
        pass
    return None


# ─────────────────────────────────────────────────────────────────────────────
# VALORES A PRAZO
# ─────────────────────────────────────────────────────────────────────────────

def extrair_valores_prazo_texto(pdf_path: str, x_tol: float | None = None) -> dict[str, float]:
    """
    Extrai do texto do PDF os valores:
      - VENDAS A PRAZO COLIGADA
      - VENDAS A PRAZO
      - DEVOLUCAO A PRAZO
      - DEVOLUCOES DO CLIENTE A PRAZO
    Retorna dict com floats (0.0 se não encontrado).
    """
    resultados = {
        "vendas_prazo_coligada":    0.0,
        "vendas_prazo":             0.0,
        "devolucao_prazo":          0.0,
        "devolucoes_cliente_prazo": 0.0,
    }
    padroes = {
        "vendas_prazo_coligada": re.compile(
            r"VENDAS?\s+A\s+PRAZO\s+COLIGADA\s+([0-9\.,]+)", re.IGNORECASE
        ),
        "vendas_prazo": re.compile(
            r"VENDAS?\s+A\s+PRAZO\s+([0-9\.,]+)", re.IGNORECASE
        ),
        "devolucao_prazo": re.compile(
            r"DEVOLUCAO\s+A\s+PRAZO\s+([0-9\.,]+)", re.IGNORECASE
        ),
        "devolucoes_cliente_prazo": re.compile(
            r"DEVOLUCOES?\s+DO\s+CLIENTE\s+A\s+PRAZO\s+([0-9\.,]+)", re.IGNORECASE
        ),
    }

    try:
        with pdfplumber.open(pdf_path) as pdf:
            texto = "\n".join(_texto(p, x_tol) for p in pdf.pages)
        for chave, rgx in padroes.items():
            m = rgx.search(texto)
            if m:
                resultados[chave] = parse_brl_to_float(m.group(1))
    except Exception as e:
        log.exception("Erro em %s", __name__)
        log.warning(f"[extratores_pdf] Erro ao extrair valores a prazo: {e}", exc_info=True)

    return resultados
