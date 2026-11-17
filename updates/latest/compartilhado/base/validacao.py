"""
core/validacao.py
Validação rápida dos arquivos de entrada, antes de qualquer processamento pesado.
Devolve mensagens claras em vez de deixar o erro técnico da biblioteca chegar ao usuário.
"""

from __future__ import annotations

import logging
import zipfile
from pathlib import Path

log = logging.getLogger(__name__)

TIPOS_PDF   = (".pdf",)
TIPOS_EXCEL = (".xlsx", ".xlsm", ".xls")


def validar_arquivo(caminho: str, rotulo: str, tipos: tuple[str, ...]) -> str | None:
    """Retorna uma mensagem de erro amigável, ou None se o arquivo parece válido."""
    if not caminho:
        return None
    p = Path(caminho)
    if not p.is_file():
        return f"{rotulo}: arquivo não encontrado.\n{caminho}"
    if p.suffix.lower() not in tipos:
        esperados = " / ".join(t.lstrip(".").upper() for t in tipos)
        return f"{rotulo}: formato inválido ({p.suffix or 'sem extensão'}). Esperado: {esperados}."
    try:
        if p.stat().st_size == 0:
            return f"{rotulo}: o arquivo está vazio."
    except OSError as e:
        return f"{rotulo}: não foi possível acessar o arquivo ({e.strerror or e})."

    ext = p.suffix.lower()
    if ext == ".pdf":
        return _validar_pdf(p, rotulo)
    if ext in (".xlsx", ".xlsm") and not zipfile.is_zipfile(p):
        return f"{rotulo}: o arquivo não é um Excel válido (pode estar corrompido ou renomeado)."
    return None


def _validar_pdf(p: Path, rotulo: str) -> str | None:
    import pdfplumber
    try:
        with pdfplumber.open(p) as pdf:
            if not pdf.pages:
                return f"{rotulo}: o PDF não tem páginas."
            texto = pdf.pages[0].extract_text() or ""
    except PermissionError:
        return f"{rotulo}: o arquivo está aberto em outro programa ou sem permissão de leitura."
    except Exception:
        log.warning("PDF ilegível: %s", p, exc_info=True)
        return f"{rotulo}: não foi possível ler o PDF (corrompido ou protegido por senha)."
    if not texto.strip():
        return (f"{rotulo}: o PDF não contém texto selecionável (parece ser uma imagem escaneada). "
                "Gere o relatório em PDF direto do sistema.")
    return None


def validar_entradas(*itens: tuple[str, str, tuple[str, ...]]) -> str | None:
    """
    Valida vários arquivos de uma vez: itens = (caminho, rótulo, tipos).
    Retorna a primeira mensagem de erro encontrada, ou None.
    """
    for caminho, rotulo, tipos in itens:
        msg = validar_arquivo(caminho, rotulo, tipos)
        if msg:
            return msg
    return None
