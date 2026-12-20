"""
fiscal/tabelas_fiscais.py — tabelas que o admin importa e todos usam na Consulta NF-e – Impostos:
TIPI (alíquota de IPI por NCM), códigos de vencimento e CDs. Ficam em public.fiscal_tabelas
(tools/supabase_xml_fiscal.sql), uma linha por tipo com o conteúdo em JSON.
"""
from __future__ import annotations

import csv
import io
from pathlib import Path

from fiscal import nfe_impostos as nfe

TIPOS = ("tipi", "codigos_vencimento", "cds")


def _sb():
    from core.supabase_config import get_supabase
    return get_supabase()


def ler_planilha(caminho: str) -> list[list]:
    """Linhas da 1ª aba (xlsx/xls) ou do CSV, com os valores como vieram (número continua número)."""
    p = Path(caminho)
    if p.suffix.lower() == ".csv":
        bruto = p.read_bytes()
        texto = next((bruto.decode(c) for c in ("utf-8-sig", "cp1252") if _decodifica(bruto, c)), "")
        try:
            dialeto = csv.Sniffer().sniff(texto[:4096], delimiters=";,\t")
        except csv.Error:
            class dialeto(csv.excel):
                delimiter = ";"
        return [l for l in csv.reader(io.StringIO(texto), dialeto)]
    try:
        from python_calamine import CalamineWorkbook
        return CalamineWorkbook.from_path(str(p)).get_sheet_by_index(0).to_python()
    except ImportError:
        from openpyxl import load_workbook
        wb = load_workbook(p, read_only=True, data_only=True)
        return [list(l) for l in wb.worksheets[0].iter_rows(values_only=True)]


def _decodifica(b: bytes, cod: str) -> bool:
    try:
        b.decode(cod)
        return True
    except UnicodeDecodeError:
        return False


def montar_cds(linhas: list[list]) -> dict:
    """Coluna A = CD, coluna B = CNPJ."""
    out = {}
    for l in linhas:
        l = list(l) + [None, None]
        cd = str(int(l[0]) if isinstance(l[0], float) and l[0].is_integer() else (l[0] or "")).strip()
        cnpj = nfe._digitos(l[1])
        if cd and len(cnpj) == 14:
            out[cnpj] = cd
    if not out:
        raise nfe.NFeErro("Nenhuma linha válida. Coluna A = CD, coluna B = CNPJ (14 dígitos).")
    return out


MONTAR = {"tipi": nfe.montar_tipi, "codigos_vencimento": nfe.montar_codigos, "cds": montar_cds}


def importar(tipo: str, caminho: str, usuario: str, cliente=None):
    """Lê a planilha, grava no Supabase para todos e devolve o conteúdo."""
    conteudo = MONTAR[tipo](ler_planilha(caminho))
    (cliente or _sb()).table("fiscal_tabelas").upsert(
        {"tipo": tipo, "payload": conteudo, "atualizado_por": usuario or ""}, on_conflict="tipo").execute()
    return conteudo


def carregar(cliente=None) -> dict:
    """{tipo: {'payload':…, 'atualizado_por':…, 'atualizado_em':…}} das tabelas que existem."""
    linhas = (cliente or _sb()).table("fiscal_tabelas").select(
        "tipo, payload, atualizado_por, atualizado_em").execute().data or []
    return {l["tipo"]: l for l in linhas if l.get("tipo") in TIPOS}


def resumo(tabelas: dict) -> dict[str, str]:
    """Texto curto de cada tabela para a tela."""
    def quando(l):
        return f" · {l.get('atualizado_por') or '?'} em {nfe.data_br(str(l.get('atualizado_em') or '')[:10])}"
    out = {}
    t = tabelas.get("tipi")
    out["tipi"] = f"{len(t['payload'])} NCMs{quando(t)}" if t else "não importada"
    c = tabelas.get("codigos_vencimento")
    out["codigos_vencimento"] = f"{len(c['payload'])} códigos{quando(c)}" if c else "não importada"
    d = tabelas.get("cds")
    out["cds"] = f"{len(d['payload'])} CNPJs{quando(d)}" if d else f"padrão ({len(nfe.CDS_PADRAO)} CNPJs)"
    return out
