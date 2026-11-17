"""
core/recibos.py
Conferência de Recibos: lê o PDF "Relatório de Recibos" e confere, no Razão da conta 1698
(Clientes a Receber), se cada recibo foi baixado com a conta partida que a condição de
pagamento exige (dinheiro → 6, cartão → 2157, Pix QrCode → 11...) e pelo valor certo.
Sem dependências de UI.
"""

from __future__ import annotations

import re

import pandas as pd
from core.cancelamento import checar
from core.goodcard import (
    COL_CONTA, COL_CRED, COL_DATA, COL_DEB, COL_DOC, COL_HIST, COL_LOTE, COL_SEQ, COL_VOUCHER,
    _conta_partida, _ler_razao, _num, _txt,
)

TOL = 0.01

# (começo da condição no PDF, contas partida aceitas, rótulo) — vale a primeira que casar.
REGRAS_CONDICAO: list[tuple[str, frozenset[int], str]] = [
    (r"^DIN",                  frozenset({6}),    "Dinheiro"),
    (r"^DEP\.?\s*PIX\s*MAQ",   frozenset({2074}), "Pix Maquineta"),
    (r"^DEP\.?\s*PIX",         frozenset({11}),   "Pix QrCode"),
    (r"^DEP",                  frozenset({11}),   "Depósito (Itaú etc.)"),
    (r"^CART",                 frozenset({2157}), "Cartão"),
    (r"^GOOD",                 frozenset({1253}), "GoodCard"),
]

# Condição = tudo entre o nome do cliente e "TOTAL :" (DIN. | DEP. xxx | CART. DEB. | CART. CRD. 5x ...)
_RE_CAB = re.compile(
    r"^(?P<filial>\d+)\s+(?P<recibo>\d+)\s+\d+\s+(?P<cod>\d+)\s+(?P<cliente>.+?)\s+"
    r"(?P<cond>DIN\.?|DEP\.\s*.+?|CART\.\s*(?:DEB|CRD)\.?(?:\s*\d+x)?|GOOD\S*|CHEQ\S*)"
    r"\s+TOTAL\s*:\s*(?P<total>\d{1,3}(?:\.\d{3})*,\d{2})\s*$"
)
_NUM = r"\d{1,3}(?:\.\d{3})*,\d{2}"
# TIPO DOC SERIE RECEBIDO V.DOC JR.DOC JR.CART DESPESAS DINH CHEQUE CART.DEB CART.CRED DEPOSITO ANTECIPADO DEVCAR
_RE_DOC = re.compile(
    r"^(?P<tipo>[A-Z]{2,4})\s+(?P<doc>\d+)\s+(?P<serie>\d+)\s+(?P<nums>(?:" + _NUM + r"\s*){12})$"
)
_RE_EMISSAO = re.compile(r"DATA EMISSAO\s*:\s*(\d{2}/\d{2}/\d{4})")
_RE_CHAVE_DOC = re.compile(r"^\s*(\d+)\s*-\s*(\d+)\s*$")
_RE_CHAVE_HIST = re.compile(r"\bREC\.?\s*DUPL?\.?\s*NR\.?\s*(\d+)\s*-\s*(\d+)")
_RE_HIST_RECEBIMENTO = re.compile(r"^\s*(REC\.|RECEBIMENTO)")


def _brl(s: str) -> float:
    return float(s.replace(".", "").replace(",", "."))


def regra_da_condicao(cond: str) -> tuple[frozenset[int], str] | None:
    """(contas partida aceitas, rótulo) para a condição do recibo; None se não houver regra."""
    c = (cond or "").upper().strip()
    for padrao, contas, rotulo in REGRAS_CONDICAO:
        if re.match(padrao, c):
            return contas, rotulo
    return None


def ler_recibos(pdf_path: str) -> list[dict]:
    """Um item por documento (DPP) baixado, com os dados do recibo a que pertence."""
    import pdfplumber

    itens: list[dict] = []
    data, atual = "", None
    with pdfplumber.open(pdf_path) as pdf:
        for pg in pdf.pages:
            checar()
            for linha in (pg.extract_text() or "").splitlines():
                linha = linha.strip()
                m = _RE_EMISSAO.search(linha)
                if m:
                    data = m[1]
                    continue
                m = _RE_CAB.match(linha)
                if m:
                    atual = {
                        "recibo": m["recibo"], "cliente": m["cliente"].strip(),
                        "cond": re.sub(r"\s+", " ", m["cond"].upper()).strip(),
                        "total_recibo": _brl(m["total"]), "data": data,
                    }
                    continue
                m = _RE_DOC.match(linha)
                if m and atual:
                    n = [_brl(x) for x in re.findall(_NUM, m["nums"])]
                    itens.append({
                        **atual, "tipo": m["tipo"], "doc": m["doc"], "serie": m["serie"],
                        "recebido": n[0], "valor_doc": n[1], "juros": n[2],
                    })
    return itens


def _chave_razao(doc, hist) -> tuple[str, str] | None:
    m = _RE_CHAVE_DOC.match(_txt(doc)) or _RE_CHAVE_HIST.search(_txt(hist).upper())
    return (m[1].lstrip("0"), m[2]) if m else None


def cruzar_recibos(recibos: list[dict], caminho_razao: str) -> dict:
    """
    Razão da conta 1698: o recibo é o crédito cujo DOC. NRO. é "<doc>-<série>".
    Retorna {"linhas", "sem_lancamento", "so_contabilidade", "sem_regra"}.
    - linhas: um item por recibo lançado, com `status` = "ok" | "conta" | "valor" | "conta_valor".
    - sem_lancamento: recibos do PDF sem nenhum crédito no Razão.
    - so_contabilidade: créditos de recebimento no Razão (REC./RECEBIMENTO) que não estão no PDF.
    - sem_regra: recibos cuja condição não tem conta definida em REGRAS_CONDICAO (ficam em `linhas`).
    """
    df = _ler_razao(caminho_razao)
    lancs: dict[tuple[str, str], list[dict]] = {}
    extras: list[dict] = []
    pdf_chaves = {(r["doc"].lstrip("0"), r["serie"]) for r in recibos}
    for _, row in df.iterrows():
        cred, deb = _num(row[COL_CRED]), _num(row[COL_DEB])
        if cred == 0 or re.match(r"^\s*TOTAL\b", _txt(row[COL_DATA]).upper()):
            continue
        item = {
            "data": _txt(row[COL_DATA]), "sequencia": _txt(row[COL_SEQ]), "lote": _txt(row[COL_LOTE]),
            "voucher": _txt(row[COL_VOUCHER]), "doc": _txt(row[COL_DOC]), "historico": _txt(row[COL_HIST]),
            "conta_partida": _txt(row[COL_CONTA]), "conta_num": _conta_partida(row[COL_CONTA]),
            "debito": deb, "credito": cred,
        }
        chave = _chave_razao(row[COL_DOC], row[COL_HIST])
        if chave and chave in pdf_chaves:
            lancs.setdefault(chave, []).append(item)
        elif _RE_HIST_RECEBIMENTO.match(_txt(row[COL_HIST]).upper()):
            extras.append(item)

    linhas, nao, sem_regra = [], [], []
    for r in recibos:
        regra = regra_da_condicao(r["cond"])
        esperadas, rotulo = regra if regra else (frozenset(), "Sem regra")
        ls = lancs.get((r["doc"].lstrip("0"), r["serie"]), [])
        if not ls:
            nao.append(r)
            continue
        contas = sorted({l["conta_num"] for l in ls if l["conta_num"] is not None})
        credito = round(sum(l["credito"] for l in ls), 2)
        conta_ok = bool(regra) and all(l["conta_num"] in esperadas for l in ls)
        valor_ok = any(abs(credito - v) <= TOL for v in (r["valor_doc"], r["recebido"]))
        status = ("ok" if conta_ok and valor_ok else "conta" if valor_ok
                  else "valor" if conta_ok else "conta_valor")
        item = {
            **r, "forma": rotulo, "contas_esperadas": sorted(esperadas), "contas_lancadas": contas,
            "credito": credito, "conta_ok": conta_ok, "valor_ok": valor_ok, "status": status,
            "lancamentos": ls,
        }
        linhas.append(item)
        if not regra:
            sem_regra.append(item)
    return {"linhas": linhas, "sem_lancamento": nao, "so_contabilidade": extras, "sem_regra": sem_regra}
