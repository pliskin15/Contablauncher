"""
core/goodcard.py
Conferência GoodCard: lê o PDF "Relatório de Venda à Vista — Notas Fiscais", separa as
notas cuja COND. começa com GOOD e localiza as linhas dessas notas no Razão (Contabilidade).
Sem dependências de UI.
"""

from __future__ import annotations

import re

import pandas as pd
from core.cancelamento import checar

CONTA_GOODCARD = 1253
CONTA_CARTAO = 2157          # cartão (débito/crédito/GoodCard): vendas lançadas nesta conta
DOC_MIN_NOTA = 100           # DOC <= 100 é cupom (NFC-e do dia); acima disso é nota fiscal

# Colunas do Razão Modelo I
COL_DATA, COL_SEQ, COL_LOTE, COL_VOUCHER, COL_DOC, COL_HIST, COL_CONTA, COL_DEB, COL_CRED = 0, 1, 2, 3, 4, 5, 7, 8, 9

# NOTA SERIE FILIAL <tipo> CLIENTE ... COND. TOTAL ICMS B.ICMS ISEN. OPER.
_RE_NOTA = re.compile(
    r"^(?P<nota>\d{3,8})\s+(?P<serie>\d+)\s+(?P<filial>\d+)\s+\d+\s+\d+\s+"
    r"(?P<cliente>.+?)\s+(?P<cond>\S+)\s+(?P<total>\d{1,3}(?:\.\d{3})*,\d{2})\s+"
    r"\d{1,3}(?:\.\d{3})*,\d{2}\s+\d{1,3}(?:\.\d{3})*,\d{2}\s+\d{1,3}(?:\.\d{3})*,\d{2}\s+[\d.]+\s*$"
)
_RE_DATA = re.compile(r"^\d{2}/\d{2}/\d{4}$")


def _brl(s: str) -> float:
    return float(s.replace(".", "").replace(",", "."))


def ler_notas_goodcard(pdf_path: str) -> list[dict]:
    """Notas do PDF cuja condição de pagamento começa com GOOD (na ordem do relatório)."""
    return [n for n in ler_todas_notas(pdf_path) if n["cond"].startswith("GOOD")]


def ler_todas_notas(pdf_path: str) -> list[dict]:
    """Todas as notas do PDF, com a condição de pagamento de cada uma."""
    import pdfplumber

    notas: list[dict] = []
    data_atual = ""
    with pdfplumber.open(pdf_path) as pdf:
        for pg in pdf.pages:
            checar()
            for linha in (pg.extract_text() or "").splitlines():
                linha = linha.strip()
                if _RE_DATA.match(linha):
                    data_atual = linha
                    continue
                m = _RE_NOTA.match(linha)
                if m:
                    notas.append({
                        "nota": m["nota"], "serie": m["serie"], "filial": m["filial"],
                        "cliente": m["cliente"], "cond": m["cond"].upper(),
                        "total": _brl(m["total"]), "data": data_atual,
                    })
    return notas


def _conta_partida(texto) -> int | None:
    s = "" if texto is None or pd.isna(texto) else str(texto)
    m = re.match(r"^\s*\d+\s*-\s*(\d{1,4})\b", s)
    if m:
        return int(m.group(1))
    todos = re.findall(r"\d{1,4}", s)
    return int(todos[-1]) if todos else None


def _txt(v) -> str:
    return "" if v is None or pd.isna(v) else str(v).strip()


def _num(v) -> float:
    n = pd.to_numeric(v, errors="coerce")
    return 0.0 if pd.isna(n) else float(n)


def _ler_razao(caminho: str) -> pd.DataFrame:
    try:
        return pd.read_excel(caminho, header=None, engine="xlrd")
    except Exception:
        return pd.read_excel(caminho, header=None)


def _numeros_da_nota(doc, hist) -> set[str]:
    """Números de nota que a linha do Razão referencia: DOC. NRO. e 'NF.NR.xxxx' no histórico."""
    nums = {t.lstrip("0") for t in re.findall(r"\d+", _txt(doc)) if t.strip("0")}
    for m in re.finditer(r"\bNF\.?\s*NR\.?\s*(\d+)", _txt(hist).upper()):
        nums.add(m.group(1).lstrip("0"))
    return nums


def cruzar_com_contabilidade(notas: list[dict], caminho_razao: str,
                             todas_notas: list[dict] | None = None) -> dict:
    """
    Retorna {"linhas", "nao_encontradas", "divergencias_valor", "so_contabilidade",
             "cartao_fora_do_relatorio"}.
    - linhas: linhas do Razão que referenciam uma nota GOOD do PDF (ok=True se conta partida 1253).
    - so_contabilidade: linhas lançadas na conta 1253 cuja nota NÃO é GOOD no PDF (ou nem está nele).
    - cartao_fora_do_relatorio: créditos lançados na conta 2157 (cartão, qualquer modalidade) cuja
      nota NÃO consta no relatório (PDF) — independe da condição de pagamento. Só se `todas_notas`
      for informado; cupons (DOC <= 100) não entram, pois não são notas.
    """
    df = _ler_razao(caminho_razao)
    por_nota = {n["nota"].lstrip("0"): n for n in notas}
    cond_pdf = {n["nota"].lstrip("0"): n["cond"] for n in (todas_notas or notas)}

    todas_chaves = set(cond_pdf) if todas_notas else None
    so_contab: list[dict] = []
    cartao_fora: list[dict] = []
    linhas: list[dict] = []
    achadas: set[str] = set()
    for _, row in df.iterrows():
        deb, cred = _num(row[COL_DEB]), _num(row[COL_CRED])
        if deb == 0 and cred == 0:
            continue
        if re.match(r"^\s*TOTAL\b", _txt(row[COL_DATA]).upper()) or "TOTAL" in _txt(row[COL_CONTA]).upper():
            continue
        numeros = _numeros_da_nota(row[COL_DOC], row[COL_HIST])
        casadas = numeros & por_nota.keys()
        if not casadas and _conta_partida(row[COL_CONTA]) == CONTA_GOODCARD:
            conds = sorted({cond_pdf[n] for n in numeros if n in cond_pdf})
            so_contab.append({
                "data": _txt(row[COL_DATA]), "sequencia": _txt(row[COL_SEQ]),
                "lote": _txt(row[COL_LOTE]), "voucher": _txt(row[COL_VOUCHER]),
                "doc": _txt(row[COL_DOC]), "historico": _txt(row[COL_HIST]),
                "conta_partida": _txt(row[COL_CONTA]), "debito": deb, "credito": cred,
                "cond_pdf": ", ".join(conds),   # preenchido quando a nota existe no PDF com outra condição
            })
        if todas_chaves is not None and cred > 0 and _conta_partida(row[COL_CONTA]) == CONTA_CARTAO:
            candidatas = {n for n in numeros if int(n) > DOC_MIN_NOTA}
            if candidatas and not (candidatas & todas_chaves):
                cartao_fora.append({
                    "data": _txt(row[COL_DATA]), "sequencia": _txt(row[COL_SEQ]),
                    "lote": _txt(row[COL_LOTE]), "voucher": _txt(row[COL_VOUCHER]),
                    "doc": _txt(row[COL_DOC]), "historico": _txt(row[COL_HIST]),
                    "conta_partida": _txt(row[COL_CONTA]), "debito": deb, "credito": cred,
                    "nota": ", ".join(sorted(candidatas, key=int)),
                })
        for num in sorted(casadas):
            achadas.add(num)
            conta = _conta_partida(row[COL_CONTA])
            linhas.append({
                "nota": por_nota[num]["nota"], "cliente": por_nota[num]["cliente"],
                "cond": por_nota[num]["cond"], "total_nf": por_nota[num]["total"],
                "data": _txt(row[COL_DATA]), "sequencia": _txt(row[COL_SEQ]),
                "lote": _txt(row[COL_LOTE]), "voucher": _txt(row[COL_VOUCHER]),
                "doc": _txt(row[COL_DOC]), "historico": _txt(row[COL_HIST]),
                "conta_partida": _txt(row[COL_CONTA]), "conta_num": conta,
                "debito": deb, "credito": cred,
                "ok": conta == CONTA_GOODCARD,
            })

    # Confere o valor: o total da nota no PDF precisa bater, no centavo, com a soma dos
    # créditos, com a soma dos débitos ou com alguma linha da contabilidade.
    divergencias: list[dict] = []
    for num in sorted(achadas):
        ls = [l for l in linhas if l["nota"].lstrip("0") == num]
        total = round(por_nota[num]["total"], 2)
        cred = round(sum(l["credito"] for l in ls), 2)
        deb = round(sum(l["debito"] for l in ls), 2)
        valores = {cred, deb} | {round(l["credito"] or l["debito"], 2) for l in ls}
        valor_ok = total in valores
        for l in ls:
            l["valor_ok"] = valor_ok
        if not valor_ok:
            divergencias.append({**por_nota[num], "credito": cred, "debito": deb})

    nao = [n for k, n in por_nota.items() if k not in achadas]
    return {"linhas": linhas, "nao_encontradas": nao, "divergencias_valor": divergencias,
            "so_contabilidade": so_contab, "cartao_fora_do_relatorio": cartao_fora}
