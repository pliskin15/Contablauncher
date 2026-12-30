"""
core/recibos.py
Conferência de Recibos: lê o PDF "Relatório de Recibos" e confere, no Razão da conta 1698
(Clientes a Receber), se cada recibo foi baixado com a conta partida que a condição de
pagamento exige (dinheiro → 6, cartão → 2157, Pix QrCode → 11...) e pelo valor certo.
Um recibo pode ter mais de uma forma de pagamento, e um título pode ser baixado em partes por
vários recibos: cada recibo é comparado só com os lançamentos dele.
Sem dependências de UI.
"""

from __future__ import annotations

import re
from itertools import combinations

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

CONTA_ADIANTAMENTO = 1703
MAX_COMBINAR = 12            # lançamentos do mesmo título testados em combinação

# Condição = uma ou mais formas entre o nome do cliente e "TOTAL :" (DIN. | DEP. xxx | CART. DEB. |
# CART. CRD. 5x ...). Recibo pago só com adiantamento sai sem condição.
_COND = (r"(?:DIN\.?|DEP\.\s*(?:PIX\s+\S+|\S+(?:\s+\S+){0,2}?)|CART\.\s*(?:DEB|CRD)\.?(?:\s*\d+x)?"
         r"|GOOD\S*|CHEQ\S*)")
_RE_COND = re.compile(_COND + r"(?=\s|$)", re.I)
_RE_CAB = re.compile(
    r"^(?P<filial>\d+)\s+(?P<recibo>\d+)\s+\d+\s+(?P<cod>\d+)\s+(?P<cliente>.+?)"
    r"(?:\s+(?P<cond>" + _COND + r"(?:\s+" + _COND + r")*))?"
    r"\s+TOTAL\s*:\s*(?P<total>\d{1,3}(?:\.\d{3})*,\d{2})\s*$", re.I
)
_NUM = r"\d{1,3}(?:\.\d{3})*,\d{2}"
# TIPO DOC SERIE RECEBIDO V.DOC JR.DOC JR.CART DESPESAS DINH CHEQUE CART.DEB CART.CRED DEPOSITO ANTECIPADO DEVCAR
_RE_DOC = re.compile(
    r"^(?P<tipo>[A-Z]{2,4})\s+(?P<doc>\d+)\s+(?P<serie>\d+)\s+(?P<nums>(?:" + _NUM + r"\s*){12})$"
)
# Recibo de adiantamento: vai para a 1703, não baixa título. O resumo do fim do PDF também tem uma
# linha ANT, com só 9 valores.
_RE_ADIANT = re.compile(r"^ANT\s.*?(?:" + _NUM + r"\s*){12}$")
_RE_TOTAL_PDF = re.compile(r"^TOTAL\s+(?:" + _NUM + r"\s+){8}(" + _NUM + r")$")   # última linha do relatório
_RE_EMISSAO = re.compile(r"DATA EMISSAO\s*:\s*(\d{2}/\d{2}/\d{4})")
_RE_CHAVE_DOC = re.compile(r"^\s*(\d+)\s*-\s*(\d+)\s*$")
_RE_CHAVE_HIST = re.compile(r"\bREC\.?\s*DUPL?\.?\s*NR\.?\s*(\d+)\s*-\s*(\d+)")
_RE_HIST_RECEBIMENTO = re.compile(r"^\s*(?:PARTE\s+)?(?:REC\.|RECEBIMENTO)")


def _brl(s: str) -> float:
    return float(s.replace(".", "").replace(",", "."))


def regra_da_condicao(cond: str) -> tuple[frozenset[int], str] | None:
    """(contas partida aceitas, rótulo) para a condição do recibo; None se não houver regra."""
    c = (cond or "").upper().strip()
    for padrao, contas, rotulo in REGRAS_CONDICAO:
        if re.match(padrao, c):
            return contas, rotulo
    return None


def _formas(cond: str, cols: list[float]) -> list[dict]:
    """Formas de pagamento do documento, pelas colunas do PDF (DINH ... DEVCAR) que têm valor.
    Cada uma: {"rotulo", "contas", "valor"}; contas vazias = forma sem regra."""
    din, cheque, deb, cred, dep, ant, devcar = cols
    regras = [r for r in map(regra_da_condicao, _RE_COND.findall(cond)) if r]
    cartao = [r for r in regras if r[1] in ("Cartão", "GoodCard")] or [(frozenset({2157}), "Cartão")]
    deposito = [r for r in regras if r[1].startswith(("Pix", "Dep"))]
    out = []
    for valor, rs in [
        (din, [(frozenset({6}), "Dinheiro")]), (cheque, [(frozenset(), "Cheque")]),
        (deb + cred, cartao), (dep, deposito or [(frozenset(), "Depósito")]),
        (ant, [(frozenset({CONTA_ADIANTAMENTO}), "Adiantamento")]), (devcar, [(frozenset(), "Dev. cartão")]),
    ]:
        if valor > TOL / 2:
            out.append({"rotulo": " / ".join(dict.fromkeys(r[1] for r in rs)),
                        "contas": frozenset().union(*(r[0] for r in rs)), "valor": round(valor, 2)})
    return out


def ler_recibos(pdf_path: str) -> list[dict]:
    """Um item por documento (DPP) baixado, com os dados do recibo a que pertence. Recibo de
    adiantamento vira um item de tipo "ANT", sem documento."""
    return ler_relatorio(pdf_path)[0]


def ler_relatorio(pdf_path: str) -> tuple[list[dict], float | None]:
    """(itens de `ler_recibos`, total geral impresso no fim do PDF ou None)."""
    import pdfplumber

    itens: list[dict] = []
    data, atual, total_pdf = "", None, None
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
                        "filial": m["filial"], "recibo": m["recibo"], "cliente": m["cliente"].strip(),
                        "cond": re.sub(r"\s+", " ", (m["cond"] or "ADIANTAMENTO").upper()).strip(),
                        "total_recibo": _brl(m["total"]), "data": data,
                    }
                    continue
                m = _RE_DOC.match(linha)
                if m and atual:
                    n = [_brl(x) for x in re.findall(_NUM, m["nums"])]
                    itens.append({
                        **atual, "tipo": m["tipo"], "doc": m["doc"], "serie": m["serie"],
                        "recebido": n[0], "valor_doc": n[1], "juros": n[2],
                        "acrescimos": round(n[2] + n[3] + n[4], 2), "formas": _formas(atual["cond"], n[5:]),
                    })
                    continue
                if _RE_ADIANT.match(linha) and atual:
                    itens.append({
                        **atual, "tipo": "ANT", "doc": "", "serie": "", "recebido": atual["total_recibo"],
                        "valor_doc": atual["total_recibo"], "juros": 0.0, "acrescimos": 0.0, "formas": [],
                    })
                    continue
                m = _RE_TOTAL_PDF.match(linha)
                if m:
                    total_pdf = _brl(m[1])
    return itens, total_pdf


def _chave_razao(doc, hist) -> tuple[str, str] | None:
    m = _RE_CHAVE_DOC.match(_txt(doc)) or _RE_CHAVE_HIST.search(_txt(hist).upper())
    return (m[1].lstrip("0"), m[2]) if m else None


def _filiais_do_razao(df) -> set[str]:
    """Filiais do cabeçalho do Razão ("FILIAL | 35"); vazio se não houver cabeçalho."""
    return {str(int(_num(row[1]))) for _, row in df.iterrows()
            if _txt(row[0]).upper() == "FILIAL" and _num(row[1]) > 0}


def _titulo_da_filial(doc: str, filiais: set[str]) -> bool:
    """O número do título é a filial que o emitiu + 8 ou 9 dígitos (35001490442, 1603129338)."""
    d = doc.lstrip("0")
    return any(d.startswith(f) and len(d) - len(f) in (8, 9) for f in filiais)


def _formas_do_recibo(r: dict) -> list[dict]:
    if r.get("formas"):
        return r["formas"]
    regra = regra_da_condicao(r["cond"])
    return [{"rotulo": regra[1] if regra else "Sem regra",
             "contas": regra[0] if regra else frozenset(), "valor": r["recebido"]}]


def _soma(ls) -> float:
    return round(sum(l["credito"] for l in ls), 2)


def _valor_ok(r: dict, ls) -> bool:
    return any(abs(_soma(ls) - v) <= TOL for v in (r["valor_doc"], r["recebido"]))


def _conta_ok(r: dict, ls) -> bool:
    """Todo lançamento numa conta esperada e toda forma de pagamento com lançamento."""
    formas = _formas_do_recibo(r)
    contas = {l["conta_num"] for l in ls}
    return all(contas & f["contas"] for f in formas) and contas <= frozenset().union(*(f["contas"] for f in formas))


def _divisao_ok(r: dict, ls) -> bool:
    """Pagamento misto: o valor em cada conta bate com a coluna do PDF, que pode incluir os juros."""
    formas = _formas_do_recibo(r)
    if len(formas) < 2 or any(a["contas"] & b["contas"] for a, b in combinations(formas, 2)):
        return True
    folga = r.get("acrescimos", r["juros"])
    return all(f["valor"] - folga - TOL <= _soma(l for l in ls if l["conta_num"] in f["contas"]) <= f["valor"] + TOL
               for f in formas)


def _distribuir(recibos: list[dict], lancs: list[dict]) -> tuple[list[list[dict]], list[dict]]:
    """Reparte os lançamentos de um título entre os recibos que o baixaram, do casamento mais certo
    ao menos certo. Retorna (lançamentos de cada recibo, lançamentos que sobraram)."""
    livres = list(lancs)
    achados: list[list[dict]] = [[] for _ in recibos]

    def combinacao(r, cands, aceita):
        cands = cands[:MAX_COMBINAR]
        for n in range(1, len(cands) + 1):
            for c in combinations(cands, n):
                if aceita(r, c):
                    return list(c)
        return []

    def exata(r, cands):
        return combinacao(r, cands, lambda r, c: _valor_ok(r, c) and _conta_ok(r, c) and _divisao_ok(r, c))

    def so_valor(r, cands):
        return combinacao(r, cands, _valor_ok)

    def so_conta(r, cands):
        contas = frozenset().union(*(f["contas"] for f in _formas_do_recibo(r)))
        return [l for l in cands if l["conta_num"] in contas]

    def resto(r, cands):
        return cands

    for regra, mesma_data in [(exata, True), (exata, False), (so_valor, True), (so_conta, True),
                              (so_valor, False), (resto, True), (so_conta, False), (resto, False)]:
        for i, r in enumerate(recibos):
            if achados[i]:
                continue
            cands = [l for l in livres if not mesma_data or l["data"] == r["data"]]
            achados[i] = regra(r, cands)
            usados = {id(l) for l in achados[i]}
            livres = [l for l in livres if id(l) not in usados]
    return achados, livres


def cruzar_recibos(recibos: list[dict], caminho_razao: str) -> dict:
    """
    Razão da conta 1698: o recibo é o crédito cujo DOC. NRO. é "<doc>-<série>".
    Retorna {"linhas", "sem_lancamento", "outras_filiais", "adiantamentos", "so_contabilidade", "sem_regra"}.
    - linhas: um item por recibo lançado, com `status` = "ok" | "conta" | "valor" | "conta_valor"
      e `data_ok` (lançado na data do recibo).
    - sem_lancamento: recibos do PDF sem nenhum crédito no Razão.
    - outras_filiais: recibos de títulos emitidos por outra filial, que ficam no Razão dela.
    - adiantamentos: recibos de adiantamento (conta 1703), que não passam pela 1698.
    - so_contabilidade: créditos de recebimento no Razão sem recibo no PDF, com `motivo`.
    - sem_regra: recibos com forma de pagamento sem conta definida (ficam em `linhas`).
    """
    df = _ler_razao(caminho_razao)
    filiais = _filiais_do_razao(df)
    adiantamentos = [r for r in recibos if r["tipo"] == "ANT"]
    por_titulo: dict[tuple[str, str], list[dict]] = {}
    for r in recibos:
        if r["tipo"] != "ANT":
            por_titulo.setdefault((r["doc"].lstrip("0"), r["serie"]), []).append(r)

    lancs: dict[tuple[str, str], list[dict]] = {}
    extras: list[dict] = []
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
        if chave and chave in por_titulo:
            lancs.setdefault(chave, []).append(item)
        elif _RE_HIST_RECEBIMENTO.match(item["historico"].upper()):
            extras.append(item)

    linhas, nao, outras, sem_regra = [], [], [], []
    for chave, rs in por_titulo.items():
        achados, sobra = _distribuir(rs, lancs.get(chave, []))
        extras += [l for l in sobra if _RE_HIST_RECEBIMENTO.match(l["historico"].upper())]
        for r, ls in zip(rs, achados):
            if not ls:
                fora = bool(filiais) and not _titulo_da_filial(r["doc"], filiais)
                (outras if fora else nao).append(r)
                continue
            formas = _formas_do_recibo(r)
            conta_ok = _conta_ok(r, ls)
            valor_ok = _valor_ok(r, ls) and (not conta_ok or _divisao_ok(r, ls))
            item = {
                **r, "forma": " + ".join(f["rotulo"] for f in formas),
                "contas_esperadas": sorted(frozenset().union(*(f["contas"] for f in formas))),
                "contas_lancadas": sorted({l["conta_num"] for l in ls if l["conta_num"] is not None}),
                "credito": _soma(ls), "conta_ok": conta_ok, "valor_ok": valor_ok,
                "status": ("ok" if conta_ok and valor_ok else "conta" if valor_ok
                           else "valor" if conta_ok else "conta_valor"),
                "data_ok": all(l["data"] == r["data"] for l in ls), "lancamentos": ls,
            }
            linhas.append(item)
            if any(not f["contas"] for f in formas):
                sem_regra.append(item)

    # Por que o crédito não tem recibo: a filial da conta partida que nunca aparece nos recibos
    # conferidos é outra loja; conta que não é de recibo é crédito de cliente, garantia ou banco.
    fil = lambda l: l["conta_partida"].split("-")[0].strip()
    filiais_recibos = {fil(l) for x in linhas if x["status"] == "ok" for l in x["lancamentos"]}
    contas_recibo = frozenset({CONTA_ADIANTAMENTO}).union(*(c for _, c, _ in REGRAS_CONDICAO))
    for l in extras:
        l["motivo"] = ("outra_filial" if filiais_recibos and fil(l) not in filiais_recibos
                       else "verificar" if l["conta_num"] in contas_recibo else "nao_recibo")
    return {"linhas": linhas, "sem_lancamento": nao, "outras_filiais": outras,
            "adiantamentos": adiantamentos, "so_contabilidade": extras, "sem_regra": sem_regra}
