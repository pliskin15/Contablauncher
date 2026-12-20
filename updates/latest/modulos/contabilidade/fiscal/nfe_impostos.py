"""
fiscal/nfe_impostos.py — leitura fiscal da NF-e (Consulta NF-e – Impostos), sem tela e sem rede.

Veio do ZMP-Consultas (src/lib/nfe.ts, tabelaNcm.ts, tabelaCodigos.ts, cd.ts, cte.ts), refeito em Python:

    ler_nfe(xml)              — itens (ICMS %, desonerado, NCM, O/CST, CFOP, IPI), totais, duplicatas,
                                resumo por alíquota (4% em destaque) e conferência itens x totais
    buscar_aliquota(tipi,ncm) — alíquota de IPI da TIPI, dizendo se achou o NCM exato ou só o grupo
    buscar_codigo(cods, dias) — código de vencimento pelas parcelas (30/60/90…), exato ou aproximado
    cd_da_nota(nfe, cds)      — CD pelo CNPJ do destinatário (ou do emitente)
    frete_prioritario(fretes) — FOB > CIF > Terceiro, quando a nota está em mais de um CT-e
    exportar_excel(...)       — planilha com itens, resumo, totais e duplicatas

Melhorias sobre o original: a alíquota da TIPI achada só pelo grupo do NCM aparece como aproximada
(antes parecia exata), o resumo traz todas as alíquotas e não só "4% x demais", e a soma dos itens é
conferida com os totais da nota.
"""
from __future__ import annotations

import re
from datetime import date

from lxml import etree

TOLERANCIA = 0.02                       # R$ na conferência soma dos itens x totais da nota


class NFeErro(ValueError):
    pass


# ── XML sem depender do namespace ────────────────────────────────────────────

def _nome(el) -> str:
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def _filho(no, nome: str):
    if no is None:
        return None
    for f in no:
        if _nome(f) == nome:
            return f
    return None


def _desc(no, nome: str):
    """Primeiro descendente com esse nome (em qualquer nível)."""
    if no is None:
        return None
    for el in no.iter():
        if el is not no and _nome(el) == nome:
            return el
    return None


def _todos(no, nome: str) -> list:
    return [el for el in no.iter() if _nome(el) == nome] if no is not None else []


def _txt(no, nome: str) -> str:
    el = _desc(no, nome)
    return (el.text or "").strip() if el is not None else ""


def _num(v: str) -> float:
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def _data_iso(v: str) -> str:
    return v[:10] if v and re.match(r"\d{4}-\d{2}-\d{2}", v) else ""


def _dias(de: str, ate: str) -> int | None:
    try:
        return (date.fromisoformat(ate) - date.fromisoformat(de)).days
    except ValueError:
        return None


def _parte(no) -> dict:
    end = _desc(no, "enderEmit")
    if end is None:
        end = _desc(no, "enderDest")
    return {"nome": _txt(no, "xNome"), "cnpj": _txt(no, "CNPJ") or _txt(no, "CPF"),
            "uf": _txt(end, "UF") if end is not None else ""}


# ── leitura da NF-e ──────────────────────────────────────────────────────────

def _raiz(xml) -> etree._Element:
    if isinstance(xml, etree._Element):
        return xml
    if isinstance(xml, str):
        xml = xml.encode("utf-8")
    try:
        return etree.fromstring(xml, etree.XMLParser(resolve_entities=False, no_network=True,
                                                     remove_blank_text=True, huge_tree=True))
    except etree.XMLSyntaxError:
        raise NFeErro("O arquivo não é um XML válido.") from None


def _item(det) -> dict:
    prod, imposto = _filho(det, "prod"), _filho(det, "imposto")
    icms = _filho(imposto, "ICMS")
    ipi = _filho(imposto, "IPI")
    p_icms = _txt(icms, "pICMS")
    p_ipi, v_ipi = _num(_txt(ipi, "pIPI")), _num(_txt(ipi, "vIPI"))
    cst = _txt(icms, "CST") or _txt(icms, "CSOSN")
    return {
        "item": det.get("nItem") or "",
        "codigo": _txt(prod, "cProd"),
        "descricao": _txt(prod, "xProd"),
        "ncm": _txt(prod, "NCM"),
        "cest": _txt(prod, "CEST"),
        "cfop": _txt(prod, "CFOP"),
        "cst": (_txt(icms, "orig") + cst) if cst else "",
        "quantidade": _num(_txt(prod, "qCom")),
        "v_prod": _num(_txt(prod, "vProd")),
        "v_desc": _num(_txt(prod, "vDesc")),
        "v_bc": _num(_txt(icms, "vBC")),
        "p_icms": _num(p_icms) if p_icms else None,
        "v_icms": _num(_txt(icms, "vICMS")),
        "v_icms_deson": _num(_txt(icms, "vICMSDeson")),
        "v_bc_st": _num(_txt(icms, "vBCST")),
        "v_st": _num(_txt(icms, "vICMSST")),
        "p_ipi": p_ipi,
        "v_ipi": v_ipi,
        "ipi_destacado": p_ipi > 0 or v_ipi > 0,
    }


def _quatro(p: float | None) -> bool:
    return p is not None and abs(p - 4) < 0.0001


def ler_nfe(xml) -> dict:
    """Lê o XML da NF-e (nfeProc ou NFe). Levanta NFeErro com a mensagem para o usuário."""
    raiz = _raiz(xml)
    inf = _desc(raiz, "infNFe") if _nome(raiz) != "infNFe" else raiz
    ide = _filho(inf, "ide")
    if inf is None or ide is None:
        if _desc(raiz, "infCte") is not None:
            raise NFeErro("Este XML é de um CT-e. Abra-o na Consulta CT-e.")
        raise NFeErro("Este XML não parece ser uma NF-e (bloco de identificação não encontrado).")
    emissao = _data_iso(_txt(ide, "dhEmi") or _txt(ide, "dEmi"))
    if not emissao:
        raise NFeErro("A data de emissão não foi encontrada no XML.")
    dets = [f for f in inf if _nome(f) == "det"]
    if not dets:
        raise NFeErro("Nenhum item foi encontrado no XML.")
    itens = [_item(d) for d in dets]

    tot = _desc(_filho(inf, "total"), "ICMSTot")
    t = lambda nome: _num(_txt(tot, nome))       # noqa: E731
    totais = {
        "v_bc": t("vBC"), "v_icms": t("vICMS"), "v_icms_deson": t("vICMSDeson"), "v_bc_st": t("vBCST"),
        "v_st": t("vST"), "v_prod": t("vProd"), "v_frete": t("vFrete"), "v_seg": t("vSeg"),
        "v_desc": t("vDesc"), "v_ipi": t("vIPI"), "v_pis": t("vPIS"), "v_cofins": t("vCOFINS"),
        "v_outro": t("vOutro"), "v_nf": t("vNF"),
        "v_pis_st": sum(_num(_txt(_desc(d, "PISST"), "vPIS")) for d in dets),
        "v_cofins_st": sum(_num(_txt(_desc(d, "COFINSST"), "vCOFINS")) for d in dets),
    }

    duplicatas = []
    for i, dup in enumerate(_todos(_filho(inf, "cobr"), "dup")):
        venc = _data_iso(_txt(dup, "dVenc"))
        duplicatas.append({"numero": _txt(dup, "nDup") or str(i + 1), "vencimento": venc,
                           "valor": _num(_txt(dup, "vDup")), "dias": _dias(emissao, venc)})

    transp = _filho(inf, "transp")
    prot = _desc(raiz, "infProt")
    chave = re.sub(r"\D", "", inf.get("Id") or "") or _txt(prot, "chNFe")
    return {
        "chave": chave,
        "numero": _txt(ide, "nNF"),
        "serie": _txt(ide, "serie"),
        "natureza": _txt(ide, "natOp"),
        "data_emissao": emissao,
        "emitente": _parte(_filho(inf, "emit")),
        "destinatario": _parte(_filho(inf, "dest")),
        "mod_frete": _txt(transp, "modFrete"),
        "transportadora": _txt(_filho(transp, "transporta"), "xNome"),
        "itens": itens,
        "resumo": resumo_por_aliquota(itens),
        "totais": totais,
        "duplicatas": duplicatas,
        "conferencia": conferir_totais(itens, totais),
        "protocolo": _txt(prot, "nProt"),
        "status": _txt(prot, "cStat"),
        "motivo": _txt(prot, "xMotivo"),
    }


def resumo_por_aliquota(itens: list[dict]) -> dict:
    """Base e desonerado em '4%' x 'demais' (como na planilha antiga) e por cada alíquota de ICMS."""
    r = {"base_4": 0.0, "deson_4": 0.0, "base_demais": 0.0, "deson_demais": 0.0, "por_aliquota": []}
    grupos: dict[float | None, dict] = {}
    for it in itens:
        lado = "4" if _quatro(it["p_icms"]) else "demais"
        r[f"base_{lado}"] += it["v_bc"]
        r[f"deson_{lado}"] += it["v_icms_deson"]
        g = grupos.setdefault(it["p_icms"], {"aliquota": it["p_icms"], "itens": 0, "base": 0.0,
                                             "icms": 0.0, "desonerado": 0.0})
        g["itens"] += 1
        g["base"] += it["v_bc"]
        g["icms"] += it["v_icms"]
        g["desonerado"] += it["v_icms_deson"]
    r["por_aliquota"] = sorted(grupos.values(), key=lambda g: -1 if g["aliquota"] is None else g["aliquota"],
                               reverse=True)
    return r


def conferir_totais(itens: list[dict], totais: dict) -> list[str]:
    """Diferenças entre a soma dos itens e os totais da nota (lista vazia = bate)."""
    pares = (("Valor dos produtos", "v_prod", "v_prod"), ("Base de cálculo ICMS", "v_bc", "v_bc"),
             ("Valor do ICMS", "v_icms", "v_icms"), ("ICMS desonerado", "v_icms_deson", "v_icms_deson"),
             ("Valor do IPI", "v_ipi", "v_ipi"), ("Descontos", "v_desc", "v_desc"))
    out = []
    for rot, ci, ct in pares:
        soma = sum(i[ci] for i in itens)
        if abs(soma - totais[ct]) > TOLERANCIA:
            out.append(f"{rot}: itens somam {brl(soma)}, total da nota {brl(totais[ct])}")
    return out


# ── TIPI ─────────────────────────────────────────────────────────────────────

def _digitos(v) -> str:
    return re.sub(r"\D", "", str(v if v is not None else ""))


def buscar_aliquota(tipi: dict | None, ncm: str) -> dict | None:
    """{'aliquota': número ou 'NT', 'ncm': NCM achado na tabela, 'exato': bool} ou None.
    Sem o NCM completo, usa o grupo mais próximo (7, 6… 2 dígitos) e marca exato=False."""
    if not tipi:
        return None
    d = _digitos(ncm)
    for n in range(len(d), 1, -1):
        v = tipi.get(d[:n])
        if v is not None:
            return {"aliquota": v, "ncm": d[:n], "exato": n == len(d)}
    return None


def texto_aliquota(r: dict | None) -> str:
    if r is None:
        return "—"
    a = r["aliquota"]
    txt = a if isinstance(a, str) else f"{a:.2f}%".replace(".", ",")
    return txt if r["exato"] else f"{txt} (grupo {r['ncm']})"


def _para_numero(v) -> float | None:
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v if v is not None else "").replace("%", "").strip()
    if not s:
        return None
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def montar_tipi(linhas: list[list]) -> dict:
    """Linhas da planilha → {ncm: alíquota | 'NT'}.
    Modelo TIPI da Receita: A = NCM, B = EX, D = alíquota (linhas com EX são ignoradas).
    Planilha simples: A = NCM, B = alíquota (0,1 vira 10%)."""
    tipi_receita = any(len(l) > 3 and re.search(r"al[ií]quota", str(l[3] or ""), re.I) for l in linhas)
    out: dict = {}
    for l in linhas:
        l = list(l) + [None] * 4
        if tipi_receita and str(l[1] or "").strip():
            continue
        ncm = _digitos(l[0])
        if len(ncm) in (3, 7):              # zero da frente perdido no Excel
            ncm = "0" + ncm
        if len(ncm) < 4:
            continue
        bruto = l[3] if tipi_receita else l[1]
        if isinstance(bruto, str) and bruto.strip().upper() == "NT":
            out[ncm] = "NT"
            continue
        a = _para_numero(bruto)
        if a is None:
            continue
        if not tipi_receita and 0 < a < 1 and isinstance(bruto, float):
            a *= 100
        out[ncm] = round(a, 2)
    if not out:
        raise NFeErro("Nenhuma linha válida. Use a planilha TIPI (NCM na coluna A e alíquota na coluna D).")
    return out


# ── códigos de vencimento ────────────────────────────────────────────────────

def montar_codigos(linhas: list[list]) -> list[dict]:
    """Coluna A = código, coluna B = descrição com os dias (ex.: '30/60/90 DD')."""
    out = []
    for l in linhas:
        l = list(l) + [None, None]
        codigo, descricao = str(l[0] if l[0] is not None else "").strip(), str(l[1] or "").strip()
        if isinstance(l[0], float) and l[0].is_integer():
            codigo = str(int(l[0]))
        dias = [int(x) for x in re.findall(r"\d+", descricao)]
        if codigo and dias:
            out.append({"codigo": codigo, "descricao": descricao, "dias": dias})
    if not out:
        raise NFeErro("Nenhuma linha válida. Coluna A = código, coluna B = dias (ex.: 30/60/90).")
    return out


def buscar_codigo(codigos: list[dict] | None, dias: list[int | None]) -> dict | None:
    """Código cujos dias batem com os das duplicatas. Sem igual, o mais próximo (mesmo nº de parcelas e
    menor diferença; se não houver, prazo médio mais próximo), com aproximado=True."""
    d = [x for x in dias if x is not None]
    if not codigos or not d:
        return None
    exato = next((c for c in codigos if c["dias"] == d), None)
    if exato:
        return {**exato, "aproximado": False}
    mesmos = [c for c in codigos if len(c["dias"]) == len(d)]
    if mesmos:
        melhor = min(mesmos, key=lambda c: sum(abs(x - y) for x, y in zip(c["dias"], d)))
    else:
        media = sum(d) / len(d)
        melhor = min(codigos, key=lambda c: abs(sum(c["dias"]) / len(c["dias"]) - media))
    return {**melhor, "aproximado": True}


# ── CD e frete ───────────────────────────────────────────────────────────────

# CD por CNPJ (tabela do ZMP). O admin pode trocar pela tabela 'cds' do Supabase.
CDS_PADRAO: dict[str, str] = {
    "40181191000150": "18", "40181191000230": "23", "22763502002827": "25", "22763502001774": "28",
    "22763502002908": "29", "02889790000133": "53", "48460994000155": "54", "22763502002312": "50",
    "50727249000171": "74", "22763502003394": "75", "50816858000105": "76", "21597211000395": "76",
    "45882223000168": "92", "22763502001189": "40", "22763502009244": "93", "50778276000173": "96",
    "21597211000123": "80",
}


def cd_da_nota(nfe: dict, cds: dict | None = None) -> str | None:
    """CD pelo CNPJ do destinatário; se não achar, pelo do emitente (nota de saída do CD)."""
    tabela = cds or CDS_PADRAO
    for parte in ("destinatario", "emitente"):
        cd = tabela.get(_digitos(nfe[parte]["cnpj"]))
        if cd:
            return cd
    return None


def frete_prioritario(fretes) -> str | None:
    """Nota em mais de um CT-e: FOB prevalece; sem FOB, CIF; por último, Terceiro."""
    fretes = set(fretes)
    for f in ("FOB", "CIF", "Terceiro"):
        if f in fretes:
            return f
    return None


# ── formatação e exportação ──────────────────────────────────────────────────

def brl(v: float) -> str:
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def data_br(iso: str) -> str:
    return "/".join(reversed(iso.split("-"))) if iso and len(iso) == 10 else (iso or "—")


def exportar_excel(nfe: dict, caminho: str, tipi: dict | None = None, codigos: list | None = None,
                   cd: str | None = None, frete: str | None = None, st: dict | None = None) -> None:
    """st: o cálculo de ICMS ST da tela ({regra, mva, colunas, total}), vira a aba "ICMS ST"."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    wb = Workbook()
    neg, fundo = Font(bold=True), PatternFill("solid", fgColor="DDE7F0")

    def cab(ws, titulos):
        ws.append(titulos)
        for c in ws[ws.max_row]:
            c.font, c.fill = neg, fundo

    ws = wb.active
    ws.title = "Nota"
    for rot, v in (("Nota", nfe["numero"]), ("Série", nfe["serie"]), ("Emissão", data_br(nfe["data_emissao"])),
                   ("Chave", nfe["chave"]), ("Natureza", nfe["natureza"]), ("Emitente", nfe["emitente"]["nome"]),
                   ("CNPJ emitente", nfe["emitente"]["cnpj"]), ("Destinatário", nfe["destinatario"]["nome"]),
                   ("CNPJ destinatário", nfe["destinatario"]["cnpj"]), ("CD", cd or "Não identificado"),
                   ("Frete (CT-e)", frete or "—")):
        ws.append([rot, v])
        ws.cell(ws.max_row, 1).font = neg
    ws.append([])
    cab(ws, ["Totais", "Valor"])
    rot_tot = (("Base de cálculo ICMS", "v_bc"), ("Valor do ICMS", "v_icms"), ("ICMS desonerado", "v_icms_deson"),
               ("Base de cálculo ICMS ST", "v_bc_st"), ("Valor do ICMS ST", "v_st"), ("Valor dos produtos", "v_prod"),
               ("Frete", "v_frete"), ("Seguro", "v_seg"), ("Descontos", "v_desc"), ("Outras despesas", "v_outro"),
               ("Valor do IPI", "v_ipi"), ("Valor do PIS", "v_pis"), ("Valor da COFINS", "v_cofins"),
               ("Valor do PIS-ST", "v_pis_st"), ("Valor da COFINS-ST", "v_cofins_st"), ("Valor total da nota", "v_nf"))
    for rot, k in rot_tot:
        ws.append([rot, round(nfe["totais"][k], 2)])
    ws.append([])
    cab(ws, ["Resumo", "Valor"])
    r = nfe["resumo"]
    for rot, k in (("Base de cálculo 4%", "base_4"), ("Desonerado 4%", "deson_4"),
                   ("Base de cálculo demais", "base_demais"), ("Desonerado demais", "deson_demais")):
        ws.append([rot, round(r[k], 2)])
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 50

    wi = wb.create_sheet("Itens")
    cab(wi, ["Item", "Código", "Descrição", "NCM", "O/CST", "CFOP", "Valor produto", "Desconto", "Base ICMS",
             "ICMS %", "Valor ICMS", "Desonerado", "IPI %", "Valor IPI", "TIPI", "TIPI exata"])
    for it in nfe["itens"]:
        a = buscar_aliquota(tipi, it["ncm"])
        wi.append([it["item"], it["codigo"], it["descricao"], it["ncm"], it["cst"], it["cfop"], it["v_prod"],
                   it["v_desc"], it["v_bc"], it["p_icms"], it["v_icms"], it["v_icms_deson"], it["p_ipi"],
                   it["v_ipi"], a["aliquota"] if a else None, ("sim" if a["exato"] else f"grupo {a['ncm']}") if a else None])
    for col, w in zip("ABCDEFGHIJKLMNOP", (6, 12, 44, 11, 7, 7, 14, 11, 14, 8, 12, 12, 7, 11, 8, 12)):
        wi.column_dimensions[col].width = w

    wa = wb.create_sheet("Por alíquota")
    cab(wa, ["ICMS %", "Itens", "Base", "ICMS", "Desonerado"])
    for g in r["por_aliquota"]:
        wa.append([g["aliquota"], g["itens"], round(g["base"], 2), round(g["icms"], 2), round(g["desonerado"], 2)])

    wd = wb.create_sheet("Duplicatas")
    c = buscar_codigo(codigos, [d["dias"] for d in nfe["duplicatas"]])
    if c:
        wd.append(["Código de vencimento", c["codigo"], c["descricao"] + (" (aproximado)" if c["aproximado"] else "")])
        wd.append([])
    cab(wd, ["Duplicata", "Vencimento", "Valor", "Dias após emissão"])
    for d in nfe["duplicatas"]:
        wd.append([d["numero"], data_br(d["vencimento"]), d["valor"], d["dias"]])

    if st and st["colunas"]:
        from fiscal.calculo_st import LINHAS
        ws_st = wb.create_sheet("ICMS ST")
        ws_st.append(["Estado", f"{st['regra'].uf} — {st['regra'].nome}"])
        ws_st.append(["MVA original (%)", st["mva"]])
        ws_st.append(["Regra", st["regra"].descricao])
        ws_st.append([])
        cab(ws_st, ["Campo"] + [f"{c['aliquota']:g}%" for c in st["colunas"]] + ["Total"])
        for rot, k, somavel, pct, dest in LINHAS:
            tot = round(st["total"][k], 4) if (somavel or k == "indice") else None
            ws_st.append([rot] + [round(c[k], 4 if pct else 2) for c in st["colunas"]] + [tot])
            if dest:
                for cel in ws_st[ws_st.max_row]:
                    cel.font = neg
        ws_st.column_dimensions["A"].width = 20
    wb.save(caminho)
