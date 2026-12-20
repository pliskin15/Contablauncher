"""
fiscal/calculo_st.py — ICMS ST a recolher sobre uma NF-e de entrada, pela regra de cada estado.

Veio do ZMP-Consultas (src/lib/calculoST.ts), que tirou as regras da planilha "Memória de Cálculo ST"
(uma aba por estado). O cálculo é separado por alíquota de ICMS da nota (12%, 7%, 4%…):

    base         = produtos − desconto − desonerado (se o estado usa) + IPI
    MVA ajustado = ((1 + MVA) × (1 − alíq. interestadual) / (1 − alíq. interna)) − 1
    débito ST    = (base + base × MVA ajustado) × alíq. interna
    presumido    = (produtos [− desconto, se o estado usa]) × alíq. interestadual
    ST a recolher = débito − presumido;  índice = ST / base;  total da NF = base + ST

Não é o ST das Importações (importacao_regras.py), que parte da DI em PDF.
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Callable


@dataclass(frozen=True)
class RegraUF:
    uf: str
    nome: str
    interna: Callable[[float], float]   # alíquota interna do destino, pela interestadual da nota
    usa_desonerado: bool                # o desonerado sai da base?
    presumido_menos_desconto: bool      # presumido sobre (produtos − desconto)? senão só produtos
    descricao: str


REGRAS: list[RegraUF] = [
    RegraUF("AM", "Amazonas", lambda _a: 20, True, False, "Interna 20%; desonerado sai da base; presumido sobre produtos"),
    RegraUF("RR", "Roraima", lambda _a: 20, True, False, "Interna 20%; desonerado sai da base; presumido sobre produtos"),
    RegraUF("AP", "Amapá", lambda _a: 18, True, False, "Interna 18%; desonerado sai da base; presumido sobre produtos"),
    RegraUF("PA", "Pará", lambda _a: 19, True, True,
            "Interna 19%; desonerado sai da base; presumido sobre produtos − desconto"),
    RegraUF("MA", "Maranhão", lambda _a: 23, True, True,
            "Interna 23%; desonerado sai da base; presumido sobre produtos − desconto"),
    RegraUF("MT", "Mato Grosso", lambda a: 20 if a >= 12 else 17, False, True,
            "Interna 20% (nota a 12%) ou 17% (7% e 4%); desonerado fica na base; presumido sobre produtos − desconto"),
]
POR_UF = {r.uf: r for r in REGRAS}
MVA_PADRAO = 71.78

# (rótulo, chave, somável no total, é percentual, destaque)
LINHAS = [
    ("% ICMS (origem)", "aliquota", False, True, False),
    ("Alíquota interna", "interna", False, True, False),
    ("MVA ajustado", "mva_ajustado", False, True, False),
    ("Vl total produtos", "v_prod", True, False, False),
    ("Desconto", "desconto", True, False, False),
    ("Desonerado", "desonerado", True, False, False),
    ("IPI", "ipi", True, False, False),
    ("Base", "base", True, False, False),
    ("MVA", "mva", True, False, False),
    ("Base + MVA", "base_mva", True, False, False),
    ("Débito ST", "debito", True, False, False),
    ("ICMS presumido", "presumido", True, False, False),
    ("ST a recolher", "st", True, False, True),
    ("Índice", "indice", False, True, False),
    ("Total da NF", "total_nf", True, False, True),
]


def mva_ajustado(mva_original: float, aliq_inter: float, interna: float) -> float:
    return ((1 + mva_original / 100) * (1 - aliq_inter / 100)) / (1 - interna / 100) * 100 - 100


def calcular(itens: list[dict], regra: RegraUF, mva_original: float) -> list[dict]:
    """Uma coluna por alíquota de ICMS da nota (maior primeiro). Item sem ICMS entra como 0%."""
    grupos: dict[float, list[dict]] = {}
    for it in itens:
        grupos.setdefault(it["p_icms"] or 0.0, []).append(it)
    out = []
    for aliq in sorted(grupos, reverse=True):
        lista = grupos[aliq]
        soma = lambda k: sum(i[k] for i in lista)       # noqa: E731
        interna = regra.interna(aliq)
        mva_aj = mva_ajustado(mva_original, aliq, interna)
        v_prod, desconto, ipi = soma("v_prod"), soma("v_desc"), soma("v_ipi")
        desonerado = soma("v_icms_deson") if regra.usa_desonerado else 0.0
        base = v_prod - desconto - desonerado + ipi
        mva = base * mva_aj / 100
        debito = (base + mva) * interna / 100
        presumido = ((v_prod - desconto) if regra.presumido_menos_desconto else v_prod) * aliq / 100
        st = debito - presumido
        out.append({"aliquota": aliq, "itens": len(lista), "interna": interna, "mva_ajustado": mva_aj,
                    "v_prod": v_prod, "desconto": desconto, "desonerado": desonerado, "ipi": ipi, "base": base,
                    "mva": mva, "base_mva": base + mva, "debito": debito, "presumido": presumido, "st": st,
                    "indice": st / base * 100 if base else 0.0, "total_nf": base + st})
    return out


def total(colunas: list[dict]) -> dict:
    """Coluna Total: soma o que é valor; o índice é recalculado sobre o total."""
    t = {k: sum(c[k] for c in colunas) for _r, k, somavel, _p, _d in LINHAS if somavel}
    t["indice"] = t["st"] / t["base"] * 100 if colunas and t["base"] else 0.0
    return t


def regra_padrao(uf_destino: str) -> RegraUF:
    """Estado do destinatário, se tiver regra; senão Amazonas."""
    return POR_UF.get((uf_destino or "").upper(), POR_UF["AM"])


def ler_mva(texto: str) -> float:
    """'71,78' / '71.78' / '71,78%' → 71.78. Levanta ValueError se não for número."""
    s = (texto or "").replace("%", "").strip()
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    v = float(s)
    if not 0 <= v < 1000:
        raise ValueError("MVA fora do intervalo")
    return v
