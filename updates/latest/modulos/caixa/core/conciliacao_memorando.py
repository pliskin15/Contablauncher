"""
core/conciliacao_memorando.py
Conciliação Memorando × Contabilidade (Razão Modelo I — Intervalo de Contas).
Portado do Prisma antigo (abrir_analise_memorando > executar_conciliacao).
Sem dependências de UI.
"""

from __future__ import annotations

import re
from datetime import datetime

import pandas as pd
from unidecode import unidecode

from core.livro_fiscal_logic import _linha_tem_cfop_excluido

import logging
log = logging.getLogger(__name__)

# Colunas do Razão Modelo I
COL_SEQ, COL_DOC, COL_HIST, COL_CONTA, COL_DEB, COL_CRED = 1, 4, 5, 7, 8, 9

CONTAS_VISTA = {417, 419, 421, 422}
CONTAS_PRAZO = {418, 420, 430}
CONTA_DEVOL  = 446
CONTA_PARTIDA_PRAZO = 1698
CONTA_PARTIDA_COLIG = 1022

FORMAS_PAGAMENTO = {
    6: "Dinheiro", 11: "Pix QrCode", 2074: "Pix Maquineta", 1698: "Venda a Prazo",
    1022: "Coligadas", 2157: "Cartão", 1253: "GoodCard", 1179: "Cartão Link",
    989: "Depósito", 1677: "Nota Fiscal Depósito", 1575: "Transitórias",
}
ALIAS_FORMA = {"Nota Fiscal Depósito": "Depósito", "GoodCard": "Cartão", "Cartão Link": "Cartão"}

# (forma na contabilidade, chave no memorando)
MAPA_FORMAS = [
    ("Dinheiro", "DINHEIRO"), ("Pix QrCode", "PIX"), ("Pix Maquineta", "PIX MAQUINETA"),
    ("Depósito", "DEPOSITO"), ("Cartão", "CARTÃO"),
]
TOL = 0.01


def fmt_brl(v) -> str:
    try:
        return f"R$ {float(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return "R$ 0,00"


# ─────────────────────────────────────────────────────────────────────────────
# LEITURA / HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _ler_razao(caminho: str) -> pd.DataFrame:
    try:
        return pd.read_excel(caminho, header=None, engine="xlrd")
    except Exception:
        return pd.read_excel(caminho, header=None)


def _txt(v) -> str:
    return "" if v is None or pd.isna(v) else str(v)


def _conta_partida(texto) -> int | None:
    s = "" if texto is None else str(texto)
    for padrao, flags in ((r"^\s*\d+\s*-\s*(\d{1,4})\b", 0), (r"\((\d{1,4})\)", 0),
                          (r"(?:CONTA|PARTIDA)\D*(\d{1,4})", re.I)):
        m = re.search(padrao, s, flags=flags)
        if m:
            return int(m.group(1))
    todos = re.findall(r"(\d{1,4})", s)
    return int(todos[-1]) if todos else None


def _num_bloco(texto) -> int | None:
    u = _txt(texto).upper()
    for padrao in (r"\((\d{3,4})\)", r"CONTA\s*(\d{3,4})", r"\b(\d{3,4})\s*-\s*"):
        m = re.search(padrao, u)
        if m:
            return int(m.group(1))
    return None


def _nf_por_1575(doc) -> str | None:
    m = re.search(r"(\d+)\s*-\s*(\d{3})\s*-?", str(doc))
    if not m:
        return None
    return "NFCE" if int(m.group(2)) < 25 else "NFS"


# ─────────────────────────────────────────────────────────────────────────────
# SUMARIZADORES DA CONTABILIDADE
# ─────────────────────────────────────────────────────────────────────────────

def sumarizar_por_forma_e_tipo(df: pd.DataFrame):
    """
    Créditos dos blocos 4xx por forma de pagamento e tipo (NFCE/NFS).
    Retorna (por_forma_total, por_forma_tipo, primeira_linha_419_422, linhas_por_forma_tipo).
    """
    por_forma_total: dict = {}
    por_forma_tipo: dict = {}
    primeira_linha: dict = {}
    linhas: dict = {}
    bloco_atual = None

    for _, row in df.iterrows():
        texto_bloco = (_txt(row[COL_CONTA]) + " " + _txt(row[COL_HIST])).upper()
        m = re.search(r"\b(4\d{2})\s*-", texto_bloco)
        if m:
            bloco_atual = int(m.group(1))

        valor = pd.to_numeric(row[COL_CRED], errors="coerce")
        if pd.isna(valor) or float(valor) == 0.0:
            continue
        linha_txt = " ".join(str(x) for x in row.values).upper()
        if _linha_tem_cfop_excluido(linha_txt):
            continue

        doc_raw, conta_txt = row[COL_DOC], row[COL_CONTA]
        conta_num = _conta_partida(conta_txt)
        texto_val = unidecode(_txt(conta_txt)).upper()

        if conta_num == 1575:
            tipo = _nf_por_1575(doc_raw) or "NFS"
        elif "COLIGADAS" in linha_txt or conta_num in (1022, 430):
            tipo = "NFS"
        elif conta_num == 989 or "DEPOSITO" in texto_val:
            tipo = "NFCE"
        else:
            toks = re.findall(r"\d+", str(doc_raw))
            tipo = "NFCE" if toks and 1 <= int(toks[-1]) <= 100 else "NFS"
        if conta_num == 1677:
            tipo = "NFS"

        forma_base = FORMAS_PAGAMENTO.get(conta_num, "Outros")
        forma = ALIAS_FORMA.get(forma_base, forma_base)
        valor = float(valor)
        seq = _txt(row[COL_SEQ]).strip() or "—"

        por_forma_total[forma] = por_forma_total.get(forma, 0.0) + valor
        por_forma_tipo.setdefault(forma, {"NFCE": 0.0, "NFS": 0.0})[tipo] += valor
        linhas.setdefault(forma, {}).setdefault(tipo, []).append({"valor": valor, "seq": seq})
        if bloco_atual in (419, 422) and forma not in primeira_linha:
            primeira_linha[forma] = (seq, valor)

    return por_forma_total, por_forma_tipo, primeira_linha, linhas


def listar_devolucoes_vista(df: pd.DataFrame) -> dict:
    """
    Lançamentos de devolução (bloco 446, DÉBITO) pagos em Dinheiro e em Cartão.
    Retorna {"dinheiro": [...], "cartao": [...]}, cada item {seq, doc, hist, valor}.
    """
    res: dict = {"dinheiro": [], "cartao": []}
    formas = {6: "dinheiro", 2157: "cartao", 1253: "cartao", 1179: "cartao"}
    bloco = False
    for _, row in df.iterrows():
        conta_txt = _txt(row[COL_CONTA]).upper()      # só a coluna de conta, nunca o histórico
        if re.search(r"\b446\b", conta_txt) and "DEVOLU" in conta_txt:
            bloco = True
            continue
        if bloco and ("TOTAL DEB" in conta_txt or "TOTAL CRED" in conta_txt):
            bloco = False
            continue
        if bloco and re.search(r"\b(417|418|419|420|421|422|430)\b", conta_txt):
            bloco = False
            continue
        if not bloco:
            continue
        valor = pd.to_numeric(row[COL_DEB], errors="coerce")
        if pd.isna(valor) or float(valor) == 0.0:
            continue
        forma = formas.get(_conta_partida(row[COL_CONTA]))
        if forma:
            res[forma].append({
                "seq":  _txt(row[COL_SEQ]).strip() or "—",
                "doc":  _txt(row[COL_DOC]).strip() or "—",
                "hist": " ".join(_txt(row[COL_HIST]).split()),
                "valor": float(valor),
            })
    return res


def sumarizar_devolucoes_vista(df: pd.DataFrame) -> dict:
    """Devoluções (bloco 446, DÉBITO) pagas em Dinheiro e em Cartão (totais)."""
    lanc = listar_devolucoes_vista(df)
    res = {"dinheiro": 0.0, "cartao": 0.0}
    for forma, itens in lanc.items():
        for it in itens:
            res[forma] += it["valor"]
    return res


def achar_lancamentos_diferenca(itens: list[dict], diferenca: float, max_itens: int = 4,
                                max_resultados: int = 3) -> list[list[dict]]:
    """
    Combinações de lançamentos cuja soma é igual (±1 centavo) à diferença. Procura primeiro
    um lançamento só, depois pares, trios... e para no menor tamanho que tiver resposta.
    """
    from itertools import combinations
    alvo = round(abs(diferenca) * 100)
    cents = [round(it["valor"] * 100) for it in itens]
    if len(itens) > 40:
        max_itens = min(max_itens, 3)             # evita explosão combinatória
    for k in range(1, min(max_itens, len(itens)) + 1):
        achados = [[itens[i] for i in idx] for idx in combinations(range(len(itens)), k)
                   if abs(sum(cents[i] for i in idx) - alvo) <= 1]
        if achados:
            return achados[:max_resultados]
    return []


def calcular_notas_nfs(df: pd.DataFrame) -> float:
    """Total de Notas Fiscais (à vista + a prazo) na contabilidade: DOC > 100 ou conta 1253/1179."""
    total = 0.0
    bloco = None
    for _, row in df.iterrows():
        texto_bloco = (_txt(row[COL_CONTA]) + " " + _txt(row[COL_HIST])).upper()
        if any(x in texto_bloco for x in ("VENDA", "DEVOLU", "CONTA ")):
            nb = _num_bloco(texto_bloco)
            if nb in (CONTAS_VISTA | CONTAS_PRAZO | {CONTA_DEVOL}):
                bloco = nb
                continue
        if bloco is None or bloco == CONTA_DEVOL:
            continue
        cp_txt = _txt(row[COL_CONTA]).upper()
        if "TOTAL DEB" in cp_txt or "TOTAL CRED" in cp_txt:
            continue
        valor = pd.to_numeric(row[COL_CRED], errors="coerce")
        if pd.isna(valor) or float(valor) == 0.0:
            continue
        conta_partida = _conta_partida(row[COL_CONTA])
        if conta_partida in (1253, 1179):
            eh_nota = True
        else:
            toks = re.findall(r"\d+", str(row[COL_DOC]))
            eh_nota = bool(toks) and not (1 <= int(toks[-1]) <= 100)
        if eh_nota and bloco in (CONTAS_VISTA | CONTAS_PRAZO):
            total += float(valor)
    return total


def calcular_prazo_contab(df: pd.DataFrame) -> dict:
    res = {"vendas_prazo_coligada": 0.0, "vendas_prazo": 0.0,
           "devolucao_prazo": 0.0, "devolucoes_cliente_prazo": 0.0}
    bloco = None
    for _, row in df.iterrows():
        texto_bloco = (_txt(row[COL_CONTA]) + " " + _txt(row[COL_HIST])).upper()
        if any(x in texto_bloco for x in ("VENDA", "DEVOLU", "CONTA ")):
            nb = _num_bloco(texto_bloco)
            if nb in (CONTAS_VISTA | CONTAS_PRAZO | {CONTA_DEVOL}):
                bloco = nb
                continue
        if bloco is None:
            continue
        cp_txt = _txt(row[COL_CONTA]).upper()
        if "TOTAL DEB" in cp_txt or "TOTAL CRED" in cp_txt:
            continue
        deb  = pd.to_numeric(row[COL_DEB],  errors="coerce")
        cred = pd.to_numeric(row[COL_CRED], errors="coerce")
        deb  = 0.0 if pd.isna(deb) else float(deb)
        cred = 0.0 if pd.isna(cred) else float(cred)
        if deb == 0.0 and cred == 0.0:
            continue
        cp = _conta_partida(row[COL_CONTA])
        hist = _txt(row[COL_HIST]).upper()
        if bloco in CONTAS_PRAZO and cred:
            if cp == CONTA_PARTIDA_COLIG:
                res["vendas_prazo_coligada"] += cred
            if cp == CONTA_PARTIDA_PRAZO:
                res["vendas_prazo"] += cred
        if bloco == CONTA_DEVOL and deb and cp == CONTA_PARTIDA_PRAZO:
            if "DEV." in hist:
                res["devolucao_prazo"] += deb
            if "VENDAS" in hist:
                res["devolucoes_cliente_prazo"] += deb
    return res


# ─────────────────────────────────────────────────────────────────────────────
# ESTADO DO MEMORANDO
# ─────────────────────────────────────────────────────────────────────────────

def memo_state_de_resultado(r: dict) -> dict:
    """Converte o resultado do MemorandoWorker no formato usado pela conciliação."""
    dev = r.get("dev_sucata") or {}
    g = lambda k: float(dev.get(k, 0.0) or 0.0)          # noqa: E731
    vp = r.get("valores_prazo") or {}
    return {
        "total_cupom":   float(r.get("total_cupom", 0.0)),
        "total_nota":    float(r.get("total_nota", 0.0)),
        "vendas_por_forma": r.get("vendas") or {},
        "devol_memo_dinheiro": g("DEVOLUCOES A VISTA") + g("DEVOLUCOES DO CLIENTE A VISTA")
                               + g("DEVOLUCAO ACERTO DE ESTOQUE"),
        "devol_memo_cartao":   g("DEVOLUCOES CARTAO CREDITO") + g("DEVOLUCOES DO CLIENTE CARTAO")
                               + g("DEV CARTAO CRED CANC PORTAL"),
        "vendas_prazo_coligada":    float(vp.get("vendas_prazo_coligada", 0.0)),
        "vendas_prazo":             float(vp.get("vendas_prazo", 0.0)),
        "devolucao_prazo":          float(vp.get("devolucao_prazo", 0.0)),
        "devolucoes_cliente_prazo": float(vp.get("devolucoes_cliente_prazo", 0.0)),
    }


# ─────────────────────────────────────────────────────────────────────────────
# CONCILIAÇÃO
# ─────────────────────────────────────────────────────────────────────────────

def _linha_lancamento(it: dict) -> str:
    hist = it["hist"][:58] + ("…" if len(it["hist"]) > 58 else "")
    return f"   Seq {it['seq']} | Doc {it['doc']} | {fmt_brl(it['valor'])} | {hist}"


def _detalhar_devolucoes(add, rotulo: str, itens: list[dict], c_val: float, m_val: float,
                         max_lista: int = 15) -> None:
    """
    Quando o Razão e o Memorando divergem numa devolução à vista, mostra os lançamentos do
    Razão que explicam a diferença (como nas vendas): primeiro uma combinação exata e, se
    não houver, a lista dos lançamentos. O Memorando só traz o total por categoria, então
    não dá para apontar a linha exata — a comparação é por valor.
    """
    dif = c_val - m_val
    if abs(dif) <= TOL:
        return
    if dif < 0:
        add(f" ↳ O Memorando tem {fmt_brl(-dif)} a mais que o Razão (devolução {rotulo}).", "div")
        if not itens:
            add("   Nenhum lançamento de devolução nesta forma no Razão.", "div")
            return
        add(f"   Lançamentos do Razão (Devolução {rotulo}) para conferência:")
    else:
        achados = achar_lancamentos_diferenca(itens, dif)
        if achados:
            add(f" ↳ Lançamentos do Razão que não chegaram ao Memorando (Δ {fmt_brl(dif)}):", "div")
            for n, combo in enumerate(achados, 1):
                if len(achados) > 1:
                    add(f"   Possibilidade {n}:")
                for it in combo:
                    add(_linha_lancamento(it), "ok")
            return
        add(f" ↳ Nenhum lançamento (ou combinação de até 4) fecha a diferença de {fmt_brl(dif)}. "
            f"Lançamentos do Razão (Devolução {rotulo}):", "div")
    for it in itens[:max_lista]:
        add(_linha_lancamento(it))
    if len(itens) > max_lista:
        add(f"   … e mais {len(itens) - max_lista} lançamento(s)")


def conciliar_memorando_contabilidade(caminho_excel: str, memo: dict) -> dict:
    """
    Compara o Memorando com o Razão. Retorna:
      {"linhas": [(texto, tag)], "alertas": [(tipo, detalhes)]}
    tag: "" normal | "div" divergência | "titulo" | "ok".
    """
    df = _ler_razao(caminho_excel) if caminho_excel else pd.DataFrame(columns=range(10))
    L: list[tuple[str, str]] = []
    alertas: list[tuple[str, str]] = []

    def add(t="", tag=""):
        L.append((t, tag))

    def tag_dif(a, b):
        return "div" if abs(a - b) > TOL else ""

    por_forma_total, por_forma_tipo, primeira_linha, linhas_ft = sumarizar_por_forma_e_tipo(df)

    # ── Cupons × Notas ───────────────────────────────────────────────────────
    excluidas = {"GoodCard", "Coligadas", "Cartão Link"}
    c_nfce = sum(float(t.get("NFCE", 0.0)) for f, t in por_forma_tipo.items() if f not in excluidas)
    c_nfs  = calcular_notas_nfs(df)
    m_nfce = float(memo.get("total_cupom", 0.0))
    m_nfs  = float(memo.get("total_nota", 0.0)) + float(memo.get("vendas_prazo", 0.0))

    add("==== Contabilidade x Memorando ====", "titulo"); add()
    add(f"Cupons - Contabilidade: {fmt_brl(c_nfce)}")
    add(f"Cupons - Memorando: {fmt_brl(m_nfce)}")
    add(f"Variação - Cupons: {fmt_brl(c_nfce - m_nfce)}", tag_dif(c_nfce, m_nfce)); add()
    add(f"Notas Fiscais - Contabilidade: {fmt_brl(c_nfs)}")
    add(f"Notas Fiscais - Memorando: {fmt_brl(m_nfs)}")
    add(f"Variação - Notas Fiscais: {fmt_brl(c_nfs - m_nfs)}", tag_dif(c_nfs, m_nfs)); add()
    add("─" * 48)
    tc, tm = c_nfce + c_nfs, m_nfce + m_nfs
    add(f"Total - Contabilidade: {fmt_brl(tc)}")
    add(f"Total - Memorando: {fmt_brl(tm)}")
    add(f"Variação - Total: {fmt_brl(tc - tm)}", tag_dif(tc, tm)); add()

    # ── Por forma de pagamento ───────────────────────────────────────────────
    vendas = memo.get("vendas_por_forma") or {}
    add(); add("==== Conciliação por Forma de Pagamento ====", "titulo"); add()
    for contab_key, memo_key in MAPA_FORMAS:
        v_c = float(por_forma_total.get(contab_key, 0.0))
        v_m = float((vendas.get(memo_key) or {}).get("Total", 0.0))
        add(f"{contab_key} (Contab): {fmt_brl(v_c)}")
        add(f"{memo_key} (Memorando): {fmt_brl(v_m)}")
        add(f"Δ {contab_key}: {fmt_brl(v_c - v_m)}", tag_dif(v_c, v_m)); add()

    # ── Por tipo (Cupom / Nota) ──────────────────────────────────────────────
    add(); add("---- Conciliação por Tipo de Pagamento ----", "titulo"); add()
    for contab_key, memo_key in MAPA_FORMAS:
        tipos = por_forma_tipo.get(contab_key, {"NFCE": 0.0, "NFS": 0.0})
        c_cf, c_nf = float(tipos.get("NFCE", 0.0)), float(tipos.get("NFS", 0.0))
        m_cp = float((vendas.get(memo_key) or {}).get("Cupom", 0.0))
        m_nt = float((vendas.get(memo_key) or {}).get("Nota", 0.0))
        if not any((c_cf, c_nf, m_cp, m_nt)):
            continue
        d_cf, d_nf = c_cf - m_cp, c_nf - m_nt
        add(f"[{contab_key}]")
        add(f" NFCE (Contab): {fmt_brl(c_cf)}   | Cupom (Memo): {fmt_brl(m_cp)}   | Δ: {fmt_brl(d_cf)}",
            tag_dif(c_cf, m_cp))
        if abs(d_cf) > TOL and contab_key in primeira_linha:
            seq, val = primeira_linha[contab_key]
            add(f" ↳ 1ª linha (NFCE) — Sequência: {seq} | Valor: {fmt_brl(val)} | "
                f"Ajustado: {fmt_brl(val - d_cf)}", "div")
        add(f" NFS (Contab):  {fmt_brl(c_nf)}   | Nota (Memo):  {fmt_brl(m_nt)}    | Δ: {fmt_brl(d_nf)}",
            tag_dif(c_nf, m_nt))
        if d_nf > 0:   # sobra na contabilidade: procura a linha que explica a diferença
            achou = next((i for t in ("NFS", "NFCE")
                          for i in linhas_ft.get(contab_key, {}).get(t, [])
                          if abs(i["valor"] - d_nf) < TOL), None)
            if achou:
                add(f" ✔ Linha correspondente encontrada — Sequência: {achou['seq']} | "
                    f"Valor: {fmt_brl(achou['valor'])}", "ok")
        add()

    # ── Devoluções à vista ───────────────────────────────────────────────────
    add(); add("==== Devoluções à Vista ====", "titulo"); add()
    lanc = listar_devolucoes_vista(df)
    c_din = sum(i["valor"] for i in lanc["dinheiro"])
    c_car = sum(i["valor"] for i in lanc["cartao"])
    m_din = float(memo.get("devol_memo_dinheiro", 0.0))
    m_car = float(memo.get("devol_memo_cartao", 0.0))
    add(f"Devolução (Dinheiro) — Contab: {fmt_brl(c_din)}")
    add(f"Devolução (Dinheiro) — Memo  : {fmt_brl(m_din)}")
    add(f"Δ Dinheiro (Devolução): {fmt_brl(c_din - m_din)}", tag_dif(c_din, m_din))
    _detalhar_devolucoes(add, "Dinheiro", lanc["dinheiro"], c_din, m_din)
    add()
    add(f"Devolução (Cartão) — Contab: {fmt_brl(c_car)}")
    add(f"Devolução (Cartão) — Memo  : {fmt_brl(m_car)}")
    add(f"Δ Cartão (Devolução): {fmt_brl(c_car - m_car)}", tag_dif(c_car, m_car))
    _detalhar_devolucoes(add, "Cartão", lanc["cartao"], c_car, m_car)
    if abs(c_din - m_din) > TOL or abs(c_car - m_car) > TOL:
        alertas.append(("Devolução à Vista",
                        f"Dinheiro: {fmt_brl(c_din - m_din)} | Cartão: {fmt_brl(c_car - m_car)}"))

    # ── A prazo ──────────────────────────────────────────────────────────────
    add(); add(); add("==== Devoluções e Vendas a Prazo ====", "titulo"); add()
    cp = calcular_prazo_contab(df)
    itens = [
        ("Vendas a Prazo Coligada",   cp["vendas_prazo_coligada"],    memo.get("vendas_prazo_coligada", 0.0)),
        ("Vendas a Prazo",            cp["vendas_prazo"],             memo.get("vendas_prazo", 0.0)),
        ("Devolução a Prazo",         cp["devolucao_prazo"],          memo.get("devolucao_prazo", 0.0)),
        ("Devoluções Cliente Prazo",  cp["devolucoes_cliente_prazo"], memo.get("devolucoes_cliente_prazo", 0.0)),
    ]
    msg = ""
    for rot, c_val, m_val in itens:
        c_val, m_val = float(c_val), float(m_val)
        add(f"{rot} — Contab: {fmt_brl(c_val)}")
        add(f"{rot} — Memo  : {fmt_brl(m_val)}")
        add(f"Δ {rot}: {fmt_brl(c_val - m_val)}", tag_dif(c_val, m_val)); add()
        if rot in ("Devolução a Prazo", "Devoluções Cliente Prazo") and abs(c_val - m_val) > TOL:
            msg += f"{rot}: {fmt_brl(c_val - m_val)}\n"
    if msg:
        alertas.append(("Devolução a Prazo", msg.strip()))

    return {"linhas": L, "alertas": alertas}


def registrar_divergencia(supabase, loja: str, data_iso: str, tipo: str, detalhes: str,
                          usuario: str | None = None) -> None:
    """Grava em public.log_divergencias. Nunca interrompe o fluxo."""
    try:
        supabase.schema("public").table("log_divergencias").insert({
            "loja": str(loja).strip(), "data": data_iso, "tipo_divergencia": tipo,
            "detalhes": detalhes, "usuario": usuario,
            "criado_em": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }).execute()
    except Exception as e:
        log.exception("Erro em %s", __name__)
        log.warning(f"[WARN] Falha ao registrar log de divergência: {e}", exc_info=True)
