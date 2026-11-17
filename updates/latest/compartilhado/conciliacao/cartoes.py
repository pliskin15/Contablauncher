"""
core/conciliacao_cartoes.py
Lógica pura de leitura e conciliação de cartões.
Sem dependências de UI.
"""

from __future__ import annotations

import re
import time
from itertools import combinations

import pandas as pd

from compartilhado.conciliacao.nucleo import (
    GATILHOS_CARTAO,
    ler_cupom_fiscal,
    ler_nota_fiscal,
    tipo_cartao,
)
from compartilhado.base.helpers import extrair_linhas_pdf, num, ultimo_num_linha


# ─────────────────────────────────────────────────────────────────────────────
# LEITURA — RECIBOS (RELATORIO RECIBOS)
# ─────────────────────────────────────────────────────────────────────────────

def ler_recibo_cartao(path: str) -> pd.DataFrame:
    """
    Lê o Relatório de Recibos em PDF e extrai apenas os recibos de cartão
    (CART. CRD / CART. DEB), somando Juros Cartão + Cartão Débito + Cartão
    Crédito das linhas de detalhe (DPP/ANT) de cada recibo.
    """
    linhas       = extrair_linhas_pdf(path)
    registros    = []
    recibo_atual = None
    data_atual   = ""

    for linha in linhas:
        linha_limpa = linha.strip()
        if not linha_limpa:
            continue
        up = linha_limpa.upper()

        m_data = re.search(r"DATA\s+EMISSAO\s*:\s*(\d{2}/\d{2}/\d{4})", up)
        if m_data:
            data_atual = m_data.group(1)
            continue

        m_recibo = re.match(r"^(\d+)\s+(\d+)\s+", linha_limpa)
        tem_texto_apos = (
            bool(re.search(r"[A-Za-z]", linha_limpa.split(None, 2)[-1]))
            if m_recibo else False
        )
        if m_recibo and tem_texto_apos:
            if recibo_atual and recibo_atual["valor"] > 0:
                registros.append(recibo_atual)
            recibo_atual = None

            tem_cartao = ("CART. CRD" in up or "CART.CRD" in up or
                          "CART. DEB" in up or "CART.DEB" in up)
            if not tem_cartao:
                continue

            partes        = linha_limpa.split()
            numero_recibo = partes[1] if len(partes) > 1 else "?"

            if "CART. CRD" in up or "CART.CRD" in up:
                tipo_pgto = "Crédito"
            elif "CART. DEB" in up or "CART.DEB" in up:
                tipo_pgto = "Débito"
            else:
                tipo_pgto = "Misto"

            recibo_atual = {
                "origem":     "Recibo",
                "referencia": f"Recibo {numero_recibo}",
                "data":       data_atual,
                "tipo":       tipo_pgto,
                "valor":      0.0,
                "descricao":  f"CARTÃO {tipo_pgto.upper()} | Recibo {numero_recibo}",
                "status":     "pendente",
                "par_banco":  "",
            }
            continue

        if recibo_atual and (up.startswith("DPP") or up.startswith("ANT")):
            partes_dpp = linha_limpa.split()
            if len(partes_dpp) < 3 or not re.match(r"^\d+$", partes_dpp[1]):
                continue
            nums = re.findall(r"\d{1,3}(?:\.\d{3})*,\d{2}", linha_limpa)
            IDX_JR_CART   = 3
            IDX_CART_DEB  = 7
            IDX_CART_CRED = 8
            jr_cart   = num(nums[IDX_JR_CART])   if len(nums) > IDX_JR_CART   else 0.0
            cart_deb  = num(nums[IDX_CART_DEB])  if len(nums) > IDX_CART_DEB  else 0.0
            cart_cred = num(nums[IDX_CART_CRED]) if len(nums) > IDX_CART_CRED else 0.0
            recibo_atual["valor"] = round(recibo_atual["valor"] + jr_cart + cart_deb + cart_cred, 2)

    if recibo_atual and recibo_atual["valor"] > 0:
        registros.append(recibo_atual)

    return pd.DataFrame(registros)


# ─────────────────────────────────────────────────────────────────────────────
# LEITURA — MOVIMENTO DO BANCO (Excel adquirente)
# ─────────────────────────────────────────────────────────────────────────────

def ler_mov_cartao(path: str) -> pd.DataFrame:
    """Lê o extrato de cartão (Excel do adquirente) e retorna DataFrame limpo."""
    try:
        df_raw = pd.read_excel(path, sheet_name="ANALITICO", header=7, engine="openpyxl")
    except Exception:
        df_raw = pd.read_excel(path, header=7, engine="openpyxl")

    df_raw.columns = [str(c).replace("\n", " ").strip() for c in df_raw.columns]

    COL_DESC  = "Descrição do Lançamento"
    COL_VALOR = "Valor Bruto"
    COL_DT    = "Data/Hora  da Venda"
    COL_AUTHO = "Número da Autorização"
    COL_CV    = "Número do Comprovante  de Vendas"
    COL_TERM  = "Número do Terminal"
    COL_PARC  = "Total de Parcelas"
    COL_CART  = "Cartões"

    faltam = [c for c in (COL_DESC, COL_VALOR, COL_DT, COL_AUTHO) if c not in df_raw.columns]
    if faltam:
        raise ValueError(
            "O extrato selecionado não tem o formato esperado do relatório analítico da "
            f"adquirente (colunas não encontradas: {', '.join(faltam)}).\n"
            "Confira se escolheu o arquivo certo.")

    df_raw = df_raw[df_raw[COL_DESC].notna()].copy()
    df_raw = df_raw[
        df_raw[COL_DESC].str.upper().str.contains(r"DEBITO|CREDITO|PARCELADO", na=False)
    ].copy()
    df_raw[COL_VALOR] = pd.to_numeric(df_raw[COL_VALOR], errors="coerce")

    # Cancelamentos: anula pares por autorização
    cancelamentos = df_raw[df_raw[COL_VALOR] < 0].copy()
    if not cancelamentos.empty:
        cancel_por_autho = (
            cancelamentos.groupby(COL_AUTHO)[COL_VALOR].sum().abs().to_dict()
        )
        idx_cancelamentos = set(cancelamentos.index.tolist())
        idx_anulados: set = set()
        for autho, valor_cancel in cancel_por_autho.items():
            autho_str = str(autho).strip()
            positivos = df_raw[
                (df_raw[COL_VALOR] > 0) &
                (df_raw[COL_AUTHO].astype(str).str.strip() == autho_str)
            ].copy()
            if positivos.empty:
                continue
            restante = round(valor_cancel, 2)
            for idx_pos in positivos.index:
                if restante <= 0:
                    break
                val_pos = round(float(df_raw.at[idx_pos, COL_VALOR]), 2)
                if restante >= val_pos:
                    idx_anulados.add(idx_pos)
                    restante = round(restante - val_pos, 2)
                else:
                    df_raw.at[idx_pos, COL_VALOR] = round(val_pos - restante, 2)
                    restante = 0.0
        df_raw = df_raw[~df_raw.index.isin(idx_cancelamentos | idx_anulados)].copy()

    df_raw = df_raw[df_raw[COL_VALOR] > 0].copy()
    df_raw[COL_VALOR] = df_raw[COL_VALOR].round(2)

    registros = []
    for _, row in df_raw.iterrows():
        dt_hora = str(row.get(COL_DT, "")).strip().split(" ")
        dt   = dt_hora[0] if dt_hora else ""
        hora = dt_hora[1] if len(dt_hora) > 1 else ""
        desc = str(row.get(COL_DESC, "")).upper()
        tipo = ("Débito" if "DEBITO" in desc
                else "Crédito Parcelado" if "PARCELADO" in desc
                else "Crédito")
        try:
            parcelas = int(float(row.get(COL_PARC, 1)))
        except Exception:
            parcelas = 1
        valor = float(row[COL_VALOR])
        registros.append({
            "DT_VENDA":   dt,
            "HR_VENDA":   hora,
            "CARTAO":     str(row.get(COL_CART, "")).strip(),
            "TIPO":       tipo,
            "AUTHO":      str(row.get(COL_AUTHO, "")).strip(),
            "CV":         str(row.get(COL_CV,    "")).strip(),
            "TERMINAL":   str(row.get(COL_TERM,  "")).strip(),
            "PARCELAS":   parcelas,
            "VALOR":      valor,
            "status":     "pendente",
            "par_venda":  "",
            "saldo_rest": valor,
        })

    COLS = ["DT_VENDA","HR_VENDA","CARTAO","TIPO","AUTHO","CV",
            "TERMINAL","PARCELAS","VALOR","status","par_venda","saldo_rest"]
    if not registros:
        df = pd.DataFrame(columns=COLS)
        df["VALOR"]      = pd.Series(dtype=float)
        df["saldo_rest"] = pd.Series(dtype=float)
    else:
        df = pd.DataFrame(registros, columns=COLS)
        df["saldo_rest"] = df["VALOR"]
    return df


# ─────────────────────────────────────────────────────────────────────────────
# LEITURA — VENDAS (PDFs)
# ─────────────────────────────────────────────────────────────────────────────

def ler_vendas_cartao(path_cupom: str, path_nota: str, path_recibo: str = "") -> pd.DataFrame:
    """Combina Cupom Fiscal + Nota Fiscal + Recibo de cartão em um único DataFrame."""
    dfs = []
    if path_cupom:
        dfs.append(ler_cupom_fiscal(path_cupom, GATILHOS_CARTAO, tipo_cartao))
    if path_nota:
        dfs.append(ler_nota_fiscal(path_nota,   GATILHOS_CARTAO, tipo_cartao))
    if path_recibo:
        dfs.append(ler_recibo_cartao(path_recibo))
    if not dfs:
        return pd.DataFrame()
    df = pd.concat(dfs, ignore_index=True)
    df = df.rename(columns={"valor": "valor", "tipo": "tipo", "referencia": "referencia",
                             "data": "data", "descricao": "descricao"})
    df["saldo_rest"] = df["valor"]
    df["par_banco"]  = ""
    df["status"]     = "pendente"
    return df


# ─────────────────────────────────────────────────────────────────────────────
# LEITURA — RAZÃO (conta 2157 = cartões)
# ─────────────────────────────────────────────────────────────────────────────

CONTA_RAZAO = "2157"
TIPO_RAZAO = "Razão (lote do dia)"


def ler_razao_cartao(path: str) -> pd.DataFrame:
    """Lançamentos do Razão Modelo I com CONTA PARTIDA 2157 — cada linha é um lote diário de cartões."""
    from compartilhado.conciliacao.pix_maquineta import ler_razao
    df = ler_razao(path, conta=CONTA_RAZAO, rotulo="CARTÃO", conta_exata=True)
    df["tipo"] = TIPO_RAZAO
    return df


def conciliar_com_razao(df_docs, df_razao, df_banco, cb_progresso=None, cb_log=None):
    """
    Cupons/notas/recibos passam pelo agente (R1 exato, R2 ±R$1, R3 combinação) e depois os lotes do
    Razão (2157) fecham, dia a dia, com a soma das transações do extrato que sobraram — mesma regra do
    PIX Maquineta, pela data da venda. Os lotes não entram no agente: não têm tipo (débito/crédito)
    e são a soma de muitas vendas.
    """
    from compartilhado.conciliacao.pix_maquineta import conciliar_razao_por_dia
    db = df_banco.copy()
    if df_docs is not None and not df_docs.empty:
        dv_docs, db = conciliar_agente(
            df_docs, db, cb_log=cb_log,
            cb_progresso=(lambda p: cb_progresso(int(p * 0.7))) if cb_progresso else None)
    else:
        dv_docs = None
        db["status"], db["par_venda"], db["saldo_rest"] = "pendente", "", db["VALOR"]
    if df_razao is None or df_razao.empty:
        if cb_log:
            cb_log(f"Nenhum lançamento com CONTA PARTIDA {CONTA_RAZAO} no Razão.")
        if cb_progresso:
            cb_progresso(100)
        return (dv_docs if dv_docs is not None else pd.DataFrame()), db
    dr = df_razao.copy()
    dr["status"], dr["par_banco"], dr["saldo_rest"] = "pendente", "", dr["valor"]
    dv = pd.concat([d for d in (dv_docs, dr) if d is not None and not d.empty], ignore_index=True)
    if cb_log:
        cb_log(f"Lotes do Razão ({CONTA_RAZAO}) por dia — {len(dr)} lançamento(s)…")
    if cb_progresso:
        cb_progresso(75)
    dv, db = conciliar_razao_por_dia(dv, db, col_data="DT_VENDA", prefixo="L")
    if cb_log:
        ok = int(((dv["origem"] == "Razão") & (dv["status"] == "conciliado")).sum())
        cb_log(f"   ✅  Razão — {ok} de {len(dr)} lote(s) fechados.")
    if cb_progresso:
        cb_progresso(100)
    return dv, db


# ─────────────────────────────────────────────────────────────────────────────
# CONCILIAÇÃO
# ─────────────────────────────────────────────────────────────────────────────

def _tipo_grupo(tipo: str) -> str:
    t = tipo.strip().upper()
    return "debito" if ("DEBITO" in t or t == "DÉBITO") else "credito"


def conciliar_automatico(
    df_vendas: pd.DataFrame,
    df_banco:  pd.DataFrame,
    tolerancia: float = 0.01,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Match simples por valor exato."""
    dv = df_vendas.copy()
    db = df_banco.copy()
    dv["status"]     = "pendente"
    dv["par_banco"]  = ""
    dv["saldo_rest"] = dv["valor"]
    db["status"]     = "pendente"
    db["par_venda"]  = ""
    db["saldo_rest"] = db["VALOR"]
    par_counter = [0]

    def novo_par():
        par_counter[0] += 1
        return f"P{par_counter[0]:04d}"

    for iv, row_v in dv.iterrows():
        saldo_v = dv.at[iv, "saldo_rest"]
        if saldo_v <= tolerancia:
            continue
        candidatos = db[
            (db["saldo_rest"] > tolerancia) &
            (abs(db["VALOR"] - saldo_v) <= tolerancia)
        ]
        for ib in candidatos.index:
            saldo_v = dv.at[iv, "saldo_rest"]
            saldo_b = db.at[ib, "saldo_rest"]
            if saldo_v <= tolerancia or saldo_b <= tolerancia:
                continue
            val = min(saldo_v, saldo_b)
            par = novo_par()
            dv.at[iv, "par_banco"]  += ("," if dv.at[iv, "par_banco"] else "") + par
            dv.at[iv, "saldo_rest"]  = round(saldo_v - val, 2)
            db.at[ib, "par_venda"]  += ("," if db.at[ib, "par_venda"] else "") + par
            db.at[ib, "saldo_rest"]  = round(saldo_b - val, 2)

    dv["status"] = dv.apply(
        lambda r: "pendente" if not r["par_banco"]
        else ("conciliado" if r["saldo_rest"] <= tolerancia else "parcial"), axis=1
    )
    db["status"] = db.apply(
        lambda r: "pendente" if not r["par_venda"]
        else ("conciliado" if r["saldo_rest"] <= tolerancia else "parcial"), axis=1
    )
    return dv, db


def conciliar_agente(
    df_vendas:    pd.DataFrame,
    df_banco:     pd.DataFrame,
    cb_progresso=None,
    cb_log=None,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Agente com 3 rodadas:
      R1 — match exato por valor + tipo
      R2 — tolerância ±R$1,00, mesmo tipo
      R3 — combinação N vendas → 1 banco (mesma data e tipo)
    """
    TOL_EXATA   = 0.01
    TOL_PARCIAL = 1.00

    dv = df_vendas.copy()
    db = df_banco.copy()
    for col in ("status", "par_banco", "saldo_rest"):
        if col not in dv.columns:
            dv[col] = ("pendente" if col == "status" else "" if col == "par_banco" else dv["valor"])
    for col in ("status", "par_venda", "saldo_rest"):
        if col not in db.columns:
            db[col] = ("pendente" if col == "status" else "" if col == "par_venda" else db["VALOR"])

    par_counter = [0]

    def novo_par(prefixo="A"):
        par_counter[0] += 1
        return f"{prefixo}{par_counter[0]:04d}"

    def st_v(idx):
        r = dv.loc[idx]
        return "pendente" if not r["par_banco"] else ("conciliado" if r["saldo_rest"] <= TOL_EXATA else "parcial")

    def st_b(idx):
        r = db.loc[idx]
        return "pendente" if not r["par_venda"] else ("conciliado" if r["saldo_rest"] <= TOL_EXATA else "parcial")

    total_v = len(dv)

    # ── R1 ───────────────────────────────────────────────────────────────────
    if cb_log: cb_log("Rodada 1 — match exato por valor e tipo...")
    if cb_progresso: cb_progresso(5)
    time.sleep(0.2)

    for i, (iv, row_v) in enumerate(dv.iterrows()):
        saldo_v = dv.at[iv, "saldo_rest"]
        if saldo_v <= TOL_EXATA:
            continue
        grupo_v = _tipo_grupo(str(row_v.get("tipo", "")))
        candidatos = db[
            (db["saldo_rest"] > TOL_EXATA) &
            (abs(db["VALOR"] - saldo_v) <= TOL_EXATA) &
            (db["TIPO"].apply(_tipo_grupo) == grupo_v)
        ]
        for ib in candidatos.index:
            saldo_v = dv.at[iv, "saldo_rest"]
            saldo_b = db.at[ib, "saldo_rest"]
            if saldo_v <= TOL_EXATA or saldo_b <= TOL_EXATA:
                continue
            val = min(saldo_v, saldo_b)
            par = novo_par("R")
            dv.at[iv, "par_banco"]  += ("," if dv.at[iv, "par_banco"] else "") + par
            dv.at[iv, "saldo_rest"]  = round(saldo_v - val, 2)
            db.at[ib, "par_venda"]  += ("," if db.at[ib, "par_venda"] else "") + par
            db.at[ib, "saldo_rest"]  = round(saldo_b - val, 2)
        if cb_progresso:
            cb_progresso(5 + int(45 * (i + 1) / max(total_v, 1)))

    if cb_log: cb_log(f"   ✅  R1 — {(dv['par_banco'] != '').sum()} vendas vinculadas.")
    if cb_progresso: cb_progresso(50)
    time.sleep(0.2)

    # ── R2 ───────────────────────────────────────────────────────────────────
    if cb_log: cb_log("Rodada 2 — tolerância ±R$ 1,00...")
    pendentes_v = dv[dv["saldo_rest"] > TOL_EXATA]
    for i, (iv, row_v) in enumerate(pendentes_v.iterrows()):
        saldo_v = dv.at[iv, "saldo_rest"]
        if saldo_v <= TOL_EXATA:
            continue
        grupo_v = _tipo_grupo(str(row_v.get("tipo", "")))
        candidatos = db[
            (db["saldo_rest"] > TOL_EXATA) &
            (abs(db["VALOR"] - saldo_v) <= TOL_PARCIAL) &
            (db["TIPO"].apply(_tipo_grupo) == grupo_v)
        ]
        for ib in candidatos.index:
            saldo_v = dv.at[iv, "saldo_rest"]
            saldo_b = db.at[ib, "saldo_rest"]
            if saldo_v <= TOL_EXATA or saldo_b <= TOL_EXATA:
                continue
            val = min(saldo_v, saldo_b)
            par = novo_par("P")
            dv.at[iv, "par_banco"]  += ("," if dv.at[iv, "par_banco"] else "") + par
            dv.at[iv, "saldo_rest"]  = round(saldo_v - val, 2)
            db.at[ib, "par_venda"]  += ("," if db.at[ib, "par_venda"] else "") + par
            db.at[ib, "saldo_rest"]  = round(saldo_b - val, 2)
        if cb_progresso:
            cb_progresso(50 + int(30 * (i + 1) / max(len(pendentes_v), 1)))

    if cb_log: cb_log(f"   ✅  R2 — {(dv['par_banco'].str.contains('P', na=False)).sum()} com match parcial.")
    if cb_progresso: cb_progresso(80)
    time.sleep(0.2)

    # ── R3 ───────────────────────────────────────────────────────────────────
    if cb_log: cb_log("Rodada 3 — combinação N vendas → 1 banco...")
    pendentes_b = db[db["saldo_rest"] > TOL_EXATA].copy()
    for ib, row_b in pendentes_b.iterrows():
        if db.at[ib, "saldo_rest"] <= TOL_EXATA:
            continue
        alvo    = round(db.at[ib, "saldo_rest"], 2)
        grupo_b = _tipo_grupo(str(row_b.get("TIPO", "")))
        data_b  = str(row_b.get("DT_VENDA", ""))[:10]
        mask = (
            (dv["saldo_rest"] > TOL_EXATA) &
            (dv["tipo"].apply(_tipo_grupo) == grupo_b) &
            (dv["valor"] < alvo + TOL_EXATA)
        )
        if data_b:
            mask &= dv["data"].astype(str).str[:10] == data_b
        cands = dv[mask]
        if len(cands) < 2:
            continue
        achou = False
        for tamanho in range(2, min(7, len(cands) + 1)):
            if achou:
                break
            for combo in combinations(cands.index, tamanho):
                soma = round(sum(dv.at[ix, "saldo_rest"] for ix in combo), 2)
                if abs(soma - alvo) <= TOL_EXATA:
                    par = novo_par("C")
                    for ix in combo:
                        dv.at[ix, "par_banco"]  += ("," if dv.at[ix, "par_banco"] else "") + par
                        dv.at[ix, "saldo_rest"]  = 0.0
                    db.at[ib, "par_venda"]  += ("," if db.at[ib, "par_venda"] else "") + par
                    db.at[ib, "saldo_rest"]  = 0.0
                    if cb_log:
                        refs = " + ".join(str(dv.at[ix, "referencia"]) for ix in combo)
                        cb_log(f"   🔗  Combo {par}: [{refs}] = R$ {soma:.2f}")
                    achou = True
                    break

    if cb_log: cb_log(f"   ✅  R3 — {(dv['par_banco'].str.contains('C', na=False)).sum()} combos.")
    if cb_progresso: cb_progresso(95)
    time.sleep(0.1)

    dv["status"] = [st_v(iv) for iv in dv.index]
    db["status"] = [st_b(ib) for ib in db.index]
    if cb_progresso: cb_progresso(100)
    return dv, db
