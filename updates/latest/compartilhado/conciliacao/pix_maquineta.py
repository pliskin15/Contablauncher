"""
core/conciliacao_pix_maquineta.py
Lógica pura do conciliador PIX Maquineta (leitura de Cupom/Nota/Recibos, movimento PIX,
Razão e conciliação automática / por dia). Portado do Prisma antigo
(conciliador_pix_maquineta.py), sem a interface tkinter.
"""

from __future__ import annotations

import os
import re
from pathlib import Path
from datetime import datetime

import pandas as pd
import pdfplumber

import logging
from compartilhado.base.cancelamento import checar
log = logging.getLogger(__name__)


def _num(val):
    """Converte string/float para float seguro. Suporta formato BR (1.234,56)."""
    if val is None:
        return 0.0
    s = str(val).strip()
    if re.search(r"\d\.\d{3},\d", s):
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", ".")
    s = re.sub(r"[^\d\.\-]", "", s)
    try:
        return float(s)
    except Exception:
        return 0.0


def _extrair_linhas_pdf(path):
    linhas = []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            checar()
            texto = page.extract_text(layout=True) or ""
            for linha in texto.splitlines():
                linhas.append(linha)
    return linhas


def _ultimo_num_linha(linha):
    tokens = re.findall(r"\d{1,3}(?:\.\d{3})*,\d{2}|\d+,\d{2}|\d+\.\d{2}|\d+", linha)
    for tok in reversed(tokens):
        n = _num(tok)
        if n > 0:
            return n
    return 0.0


# ─────────────────────────────────────────────────────────────────────────────
# PARSER: CUPOM FISCAL (PDF) — filtra VENDA PIX MAQUINETA
# ─────────────────────────────────────────────────────────────────────────────

def ler_cupom_fiscal(path):
    """
    Lê o Relatório Cupom Fiscal (PDF).
    Captura apenas linhas com "VENDA PIX" + "MAQUINETA" (exclui QR Code).
    """
    linhas = _extrair_linhas_pdf(path)
    registros = []

    cupom_atual  = None
    cond_atual   = ""
    vender_atual = ""
    data_atual   = ""

    for linha in linhas:
        linha_strip = linha.strip()
        if not linha_strip:
            continue
        up = linha_strip.upper()

        # ── Data do dia (ex: "DATA : 05/06/2026") ────────────────────────────
        m_data = re.search(r"DATA\s*:\s*(\d{2}/\d{2}/\d{4})", up)
        if m_data:
            data_atual = m_data.group(1)
            continue

        # ── Linha principal do cupom ──────────────────────────────────────────
        m = re.match(r"^(\d{5,})\s+\d{5,}\s+\d+\s+\w+\s+(\S+)\s+(\S+)", linha_strip)
        if m:
            cupom_atual  = m.group(1)
            cond_atual   = m.group(2)
            vender_atual = m.group(3)
            continue

        # ── Linhas de totais/rodapé → resetar contexto ────────────────────────
        if any(up.startswith(t) for t in ["TOTAL GERAL", "TOTAL :", "TOTAL:",
                                        "DESCRICAO", "TOTAIS", "CANCELADOS",
                                        "SERVICOS", "VENDAS"]):
            cupom_atual = None
            continue

        # ── Linha de pagamento VENDA PIX MAQUINETA ───────────────────────────
        # Ao contrário do QR Code, aqui exigimos "MAQUINETA" presente
        if "VENDA PIX" in up and "MAQUINETA" in up:
            if not cupom_atual:
                continue
            valor = _ultimo_num_linha(linha_strip)
            if valor > 0:
                registros.append({
                    "origem":     "Cupom Fiscal",
                    "referencia": f"Cupom {cupom_atual}",
                    "data":       data_atual,
                    "valor":      round(valor, 2),
                    "descricao":  (f"VENDA PIX MAQUINETA | Cupom {cupom_atual} "
                                   f"| Cond: {cond_atual} | Vend: {vender_atual}"),
                    "status":     "pendente",
                    "par_banco":  "",
                })
                cupom_atual = None

    return pd.DataFrame(registros)


# ─────────────────────────────────────────────────────────────────────────────
# PARSER: NOTA FISCAL (PDF) — filtra VENDA PIX MAQUINETA
# ─────────────────────────────────────────────────────────────────────────────

def ler_nota_fiscal(path):
    """
    Lê o Relatório de Venda Avista — Notas Fiscais (PDF).
    Captura apenas linhas com "VENDA PIX" + "MAQUINETA".
    """
    linhas = _extrair_linhas_pdf(path)
    registros = []

    nota_atual    = None
    cliente_atual = ""
    cond_atual    = ""
    data_atual    = ""

    for linha in linhas:
        linha_strip = linha.strip()
        if not linha_strip:
            continue
        up = linha_strip.upper()

        # ── Data do dia (ex: "09/06/2026" isolada como cabeçalho de seção) ───
        m_data = re.match(r"^(\d{2}/\d{2}/\d{4})$", linha_strip.strip())
        if m_data:
            data_atual = m_data.group(1)
            continue

        # ── Linha principal da nota ───────────────────────────────────────────
        m = re.match(r"^(\d{5,})\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(.+?)\s{2,}(\S+)\s+([\d\.,]+)", linha_strip)
        if m:
            nota_atual    = m.group(1)
            cliente_atual = m.group(6).strip()
            cond_atual    = m.group(7).strip()
            continue

        # Fallback
        if re.match(r"^\d{5,}\s", linha_strip):
            partes = linha_strip.split()
            nums_ini = sum(1 for p in partes[:5] if re.match(r"^\d+$", p))
            if nums_ini >= 3:
                nota_atual    = partes[0]
                cliente_atual = " ".join(p for p in partes[4:10]
                                         if not re.match(r"^[\d\.,]+$", p))
                cond_atual    = ""
            continue

        # ── Linha de pagamento VENDA PIX MAQUINETA ───────────────────────────
        if "VENDA PIX" in up and "MAQUINETA" in up:
            valor = _ultimo_num_linha(linha_strip)
            if valor > 0 and nota_atual:
                registros.append({
                    "origem":     "Nota Fiscal",
                    "referencia": f"NF {nota_atual}",
                    "data":       data_atual,
                    "valor":      round(valor, 2),
                    "descricao":  (f"VENDA PIX MAQUINETA | NF {nota_atual} "
                                   f"| {cliente_atual} | Cond: {cond_atual}"),
                    "status":     "pendente",
                    "par_banco":  "",
                })

    return pd.DataFrame(registros)


# ─────────────────────────────────────────────────────────────────────────────
# PARSER: RECIBOS (PDF) — filtra DEP. GETNET PIX
# ─────────────────────────────────────────────────────────────────────────────

def ler_recibos(path):
    """
    Lê o Relatório de Recibos (PDF).
    Captura recibos com "DEP. PIX MAQUINETA" ou "SAFRAPAY PIX" (variações aceitas).

    Layout de cada recibo:
      Linha cabeçalho:  41  41043849  3  41002201  NOME CLIENTE  DEP. GETNET PIX  TOTAL :  137,67
      Linha DPP:        DPP  2419196399  2  137,67  127,46  ...  DEPOSITO  ...

    Colunas DPP:
      [0]DPP [1]DOC [2]SERIE [3]RECEBIDO [4]V.DOC [5]JR.DOC [6]JR.CART
      [7]DESPESAS [8]DINH. [9]CHEQUE [10]CART.DEB [11]CART.CRED [12]DEPOSITO
      [13]ANTECIPADO [14]DEVCAR

    SafraPay PIX:
      O índice da coluna DEPOSITO na linha DPP pode variar.
      Caso o SafraPay use um layout diferente de colunas, ajuste
      INDICE_DEPOSITO_SAFRAPAY abaixo conforme o PDF real.
    """
    # ── Índice da coluna DEPOSITO na linha DPP por tipo de recibo ────────────
    INDICE_DEPOSITO_GETNET   = 9   # layout DEP. PIX MAQUINETA (Getnet)
    INDICE_DEPOSITO_SAFRAPAY = 9   # ajuste se o PDF SafraPay tiver layout diferente

    linhas = _extrair_linhas_pdf(path)

    registros    = []
    recibo_atual = None
    data_atual   = ""

    for linha in linhas:
        linha_limpa = linha.strip()
        up = linha_limpa.upper()

        # ── Data do dia (ex: "DATA EMISSAO : 05/06/2026") ────────────────────
        m_data = re.search(r"DATA\s+EMISSAO\s*:\s*(\d{2}/\d{2}/\d{4})", up)
        if m_data:
            data_atual = m_data.group(1)
            continue

        # ── Detecta início de recibo ──────────────────────────────────────────
        m_recibo = re.match(r"^(\d+)\s+(\d+)\s+", linha_limpa)
        tem_texto_apos = bool(re.search(r"[A-Za-z]", linha_limpa.split(None, 2)[-1])) \
                        if m_recibo else False
        if m_recibo and tem_texto_apos:

            # Salva recibo anterior se tiver valor
            if recibo_atual and recibo_atual["valor"] > 0:
                registros.append(recibo_atual)
            recibo_atual = None

            partes = linha_limpa.split()
            numero_recibo = partes[1]

            # ── Getnet / PIX Maquineta ────────────────────────────────────────
            if "DEP. PIX MAQUINETA" in up:
                recibo_atual = {
                    "origem":           "Recibo",
                    "referencia":       f"Recibo {numero_recibo}",
                    "data":             data_atual,
                    "valor":            0.0,
                    "descricao":        f"DEP. PIX MAQUINETA | Recibo {numero_recibo}",
                    "status":           "pendente",
                    "par_banco":        "",
                    "_indice_deposito": INDICE_DEPOSITO_GETNET,
                }

            # ── SafraPay PIX ─────────────────────────────────────────────────
            # Aceita: "SAFRAPAY PIX", "DEP. SAFRAPAY PIX", "SAFRA PIX",
            #         "DEP. SAFRA PIX", "SAFRA PAY PIX" (case-insensitive)
            elif re.search(r"SAFRA\s*PAY\s*PIX|SAFRA\s*PIX", up):
                recibo_atual = {
                    "origem":           "Recibo",
                    "referencia":       f"Recibo {numero_recibo}",
                    "data":             data_atual,
                    "valor":            0.0,
                    "descricao":        f"SAFRAPAY PIX | Recibo {numero_recibo}",
                    "status":           "pendente",
                    "par_banco":        "",
                    "_indice_deposito": INDICE_DEPOSITO_SAFRAPAY,
                }
            continue

        # ── Linhas DPP/ANT: soma coluna DEPOSITO ─────────────────────────────
        if recibo_atual and (up.startswith("DPP") or up.startswith("ANT")):
            nums = re.findall(r"\d{1,3}(?:\.\d{3})*,\d{2}", linha_limpa)
            idx_dep = recibo_atual.get("_indice_deposito", INDICE_DEPOSITO_GETNET)
            if len(nums) > idx_dep:
                deposito = _num(nums[idx_dep])
                recibo_atual["valor"] = round(recibo_atual["valor"] + deposito, 2)

    # Adiciona último recibo
    if recibo_atual and recibo_atual["valor"] > 0:
        registros.append(recibo_atual)

    df = pd.DataFrame(registros)
    if not df.empty:
        # Remove coluna auxiliar interna antes de retornar
        df = df.drop(columns=["_indice_deposito"], errors="ignore")
        df["saldo_rest"] = df["valor"]
    return df


# ─────────────────────────────────────────────────────────────────────────────
# PARSER: EXTRATO PIX MAQUINETA (XLSX — Getnet/Santander)
# ─────────────────────────────────────────────────────────────────────────────

def ler_mov_pix(path):
    """
    Lê o extrato de PIX Maquineta em formato XLSX (Getnet/Santander).

    Colunas relevantes:
      DATA/HORA DA VENDA | ID/TRANSAÇÃO (ID) | NÚMERO DO COMPROVANTE DE VENDAS (CV)
      NÚMERO DO TERMINAL | VALOR DA VENDA | STATUS

    Regras:
    - Cabeçalho está na linha de índice 7 do arquivo
    - Apenas registros com STATUS == "Paga" são importados
    - VALOR DA VENDA já é numérico (float) no xlsx
    """
    try:
        df_raw = pd.read_excel(path, sheet_name="PIX", header=7,
                               engine="openpyxl")
    except Exception:
        # Fallback: tenta sem especificar sheet
        df_raw = pd.read_excel(path, header=7, engine="openpyxl")

    # Normalizar nomes de colunas (remove espaços extras)
    df_raw.columns = [str(c).strip() for c in df_raw.columns]

    # Filtrar apenas transações "Paga"
    col_status = "STATUS"
    if col_status in df_raw.columns:
        df_raw = df_raw[df_raw[col_status].astype(str).str.strip().str.lower() == "paga"]

    # Remover linhas sem valor
    col_valor = "VALOR DA VENDA"
    df_raw = df_raw[pd.to_numeric(df_raw[col_valor], errors="coerce") > 0].copy()
    df_raw[col_valor] = pd.to_numeric(df_raw[col_valor], errors="coerce").round(2)

    # Montar DataFrame padronizado
    registros = []
    for _, row in df_raw.iterrows():
        dt_hora  = str(row.get("DATA/HORA DA VENDA", "")).strip()
        txid     = str(row.get("ID/TRANSAÇÃO (ID)", "")).strip()
        cv       = str(row.get("NÚMERO DO COMPROVANTE DE VENDAS (CV)", "")).strip()
        terminal = str(row.get("NÚMERO DO TERMINAL", "")).strip()
        valor    = float(row[col_valor])

        # Separar data e hora
        partes_dt = dt_hora.split(" ")
        dt   = partes_dt[0] if len(partes_dt) > 0 else ""
        hora = partes_dt[1] if len(partes_dt) > 1 else ""

        registros.append({
            "DT_RECEB":   dt,
            "HR_RECEB":   hora,
            "TERMINAL":   terminal,
            "CV":         cv,
            "TXID":       txid,
            "VALOR":      valor,
            "status":     "pendente",
            "par_venda":  "",
            "saldo_rest": valor,
        })

    COLS = ["DT_RECEB","HR_RECEB","TERMINAL","CV","TXID",
            "VALOR","status","par_venda","saldo_rest"]
    if not registros:
        df = pd.DataFrame(columns=COLS)
        df["VALOR"]      = pd.Series(dtype=float)
        df["saldo_rest"] = pd.Series(dtype=float)
    else:
        df = pd.DataFrame(registros, columns=COLS)
        df["saldo_rest"] = df["VALOR"]

    return df


# ─────────────────────────────────────────────────────────────────────────────
# PARSER: RAZÃO CONTÁBIL (XLS) — filtra CONTA PARTIDA XX-2074
# ─────────────────────────────────────────────────────────────────────────────

LIMITE_LINHAS_XLS = 65536      # limite do formato .xls antigo: exportação maior que isso sai cortada


def _ler_planilha_razao(path):
    """Lê o Razão (.xls/.xlsx). Alguns .xls exportados pelo Protheus quebram o xlrd (AssertionError /
    "OLE2 inconsistency"); nesse caso o calamine lê normalmente."""
    erros = []
    for engine in ("xlrd", "calamine", None):
        try:
            return pd.read_excel(path, engine=engine, header=None)
        except Exception as e:                       # noqa: BLE001 — tenta o próximo leitor
            erros.append(f"{engine or 'openpyxl'}: {type(e).__name__} {e}".strip())
    raise ValueError("Não foi possível ler o Razão:\n" + "\n".join(erros))


def ler_razao(path, conta="2074", rotulo="PIX MAQUINETA", conta_exata=False):
    """
    Lê o Razão Modelo I (XLS) e extrai todos os lançamentos cuja
    CONTA PARTIDA contém `conta` (padrão 2074 = PIX Maquineta na contabilidade;
    a conciliação de cartões usa 2157). conta_exata=True exige o número inteiro
    (ex.: "31 - 2157" sim, "31 - 21570" não).

    Estrutura do arquivo:
      Linha PERIODO: informa o período e a conta contábil analisada
      Linha DATA:    cabeçalho das colunas de detalhe
      Linhas de lançamento: DATA | SEQUENCIA | LOTE | VOUCHER | DOC.NRO |
                             HISTORICO | CENTRO DE CUSTO | CONTA PARTIDA |
                             DEBITO | CREDITO
      Linha TOTAL ANTERIOR: rodapé da conta (ignorar)

    Regra de captura:
    - CONTA PARTIDA contém "2074"
    - Valor usado é sempre CREDITO (col 9); DEBITO é 0 nestes lançamentos
    - Data é formatada como dd/MM para o período em curso → completamos
      com o ano do cabeçalho PERIODO.
    """
    df_raw = _ler_planilha_razao(path)
    cortado = Path(str(path)).suffix.lower() == ".xls" and len(df_raw) >= LIMITE_LINHAS_XLS

    registros = []
    ano_atual = ""
    conta_atual = ""

    for i, row in df_raw.iterrows():
        r = [str(v).strip() if v is not None else "" for v in row]

        # ── Cabeçalho de período/conta ────────────────────────────────────────
        # Linha: ['PERIODO ', 'dd/mm/aaaa - dd/mm/aaaa', ..., 'CONTA ', 'NNN - DESCRICAO', ...]
        if str(r[0]).upper().startswith("PERIODO"):
            periodo = r[1]
            m_ano = re.search(r"(\d{4})", periodo)
            if m_ano:
                ano_atual = m_ano.group(1)
            conta_atual = r[7] if len(r) > 7 else ""
            continue

        # ── Linha de lançamento com CONTA PARTIDA *-2074 ─────────────────────
        col_cp = r[7]   # CONTA PARTIDA
        if conta_exata:
            if not re.search(rf"(?<!\d){re.escape(conta)}(?!\d)", col_cp):
                continue
        elif conta not in col_cp:
            continue

        # Deve ser linha de detalhe: col 0 é a data ("dd/MM" ou "dd/MM/aaaa", conforme a exportação)
        data_str = r[0].split(" ")[0]
        m_data = re.match(r"^(\d{1,2})/(\d{2})(?:/(\d{4}))?$", data_str)
        if not m_data:
            continue

        dia = m_data.group(1).zfill(2)
        mes = m_data.group(2)
        ano = m_data.group(3) or ano_atual
        data_completa = f"{dia}/{mes}/{ano}" if ano else data_str

        # Valores
        try:
            credito = float(str(r[9]).replace(",", ".")) if r[9] not in ("", "nan") else 0.0
        except ValueError:
            credito = 0.0
        try:
            debito = float(str(r[8]).replace(",", ".")) if r[8] not in ("", "nan") else 0.0
        except ValueError:
            debito = 0.0

        valor = credito if credito > 0 else debito
        if valor <= 0:
            continue

        voucher  = r[3]
        doc_nro  = r[4]
        hist     = r[5]
        seq      = r[1]

        registros.append({
            "origem":         "Razão",
            "referencia":     f"Voucher {voucher} / Doc {doc_nro}",
            "data":           data_completa,
            "valor":          round(valor, 2),
            "descricao":      (f"{rotulo} ({conta}) | {conta_atual} | "
                               f"{hist} | Seq {seq} | Doc {doc_nro}"),
            "conta_partida":  col_cp,
            "voucher":        voucher,
            "doc_nro":        doc_nro,
            "status":         "pendente",
            "par_banco":      "",
        })

    COLS = ["origem", "referencia", "data", "valor", "descricao",
            "conta_partida", "voucher", "doc_nro", "status", "par_banco"]
    if not registros:
        df = pd.DataFrame(columns=COLS)
        df["valor"] = pd.Series(dtype=float)
    else:
        df = pd.DataFrame(registros, columns=COLS)

    df["saldo_rest"] = df["valor"]
    if cortado:
        n = f"{LIMITE_LINHAS_XLS:,}".replace(",", ".")
        df.attrs["aviso"] = (f"O Razão tem {n} linhas, o limite do formato .xls: a exportação saiu cortada e parte "
                             "do período ficou de fora. Exporte em .xlsx (ou em partes menores) para conciliar o "
                             "período inteiro.")
    return df


# ─────────────────────────────────────────────────────────────────────────────
# CONCILIAÇÃO AUTOMÁTICA
# ─────────────────────────────────────────────────────────────────────────────

def conciliar_automatico(df_vendas, df_banco, tolerancia=0.01):
    dv = df_vendas.copy()
    db = df_banco.copy()

    # Só inicializa do zero se as colunas ainda não existem — caso já tenha
    # rodado conciliar_razao_por_dia (ou esta própria função) antes, preserva
    # o saldo_rest/status/par_* já conciliado, em vez de resetar tudo e
    # reabrir pendências que já foram fechadas.
    if "saldo_rest" not in dv.columns:
        dv["status"]     = "pendente"
        dv["par_banco"]  = ""
        dv["saldo_rest"] = dv["valor"]
    else:
        dv["status"]    = dv.get("status", "pendente").fillna("pendente")
        dv["par_banco"] = dv.get("par_banco", "").fillna("")
        dv["saldo_rest"] = dv["saldo_rest"].fillna(dv["valor"])

    if "saldo_rest" not in db.columns:
        db["status"]     = "pendente"
        db["par_venda"]  = ""
        db["saldo_rest"] = db["VALOR"]
    else:
        db["status"]    = db.get("status", "pendente").fillna("pendente")
        db["par_venda"] = db.get("par_venda", "").fillna("")
        db["saldo_rest"] = db["saldo_rest"].fillna(db["VALOR"])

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

        for ib, row_b in candidatos.iterrows():
            saldo_v = dv.at[iv, "saldo_rest"]
            saldo_b = db.at[ib, "saldo_rest"]
            if saldo_v <= tolerancia or saldo_b <= tolerancia:
                continue
            valor_match = min(saldo_v, saldo_b)
            par = novo_par()
            dv.at[iv, "par_banco"]  += ("," if dv.at[iv, "par_banco"] else "") + par
            dv.at[iv, "saldo_rest"]  = round(saldo_v - valor_match, 2)
            db.at[ib, "par_venda"]  += ("," if db.at[ib, "par_venda"] else "") + par
            db.at[ib, "saldo_rest"]  = round(saldo_b - valor_match, 2)

    def status_venda(row):
        if not row["par_banco"]:
            return "pendente"
        return "conciliado" if row["saldo_rest"] <= tolerancia else "parcial"

    def status_banco(row):
        if not row["par_venda"]:
            return "pendente"
        return "conciliado" if row["saldo_rest"] <= tolerancia else "parcial"

    dv["status"] = dv.apply(status_venda, axis=1)
    db["status"] = db.apply(status_banco, axis=1)

    return dv, db


# ─────────────────────────────────────────────────────────────────────────────
# CONCILIAÇÃO RAZÃO × BANCO — por agrupamento de dia
# ─────────────────────────────────────────────────────────────────────────────

def _normalizar_data(val):
    """Converte várias representações de data para objeto date, ou None."""
    import datetime as _datetime_mod
    # Já é date ou datetime
    if isinstance(val, _datetime_mod.datetime):
        return val.date()
    if isinstance(val, _datetime_mod.date):
        return val
    # Pandas Timestamp
    try:
        import pandas as _pd
        if isinstance(val, _pd.Timestamp):
            return val.date()
    except Exception:
        pass
    s = str(val).strip()
    # Remove parte de hora se presente: "2026-06-05 00:00:00" -> "2026-06-05"
    s = s.split(" ")[0].split("T")[0]
    for fmt in ("%d/%m/%Y", "%d/%m/%y", "%Y-%m-%d", "%m/%d/%Y", "%d/%m"):
        try:
            return _datetime_mod.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def _subset_sum(values_list, alvo, tolerancia=0.01):
    """
    Encontra um subconjunto de values_list (lista de (idx, valor)) cuja
    soma é igual a alvo (± tolerância).

    Estratégia em 3 camadas:
      1. Soma total == alvo → retorna tudo (caso mais comum no razão).
      2. Busca exata por subset-sum com limite de 2^20 combinações.
      3. Fallback: retorna tudo disponível para conciliação parcial.

    Retorna (escolhidos: list[(idx, valor)], acumulado: float, exato: bool)
    """
    from itertools import combinations

    soma_total = round(sum(v for _, v in values_list), 2)

    # Caso 1: soma total já é o alvo
    if abs(soma_total - alvo) <= tolerancia:
        return values_list, soma_total, True

    # Caso 2: subset-sum exato (só tenta se n pequeno o suficiente)
    n = len(values_list)
    if n <= 20:
        for r in range(1, n + 1):
            for combo in combinations(range(n), r):
                s = round(sum(values_list[i][1] for i in combo), 2)
                if abs(s - alvo) <= tolerancia:
                    escolhidos = [values_list[i] for i in combo]
                    return escolhidos, s, True

    # Caso 3: fallback parcial — retorna tudo disponível
    return values_list, soma_total, False


def conciliar_razao_por_dia(df_vendas, df_banco, tolerancia=0.01, col_data="DT_RECEB", prefixo="R"):
    """
    Conciliação especial para lançamentos do Razão (origem == 'Razão').
    col_data: coluna de data do banco (PIX Maquineta: DT_RECEB; cartões: DT_VENDA).
    prefixo: prefixo dos pares criados aqui (cartões usa "L", para não repetir os do agente).

    Cada linha do razão é um LOTE diário — a soma de N transações
    individuais do banco naquele mesmo dia.

    Algoritmo por dia:
      Para cada data com lotes do razão pendentes:
        1. Coleta todos os lotes do dia e todas as transações do banco do dia.
        2. Para cada lote (ordenado do maior para o menor) chama _subset_sum
           para encontrar o subconjunto exato de transações que fecha o lote.
        3. As transações usadas são marcadas e removidas do pool do dia.
        4. Se não achar subconjunto exato mas a soma total do pool cobrir
           o lote, faz conciliação parcial.
    """
    dv = df_vendas.copy()
    db = df_banco.copy()

    par_counter = [0]

    def novo_par(prefixo="R"):
        par_counter[0] += 1
        return f"{prefixo}{par_counter[0]:04d}"

    def _ap(df, idx, col, p):
        a = str(df.at[idx, col])
        df.at[idx, col] = f"{a},{p}" if a and a != "nan" else p

    # Normalizar datas
    db["_data_norm"] = db[col_data].apply(_normalizar_data)
    dv["_data_norm"] = dv["data"].apply(_normalizar_data)

    # Agrupa por data para processar todos os lotes do dia de uma vez
    datas_razao = (
        dv[(dv["origem"] == "Razão") & (dv["saldo_rest"] > tolerancia)]
        ["_data_norm"]
        .dropna()
        .unique()
    )

    for data_alvo in sorted(datas_razao):
        # Lotes do razão neste dia, do maior para o menor
        lotes_idx = dv[
            (dv["origem"] == "Razão") &
            (dv["_data_norm"] == data_alvo) &
            (dv["saldo_rest"] > tolerancia)
        ].sort_values("saldo_rest", ascending=False).index

        # Pool de transações do banco disponíveis neste dia
        pool_idx = list(
            db[
                (db["_data_norm"] == data_alvo) &
                (db["saldo_rest"] > tolerancia)
            ].index
        )

        for iv in lotes_idx:
            alvo = round(dv.at[iv, "saldo_rest"], 2)

            if not pool_idx:
                break

            # Monta lista (idx, saldo_rest) do pool atual
            pool = [(ib, round(db.at[ib, "saldo_rest"], 2)) for ib in pool_idx]

            escolhidos, acumulado, exato = _subset_sum(pool, alvo, tolerancia)

            # Só processa se cobriu pelo menos 95% do lote
            if acumulado < alvo * 0.95 - tolerancia:
                continue

            # Nunca consumir do pool mais do que o lote precisa: se o pool
            # somado excede o alvo (acumulado > alvo), descontamos de cada
            # transação do banco apenas a parte proporcional ao lote, e a
            # sobra fica disponível para outros lotes do mesmo dia.
            excesso = round(acumulado - alvo, 2)
            acumulado_aplicado = min(acumulado, alvo)

            par = novo_par(prefixo)

            if excesso > tolerancia and acumulado > 0:
                restante_excesso = excesso
                for k, (ib, contrib) in enumerate(escolhidos):
                    sb = db.at[ib, "saldo_rest"]
                    if k < len(escolhidos) - 1:
                        parte_excesso = round(excesso * (contrib / acumulado), 2)
                    else:
                        # último item absorve o resto do excesso (evita erro de arredondamento)
                        parte_excesso = restante_excesso
                    parte_excesso = min(parte_excesso, contrib)
                    restante_excesso = round(restante_excesso - parte_excesso, 2)

                    debito = round(contrib - parte_excesso, 2)
                    db.at[ib, "saldo_rest"] = round(sb - debito, 2)
                    _ap(db, ib, "par_venda", par)
                    db.at[ib, "status"] = (
                        "conciliado" if db.at[ib, "saldo_rest"] <= tolerancia
                        else "parcial"
                    )
                    if db.at[ib, "saldo_rest"] <= tolerancia:
                        pool_idx.remove(ib)
            else:
                for ib, contrib in escolhidos:
                    sb = db.at[ib, "saldo_rest"]
                    db.at[ib, "saldo_rest"] = round(sb - contrib, 2)
                    _ap(db, ib, "par_venda", par)
                    db.at[ib, "status"] = (
                        "conciliado" if db.at[ib, "saldo_rest"] <= tolerancia
                        else "parcial"
                    )
                    # Remove do pool se esgotado
                    if db.at[ib, "saldo_rest"] <= tolerancia:
                        pool_idx.remove(ib)

            sv = dv.at[iv, "saldo_rest"]
            dv.at[iv, "saldo_rest"] = round(sv - acumulado_aplicado, 2)
            _ap(dv, iv, "par_banco", par)
            dv.at[iv, "status"] = (
                "conciliado" if dv.at[iv, "saldo_rest"] <= tolerancia
                else "parcial"
            )

    db.drop(columns=["_data_norm"], inplace=True, errors="ignore")
    dv.drop(columns=["_data_norm"], inplace=True, errors="ignore")
    return dv, db


# ─────────────────────────────────────────────────────────────────────────────
# INTERFACE
# ─────────────────────────────────────────────────────────────────────────────
