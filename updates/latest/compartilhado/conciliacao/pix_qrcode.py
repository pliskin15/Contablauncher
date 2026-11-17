"""
core/conciliacao_pix_qrcode.py
Lógica pura de leitura e conciliação de PIX QR Code.
Sem dependências de UI.
"""

from __future__ import annotations

import re

import pandas as pd
import pdfplumber
from compartilhado.base.cancelamento import checar


# ─────────────────────────────────────────────────────────────────────────────
# HELPERS INTERNOS
# (independentes de core.helpers para que este módulo seja auto-suficiente)
# ─────────────────────────────────────────────────────────────────────────────

def _num(val) -> float:
    """Converte string numérica brasileira ou americana para float."""
    if val is None:
        return 0.0
    s = str(val).strip()
    if re.search(r"\d\.\d{3},\d", s):          # formato 1.234,56
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", ".")
    s = re.sub(r"[^\d.\-]", "", s)
    try:
        return float(s)
    except Exception:
        return 0.0


def _extrair_linhas_pdf(path: str) -> list[str]:
    """Extrai todas as linhas de texto de um PDF usando layout=True."""
    linhas: list[str] = []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            checar()
            texto = page.extract_text(layout=True) or ""
            linhas.extend(texto.splitlines())
    return linhas


def _ultimo_num_linha(linha: str) -> float:
    """Retorna o último número positivo encontrado na linha."""
    tokens = re.findall(r"\d{1,3}(?:\.\d{3})*,\d{2}|\d+,\d{2}|\d+\.\d{2}|\d+", linha)
    for tok in reversed(tokens):
        n = _num(tok)
        if n > 0:
            return n
    return 0.0


# ─────────────────────────────────────────────────────────────────────────────
# LEITURA — CUPOM FISCAL
# ─────────────────────────────────────────────────────────────────────────────

def ler_cupom_fiscal(path: str) -> pd.DataFrame:
    """
    Lê o relatório de Cupom Fiscal em PDF e extrai as linhas de VENDA PIX
    (excluindo VENDA PIX MAQUINETA).

    Lógica:
    - Detecta o número do cupom pela linha de cabeçalho do registro
      (padrão: número longo  número  número  palavra  condição  vendedor).
    - Ao encontrar "VENDA PIX" (sem "MAQUINETA"), registra o valor e zera
      o cupom corrente para evitar duplicatas.
    - Headers de página (RELATORIO CUPOM FISCAL, FILIAL/PERIODO, EMISSAO)
      NÃO zeram o cupom corrente.
    """
    linhas = _extrair_linhas_pdf(path)
    registros: list[dict] = []

    cupom_atual  = None
    cond_atual   = ""
    vender_atual = ""

    for linha in linhas:
        linha_strip = linha.strip()
        if not linha_strip:
            continue
        up = linha_strip.upper()

        # ── Cabeçalho de registro: captura número do cupom, condição e vendedor
        m = re.match(
            r"^(\d{3,})\s+\d{3,}\s+\d+\s+\w+\s+(\S+)\s+(\S+)",
            linha_strip,
        )
        if m:
            cupom_atual  = m.group(1)
            cond_atual   = m.group(2)
            vender_atual = m.group(3)
            continue

        # ── Linhas que zeram o cupom corrente (totais, seções)
        if any(t in up for t in [
            "TOTAL GERAL", "TOTAL :", "TOTAL:",
            "DESCRICAO", "TOTAIS", "CANCELADOS",
            "SERVICOS", "VENDAS",
        ]):
            cupom_atual = None
            continue

        # ── Headers de página — ignorar sem zerar cupom_atual
        if "RELATORIO CUPOM FISCAL" in up:
            continue
        if "FILIAL" in up and "PERIODO" in up:
            continue
        if "EMISSAO" in up:
            continue

        # ── Linha de pagamento PIX QR Code
        if "VENDA PIX" in up and "MAQUINETA" not in up:
            if not cupom_atual:
                continue
            valor = _ultimo_num_linha(linha_strip)
            if valor > 0:
                registros.append({
                    "origem":     "Cupom Fiscal",
                    "referencia": f"Cupom {cupom_atual}",
                    "valor":      round(valor, 2),
                    "descricao":  (
                        f"VENDA PIX | Cupom {cupom_atual} "
                        f"| Cond: {cond_atual} | Vend: {vender_atual}"
                    ),
                    "status":    "pendente",
                    "par_banco": "",
                })
                cupom_atual = None   # cada cupom gera no máximo 1 registro PIX

    df = pd.DataFrame(registros)
    if not df.empty:
        df["saldo_rest"] = df["valor"]
    return df


# ─────────────────────────────────────────────────────────────────────────────
# LEITURA — NOTA FISCAL
# ─────────────────────────────────────────────────────────────────────────────

def ler_nota_fiscal(path: str) -> pd.DataFrame:
    """
    Lê o relatório de Nota Fiscal em PDF e extrai as linhas de VENDA PIX
    (excluindo VENDA PIX MAQUINETA).
    """
    linhas = _extrair_linhas_pdf(path)
    registros: list[dict] = []

    nota_atual    = None
    cliente_atual = ""
    cond_atual    = ""

    for linha in linhas:
        linha_strip = linha.strip()
        if not linha_strip:
            continue
        up = linha_strip.upper()

        # ── Padrão completo de linha de NF
        m = re.match(
            r"^(\d{5,})\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(.+?)\s{2,}(\S+)\s+([\d\.,]+)",
            linha_strip,
        )
        if m:
            nota_atual    = m.group(1)
            cliente_atual = m.group(6).strip()
            cond_atual    = m.group(7).strip()
            continue

        # ── Padrão alternativo: linha começa com número de NF (≥5 dígitos)
        if re.match(r"^\d{5,}\s", linha_strip):
            partes = linha_strip.split()
            nums_ini = sum(1 for p in partes[:5] if re.match(r"^\d+$", p))
            if nums_ini >= 3:
                nota_atual    = partes[0]
                cliente_atual = " ".join(
                    p for p in partes[4:10] if not re.match(r"^[\d\.,]+$", p)
                )
                cond_atual = ""
            continue

        # ── Linha de pagamento PIX QR Code
        if "VENDA PIX" in up and "MAQUINETA" not in up:
            valor = _ultimo_num_linha(linha_strip)
            if valor > 0 and nota_atual:
                registros.append({
                    "origem":     "Nota Fiscal",
                    "referencia": f"NF {nota_atual}",
                    "valor":      round(valor, 2),
                    "descricao":  (
                        f"VENDA PIX | NF {nota_atual} "
                        f"| {cliente_atual} | Cond: {cond_atual}"
                    ),
                    "status":    "pendente",
                    "par_banco": "",
                })

    df = pd.DataFrame(registros)
    if not df.empty:
        df["saldo_rest"] = df["valor"]
    return df


# ─────────────────────────────────────────────────────────────────────────────
# LEITURA — RECIBOS
# ─────────────────────────────────────────────────────────────────────────────

def ler_recibos(path: str) -> pd.DataFrame:
    """
    Lê o relatório de Recibos em PDF e extrai entradas de DEP. PIX QRCOD.

    Lógica:
    - Detecta início de recibo pela linha que contém "DEP. PIX QRCOD".
    - Acumula o valor somando linhas de detalhe que começam com DPP/ANT,
      usando o índice fixo 9 dentro dos valores numéricos encontrados.
    """
    linhas = _extrair_linhas_pdf(path)
    registros: list[dict] = []
    recibo_atual: dict | None = None

    for linha in linhas:
        linha_limpa = linha.strip()
        up = linha_limpa.upper()

        # ── Detecta início de novo grupo de recibo
        m_recibo = re.match(r"^(\d+)\s+(\d+)\s+", linha_limpa)
        tem_texto = (
            bool(re.search(r"[A-Za-z]", linha_limpa.split(None, 2)[-1]))
            if m_recibo else False
        )

        if m_recibo and tem_texto:
            # Fecha recibo anterior se tiver valor
            if recibo_atual and recibo_atual["valor"] > 0:
                registros.append(recibo_atual)
            recibo_atual = None

            if "DEP. PIX QRCOD" in up:
                partes = linha_limpa.split()
                numero_recibo = partes[1]
                recibo_atual = {
                    "origem":     "Recibo",
                    "referencia": f"Recibo {numero_recibo}",
                    "valor":      0.0,
                    "descricao":  f"RECIBO PIX QRCOD | Recibo {numero_recibo}",
                    "status":     "pendente",
                    "par_banco":  "",
                }
            continue

        # ── Acumula valor nas linhas de detalhe do recibo corrente
        if recibo_atual and (up.startswith("DPP") or up.startswith("ANT")):
            nums = re.findall(r"\d{1,3}(?:\.\d{3})*,\d{2}", linha_limpa)
            INDICE_DEPOSITO = 9
            if len(nums) > INDICE_DEPOSITO:
                deposito = _num(nums[INDICE_DEPOSITO])
                recibo_atual["valor"] = round(recibo_atual["valor"] + deposito, 2)

    # Fecha último recibo pendente
    if recibo_atual and recibo_atual["valor"] > 0:
        registros.append(recibo_atual)

    df = pd.DataFrame(registros)
    if not df.empty:
        df["saldo_rest"] = df["valor"]
    return df


# ─────────────────────────────────────────────────────────────────────────────
# LEITURA — VENDAS (combina Cupom + NF + Recibo)
# ─────────────────────────────────────────────────────────────────────────────

def ler_vendas_pix(
    path_cupom: str,
    path_nota:  str,
    path_recibo: str = "",
) -> pd.DataFrame:
    """
    Combina as fontes de venda PIX (Cupom Fiscal, Nota Fiscal e Recibos)
    em um único DataFrame padronizado.
    """
    dfs: list[pd.DataFrame] = []

    if path_cupom:
        dfs.append(ler_cupom_fiscal(path_cupom))
    if path_nota:
        dfs.append(ler_nota_fiscal(path_nota))
    if path_recibo:
        dfs.append(ler_recibos(path_recibo))

    if not dfs:
        return pd.DataFrame()

    df = pd.concat(dfs, ignore_index=True)

    # Garante colunas de controle
    df["saldo_rest"] = df["valor"]
    df["par_banco"]  = ""
    df["status"]     = "pendente"
    return df


# ─────────────────────────────────────────────────────────────────────────────
# LEITURA — MOVIMENTO PIX (PDF do sistema bancário)
# ─────────────────────────────────────────────────────────────────────────────

def ler_mov_pix(path: str) -> pd.DataFrame:
    """
    Lê o relatório de movimento PIX QR Code em PDF.
    Usa extração posicional por coordenada X das colunas detectadas no cabeçalho.
    Mantém o mapeamento de colunas entre páginas (para PDFs multipágina sem
    repetição de cabeçalho).
    """
    registros: list[dict] = []

    COLUNAS = [
        "FILIAL", "DT_RECEB", "HR_RECEB", "VENDEDOR",
        "PEDIDO", "TXID", "DT_ENVIO", "HR_ENVIO", "VALOR",
    ]
    SEQUENCIAS = [
        (["DT", "RECEB."], "DT_RECEB"),
        (["HR", "RECEB."], "HR_RECEB"),
        (["DT", "ENVIO"],  "DT_ENVIO"),
        (["HR", "ENVIO"],  "HR_ENVIO"),
        (["FILIAL"],       "FILIAL"),
        (["VENDEDOR"],     "VENDEDOR"),
        (["PEDIDO"],       "PEDIDO"),
        (["TXID"],         "TXID"),
        (["VALOR"],        "VALOR"),
    ]

    col_x_global:   dict = {}
    faixas_global:  dict = {}

    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            checar()
            words = page.extract_words()
            if not words:
                continue

            # Agrupa palavras por linha (coordenada Y arredondada)
            linhas_words: dict[int, list] = {}
            for w in words:
                y = round(float(w["top"]), 0)
                linhas_words.setdefault(y, []).append(w)

            col_x:   dict = {}
            header_y      = None

            # Localiza cabeçalho da tabela nesta página
            for y in sorted(linhas_words):
                textos = " ".join(w["text"].upper() for w in linhas_words[y])
                if "TXID" in textos and "VALOR" in textos:
                    header_y = y
                    ws_linha = sorted(linhas_words[y], key=lambda w: float(w["x0"]))
                    tokens   = [w["text"].upper() for w in ws_linha]
                    for seq, col_nome in SEQUENCIAS:
                        for i in range(len(tokens) - len(seq) + 1):
                            if tokens[i : i + len(seq)] == seq:
                                if col_nome not in col_x:
                                    col_x[col_nome] = float(ws_linha[i]["x0"])
                                break
                    break

            # Atualiza mapeamento global se encontrou cabeçalho nesta página
            if col_x:
                col_x_global = col_x
                cols_ord     = sorted(col_x_global.items(), key=lambda kv: kv[1])
                faixas_global = {}
                for i, (col, x) in enumerate(cols_ord):
                    x_fim = cols_ord[i + 1][1] if i + 1 < len(cols_ord) else 9999
                    faixas_global[col] = (x - 5, x_fim)

            # Sem mapeamento → fallback texto puro
            if not col_x_global:
                texto = page.extract_text(layout=True) or ""
                _parsear_mov_pix_texto(texto, registros)
                continue

            # Processa linhas de dados usando o mapeamento global
            y_inicio = header_y if header_y is not None else -1

            for y in sorted(linhas_words):
                if y <= y_inicio:
                    continue

                ws          = linhas_words[y]
                texto_linha = " ".join(w["text"] for w in ws).upper()

                if any(t in texto_linha for t in [
                    "TOTAL", "PAGINA", "PÁGINA", "EMPRESA",
                    "FILIAL :", "PERIODO", "RELATORIO", "EMISSAO",
                ]):
                    continue

                reg = {c: "" for c in COLUNAS}
                for w in ws:
                    wx = float(w["x0"])
                    for col, (x_ini, x_fim) in faixas_global.items():
                        if x_ini <= wx < x_fim:
                            reg[col] = (reg[col] + " " + w["text"]).strip()
                            break

                valor  = _num(reg.get("VALOR", ""))
                txid   = reg.get("TXID",   "").strip()
                pedido = reg.get("PEDIDO", "").strip()

                if valor > 0 and (txid or pedido):
                    registros.append({
                        "FILIAL":     reg.get("FILIAL",   ""),
                        "DT_RECEB":   reg.get("DT_RECEB", ""),
                        "HR_RECEB":   reg.get("HR_RECEB", ""),
                        "VENDEDOR":   reg.get("VENDEDOR", ""),
                        "PEDIDO":     pedido,
                        "TXID":       txid,
                        "VALOR":      valor,
                        "status":     "pendente",
                        "par_venda":  "",
                        "saldo_rest": valor,
                    })

    COLS = [
        "FILIAL", "DT_RECEB", "HR_RECEB", "VENDEDOR",
        "PEDIDO", "TXID", "VALOR", "status", "par_venda", "saldo_rest",
    ]
    if not registros:
        df = pd.DataFrame(columns=COLS)
        df["VALOR"]      = pd.Series(dtype=float)
        df["saldo_rest"] = pd.Series(dtype=float)
    else:
        df = pd.DataFrame(registros, columns=COLS)
        df["saldo_rest"] = df["VALOR"]
    return df


def _parsear_mov_pix_texto(texto: str, registros: list) -> None:
    """Fallback: parseia relatório PIX como texto puro."""
    cabecalho = False
    for linha in texto.splitlines():
        up = linha.strip().upper()
        if not up:
            continue
        if "TXID" in up and "VALOR" in up:
            cabecalho = True
            continue
        if not cabecalho:
            continue
        if any(t in up for t in [
            "TOTAL", "PAGINA", "PÁGINA", "EMPRESA",
            "PERIODO", "RELATORIO", "EMISSAO",
        ]):
            continue

        # Padrão rígido
        m = re.match(
            r"^\s*(\d{2})\s+"
            r"(\d{2}/\d{2}/\d{4})\s+"
            r"(\S+)\s+(\S+)\s+(\S+)\s+(\S+)\s+"
            r"\S+\s+\S+\s+([\d\.,]+)\s*$",
            linha.strip(),
        )
        if m:
            valor = _num(m.group(7))
            if valor > 0:
                registros.append({
                    "FILIAL":     m.group(1),
                    "DT_RECEB":   m.group(2),
                    "HR_RECEB":   m.group(3),
                    "VENDEDOR":   m.group(4),
                    "PEDIDO":     m.group(5),
                    "TXID":       m.group(6),
                    "VALOR":      valor,
                    "status":     "pendente",
                    "par_venda":  "",
                    "saldo_rest": valor,
                })
            continue

        # Padrão flexível
        partes = linha.strip().split()
        if (
            len(partes) >= 6
            and re.match(r"^\d{2}$", partes[0])
            and re.match(r"^\d{2}/\d{2}/\d{4}$", partes[1])
        ):
            valor = _num(partes[-1])
            if valor > 0:
                registros.append({
                    "FILIAL":     partes[0],
                    "DT_RECEB":   partes[1],
                    "HR_RECEB":   partes[2] if len(partes) > 2 else "",
                    "VENDEDOR":   partes[3] if len(partes) > 3 else "",
                    "PEDIDO":     partes[4] if len(partes) > 4 else "",
                    "TXID":       partes[5] if len(partes) > 5 else "",
                    "VALOR":      valor,
                    "status":     "pendente",
                    "par_venda":  "",
                    "saldo_rest": valor,
                })


# ─────────────────────────────────────────────────────────────────────────────
# CONCILIAÇÃO AUTOMÁTICA
# ─────────────────────────────────────────────────────────────────────────────

def conciliar_automatico(
    df_vendas:  pd.DataFrame,
    df_banco:   pd.DataFrame,
    tolerancia: float = 0.01,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Casa cada linha de venda com linha(s) do banco pelo valor.
    Suporta conciliações parciais (um valor vendas → vários PIX ou vice-versa).

    Diferença importante em relação à versão anterior:
    - O filtro de candidatos usa df_banco["VALOR"] (valor original da linha)
      para encontrar o par, não o saldo_rest, garantindo que PIX já parcialmente
      usados ainda possam ser considerados para outros matches.
    """
    dv = df_vendas.copy()
    db = df_banco.copy()

    dv["status"]     = "pendente"
    dv["par_banco"]  = ""
    dv["saldo_rest"] = dv["valor"]

    db["status"]     = "pendente"
    db["par_venda"]  = ""
    db["saldo_rest"] = db["VALOR"]

    par_counter = [0]

    def novo_par() -> str:
        par_counter[0] += 1
        return f"P{par_counter[0]:04d}"

    for iv in dv.index:
        saldo_v = dv.at[iv, "saldo_rest"]
        if saldo_v <= tolerancia:
            continue

        # Candidatos: saldo disponível E valor original bate com saldo da venda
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

            dv.at[iv, "par_banco"]  += ("," if dv.at[iv, "par_banco"]  else "") + par
            dv.at[iv, "saldo_rest"]  = round(saldo_v - val, 2)
            db.at[ib, "par_venda"]  += ("," if db.at[ib, "par_venda"]  else "") + par
            db.at[ib, "saldo_rest"]  = round(saldo_b - val, 2)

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