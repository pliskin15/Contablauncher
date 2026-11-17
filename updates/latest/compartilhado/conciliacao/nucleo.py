"""
core/conciliacao_core.py
Lógica pura de parsing dos PDFs de vendas (Cupom Fiscal, Nota Fiscal, Recibo)
compartilhada pelos conciliadores de Cartões, PIX QR Code e PIX Maquineta.
Sem dependências de UI.
"""

from __future__ import annotations

import re

import pandas as pd

from compartilhado.base.helpers import num, extrair_linhas_pdf, ultimo_num_linha


# ─────────────────────────────────────────────────────────────────────────────
# GATILHOS POR TIPO DE CONCILIADOR
# ─────────────────────────────────────────────────────────────────────────────

GATILHOS_CARTAO = [
    "VENDA A CARTAO DEBITO",
    "VENDA A CARTAO DE CREDITO",
]

GATILHOS_PIX = [
    "VENDA A PIX",
    "RECEBIMENTO PIX",
    "PIX",
]

GATILHOS_PIX_MAQUINETA = [
    "VENDA A PIX MAQUINETA",
    "RECEBIMENTO PIX MAQUINETA",
    "PIX MAQUINETA",
]


# ─────────────────────────────────────────────────────────────────────────────
# CUPOM FISCAL
# ─────────────────────────────────────────────────────────────────────────────

def ler_cupom_fiscal(path: str, gatilhos: list[str], tipo_pagamento_fn) -> pd.DataFrame:
    """
    Lê um PDF de Cupom Fiscal e retorna DataFrame com os lançamentos
    que correspondem aos gatilhos fornecidos.

    Args:
        path: caminho do PDF
        gatilhos: lista de strings a verificar no início de cada linha
        tipo_pagamento_fn: função(linha_upper) -> str com o tipo de pagamento
    """
    linhas    = extrair_linhas_pdf(path)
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

        m_data = re.search(r"DATA\s*:\s*(\d{2}/\d{2}/\d{4})", up)
        if m_data:
            data_atual = m_data.group(1)
            continue

        m = re.match(r"^(\d{5,})\s+\d{5,}\s+\d+\s+\w+\s+(\S+)\s+(\S+)", linha_strip)
        if m:
            cupom_atual  = m.group(1)
            cond_atual   = m.group(2)
            vender_atual = m.group(3)
            continue

        if any(up.startswith(t) for t in [
            "TOTAL GERAL", "TOTAL :", "TOTAL:",
            "DESCRICAO", "TOTAIS", "CANCELADOS",
            "SERVICOS", "VENDAS",
        ]):
            cupom_atual = None
            continue

        for gatilho in gatilhos:
            if up.startswith(gatilho):
                if not cupom_atual:
                    break
                valor = ultimo_num_linha(linha_strip)
                if valor > 0:
                    registros.append({
                        "origem":     "Cupom Fiscal",
                        "referencia": f"Cupom {cupom_atual}",
                        "data":       data_atual,
                        "tipo":       tipo_pagamento_fn(up),
                        "valor":      round(valor, 2),
                        "descricao":  (
                            f"{gatilho.title()} | Cupom {cupom_atual} "
                            f"| Cond: {cond_atual} | Vend: {vender_atual}"
                        ),
                        "status":    "pendente",
                        "par_banco": "",
                    })
                break

    return pd.DataFrame(registros)


# ─────────────────────────────────────────────────────────────────────────────
# NOTA FISCAL
# ─────────────────────────────────────────────────────────────────────────────

def ler_nota_fiscal(path: str, gatilhos: list[str], tipo_pagamento_fn) -> pd.DataFrame:
    """
    Lê um PDF de Nota Fiscal e retorna DataFrame com os lançamentos
    que correspondem aos gatilhos fornecidos.
    """
    linhas    = extrair_linhas_pdf(path)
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

        m_data = re.match(r"^(\d{2}/\d{2}/\d{4})$", linha_strip.strip())
        if m_data:
            data_atual = m_data.group(1)
            continue

        m = re.match(
            r"^(\d{5,})\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(.+?)\s{2,}(\S+)\s+([\d\.,]+)",
            linha_strip,
        )
        if m:
            nota_atual    = m.group(1)
            cliente_atual = m.group(6).strip()
            cond_atual    = m.group(7).strip()
            continue

        if re.match(r"^\d{5,}\s", linha_strip):
            partes   = linha_strip.split()
            nums_ini = sum(1 for p in partes[:6] if re.match(r"^\d+$", p))
            if nums_ini >= 4:
                nota_atual    = partes[0]
                cliente_atual = " ".join(
                    p for p in partes[4:10] if not re.match(r"^[\d\.,]+$", p)
                )
                cond_atual = ""
            continue

        for gatilho in gatilhos:
            if up.startswith(gatilho):
                if not nota_atual:
                    break
                valor = ultimo_num_linha(linha_strip)
                if valor > 0:
                    registros.append({
                        "origem":     "Nota Fiscal",
                        "referencia": f"NF {nota_atual}",
                        "data":       data_atual,
                        "tipo":       tipo_pagamento_fn(up),
                        "valor":      round(valor, 2),
                        "descricao":  (
                            f"{gatilho.title()} | NF {nota_atual} "
                            f"| Cliente: {cliente_atual} | Cond: {cond_atual}"
                        ),
                        "status":    "pendente",
                        "par_banco": "",
                    })
                break

    return pd.DataFrame(registros)


# ─────────────────────────────────────────────────────────────────────────────
# RECIBO
# ─────────────────────────────────────────────────────────────────────────────

def ler_recibo(
    path: str,
    gatilhos: list[str],
    tipo_pagamento_fn,
    indice_deposito: int = 9,
) -> pd.DataFrame:
    """
    Lê um PDF de Relatório de Recibos e retorna DataFrame com os lançamentos
    que correspondem aos gatilhos fornecidos.

    Layout esperado de cada recibo no PDF:
        <num> <num_recibo> ... <texto do gatilho> ...   (linha de cabeçalho)
        DPP/ANT ... <valores separados por vírgula decimal...>   (linha(s) de depósito)

    O valor do recibo é a soma dos valores encontrados na posição
    `indice_deposito` de cada linha "DPP"/"ANT" seguinte ao cabeçalho.

    Args:
        path: caminho do PDF
        gatilhos: lista de strings a procurar (contém, não precisa ser no início)
                  na linha de cabeçalho do recibo
        tipo_pagamento_fn: função(linha_upper) -> str com o tipo de pagamento
        indice_deposito: índice (0-based) da coluna de valor na linha DPP/ANT.
                         Padrão 9, que corresponde ao layout do relatório de
                         Recibos usado no conciliador PIX QR Code.
    """
    linhas    = extrair_linhas_pdf(path)
    registros = []

    recibo_atual = None

    for linha in linhas:
        linha_limpa = linha.strip()
        if not linha_limpa:
            continue
        up = linha_limpa.upper()

        m_recibo = re.match(r"^(\d+)\s+(\d+)\s+", linha_limpa)
        tem_texto_apos = (
            bool(re.search(r"[A-Za-z]", linha_limpa.split(None, 2)[-1]))
            if m_recibo else False
        )

        if m_recibo and tem_texto_apos:
            if recibo_atual and recibo_atual["valor"] > 0:
                registros.append(recibo_atual)
            recibo_atual = None

            if any(gatilho in up for gatilho in gatilhos):
                partes         = linha_limpa.split()
                numero_recibo  = partes[1]
                recibo_atual = {
                    "origem":     "Recibo",
                    "referencia": f"Recibo {numero_recibo}",
                    "data":       "",
                    "tipo":       tipo_pagamento_fn(up),
                    "valor":      0.0,
                    "descricao":  f"RECIBO | Recibo {numero_recibo}",
                    "status":     "pendente",
                    "par_banco":  "",
                }
            continue

        if recibo_atual and (up.startswith("DPP") or up.startswith("ANT")):
            nums = re.findall(r"\d{1,3}(?:\.\d{3})*,\d{2}", linha_limpa)
            if len(nums) > indice_deposito:
                deposito = num(nums[indice_deposito])
                recibo_atual["valor"] = round(recibo_atual["valor"] + deposito, 2)

    if recibo_atual and recibo_atual["valor"] > 0:
        registros.append(recibo_atual)

    df = pd.DataFrame(registros)
    if not df.empty:
        df["saldo_rest"] = df["valor"]
    return df


# ─────────────────────────────────────────────────────────────────────────────
# HELPERS DE TIPO — usados pelos conciliadores específicos
# ─────────────────────────────────────────────────────────────────────────────

def tipo_cartao(up: str) -> str:
    return "Débito" if "DEBITO" in up else "Crédito"


def tipo_pix(_up: str) -> str:
    return "PIX"


def tipo_pix_maquineta(_up: str) -> str:
    return "PIX Maquineta"