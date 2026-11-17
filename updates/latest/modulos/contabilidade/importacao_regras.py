"""
importacao_regras.py — Leitor de DI (BAP/Padrão) das Importações, sem interface.

    parse_pdf_fields / parse_bap_produtos — leitura do extrato da DI (PDF)
    ler_pesos_invoice — pesos reais por código de produto (Excel da invoice, opcional)
    calcular          — rateio de frete/seguro/Siscomex/despesas por item, ICMS-ST, VTN e custo unitário
    linhas_exportacao — a tabela de produtos (INPUT) exportada em XLSX
    resumo            — o texto "Informações-chave"

As regras são as da tela antiga (core/app.py), que passou a importar daqui; usadas também pela tela
nova (ui_qt/importacoes.py).
"""
from __future__ import annotations

import os
import re
import traceback
from collections import Counter
from datetime import datetime
from decimal import Decimal

try:
    import pandas as pd
    PANDAS_OK = True
except Exception:
    PANDAS_OK = False

try:
    from pypdf import PdfReader
    PDF_OK = True
except Exception:
    PDF_OK = False

APP_TITLE = "Leitor de DI – BAP/Padrão"

ESTADOS = ["Amazonas", "Roraima"]

ESTADO_TO_UF = {
    "Amazonas": "AM",
    "Roraima": "RR",
}

# =========================
# Helpers
# =========================
def _to_float_ptbr(num_str, default=None):
    """
    Converte string numerica para float, suportando:
      - Formato pt-BR com ponto de milhar e virgula decimal: "1.713,00" -> 1713.0
      - Formato pt-BR sem ponto de milhar:                  "17,13"    -> 17.13
      - Formato americano (ponto decimal, sem virgula):      "17.13"    -> 17.13
      - Inteiros simples:                                    "11"       -> 11.0
    """
    if num_str is None:
        return default
    s = str(num_str).strip()
    if not s:
        return default
    try:
        has_comma = ',' in s
        has_dot   = '.' in s

        if has_comma and has_dot:
            # Ex: "1.713,00" -- ponto e milhar, virgula e decimal
            s = s.replace('.', '').replace(',', '.')
        elif has_comma and not has_dot:
            # Ex: "17,13" -- virgula e decimal (pt-BR sem milhar)
            s = s.replace(',', '.')
        elif has_dot and not has_comma:
            # Ex: "17.13" (americano) ou "1.713" (milhar pt-BR sem decimais)
            # Heuristica: exatamente 3 digitos apos o ponto => milhar
            parts = s.split('.')
            if len(parts) == 2 and len(parts[1]) == 3 and parts[0].lstrip('-').isdigit() and parts[1].isdigit():
                s = s.replace('.', '')   # remove separador de milhar
            # else: mantem como float americano (ex: "17.13", "332134.0")
        # else: sem virgula nem ponto => inteiro, mantem como esta

        return float(Decimal(s))
    except Exception:
        return default


def _extract_text(pdf_path: str) -> str:
    reader = PdfReader(pdf_path)
    return "\n".join([(p.extract_text() or "") for p in reader.pages])


def _deaccent(s: str) -> str:
    import unicodedata
    if s is None:
        return ""
    return unicodedata.normalize('NFKD', s).encode('ascii', 'ignore').decode('ascii')


def contar_produtos_por_mmnp(texto: str):
    if not texto:
        return None
    try:
        padrao = re.compile(r"\(\s*MM/N\s*/\s*POL\.?\s*\)", flags=re.I)
        return len(padrao.findall(texto))
    except Exception:
        return None

# =========================
# Parser geral do PDF
# =========================
def parse_pdf_fields(pdf_path: str, modelo: str = "Amazonas") -> dict:
    text = _extract_text(pdf_path) or ""
    text_noacc = _deaccent(text)
    out: dict = {}
    out["modelo_estado"] = modelo
    m = re.search(r"Quantidade de Ad[ií]c[aã]es:\s*(\d+)", text, flags=re.I)
    if not m:
        m = re.search(r"Quantidade de Adicoes:\s*(\d+)", text_noacc, flags=re.I)
    out["quantidade_adicoes"] = int(m.group(1)) if m else None

    # 2) CARGA
    m = re.search(r"Embalagem:.*?Quantidade:\s*(\d+)", text, flags=re.S | re.I)
    out["carga_quantidade"] = int(m.group(1)) if m else None

    m = re.search(r"Peso\s+L[ií]quido:\s*([\d\.,]+)\s*K[gG]", text, flags=re.I)
    if not m:
        m = re.search(r"Peso\s+Liquido:\s*([\d\.,]+)\s*K[gG]", text_noacc, flags=re.I)
    out["carga_peso_liquido_kg"] = _to_float_ptbr(m.group(1)) if m else None

    # 3) DEMONSTRATIVO DE CÁLCULO (NA MOEDA)
    block_m = re.search(
        r"DEMONSTRATIVO DE CALCULO[\s\S]*?NA MOEDA[\s\S]*?(FOB[\s\S]*?)\n\*{5,}",
        text, flags=re.I,
    )
    moeda = {}
    if block_m:
        block = block_m.group(1)
        for key in ["FOB", "FRETE", "SEGURO", "CIF"]:
            lm = re.search(rf"^{key}[^\n]*$", block, flags=re.M | re.I)
            if lm:
                nums = re.findall(r"[\d\.]+,\d{2,}", lm.group(0))
                if nums:
                    moeda[key.lower()] = _to_float_ptbr(nums[-1])

        acrescimos_rs = 0.0
        for lm in re.finditer(r"^ACRESCIMO[^\n]*$", block, flags=re.M | re.I):
            nums = re.findall(r"[\d\.]+,\d{2,}", lm.group(0))
            if nums:
                acrescimos_rs += _to_float_ptbr(nums[-1]) or 0.0
        if acrescimos_rs:
            moeda["acrescimo"] = acrescimos_rs
        out["moeda_real"] = moeda

    # 4) Taxa US$ e SISCOMEX
    m = re.search(r"TAXA DO US\$\s*:\s*([\d,]+)\s*-\s*(\d{2}/\d{2}/\d{4})", text)
    if not m:
        m = re.search(r"TAXA DO US\$\s*:\s*([\d,]+)\s*-\s*(\d{2}/\d{2}/\d{4})", text_noacc)
    if m:
        out["taxa_usd"] = _to_float_ptbr(m.group(1))
        out["taxa_usd_data"] = m.group(2)

    m = re.search(r"TAXA DE UTILIZACAO[^\d]*R\$\s*([\d\.]+,\d{2,})", text, flags=re.I)
    if not m:
        m = re.search(r"TAXA DE UTILIZACAO[^\d]*R\$\s*([\d\.]+,\d{2,})", text_noacc, flags=re.I)
    out["taxa_utilizacao_siscomex_rs"] = _to_float_ptbr(m.group(1)) if m else None

    # 5) II e IPI (geral – primeira ocorrência)
    m = re.search(
        r"Imposto de Importa[cç][aã]o\s*\nRegime de Tributa[cç][aã]o:\s*([^\n]+)\nAl[ií]quota[^:]*:\s*([\d\.,]+)%",
        text, flags=re.I,
    )
    if not m:
        m = re.search(
            r"Imposto de Importacao\s*\nRegime de Tributacao:\s*([^\n]+)\nAliquota[^:]*:\s*([\d\.,]+)%",
            text_noacc, flags=re.I,
        )
    if m:
        out["ii_regime"] = m.group(1).strip()
        out["ii_aliquota_percent"] = _to_float_ptbr(m.group(2))

    m_reg = re.search(
        r"Imposto sobre Produtos Industrializados\s*\nRegime de Tributa[cç][aã]o:\s*([^\n]+)",
        text, flags=re.I,
    )
    if not m_reg:
        m_reg = re.search(
            r"Imposto sobre Produtos Industrializados\s*\nRegime de Tributacao:\s*([^\n]+)",
            text_noacc, flags=re.I,
        )
    if m_reg:
        out["ipi_regime"] = m_reg.group(1).strip()

    m_aliq = re.search(r"Al[ií]quota\s*Advalorem\s*\(TIPI\)\s*([\d\.,]+)%", text, flags=re.I)
    if not m_aliq:
        m_aliq = re.search(r"Aliquota\s*Advalorem\s*\(TIPI\)\s*([\d\.,]+)%", text_noacc, flags=re.I)
    if m_aliq:
        out["ipi_aliquota_percent"] = _to_float_ptbr(m_aliq.group(1))

    # 6) PIS/COFINS geral (primeira adição como referência)
    m = re.search(
        r"Dados Gerais Pis e Cofins\s*\nBase de C[áa]lculo:\s*R\$\s*([\d\.\,]+).*?\nRegime de Tributa[cç][aã]o:\s*([^\n]+)",
        text, flags=re.S | re.I,
    )
    if not m:
        m = re.search(
            r"Dados Gerais Pis e Cofins\s*\nBase de Calculo:\s*R\$\s*([\d\.\,]+).*?\nRegime de Tributacao:\s*([^\n]+)",
            text_noacc, flags=re.S | re.I,
        )
    if m:
        out["piscofins_base_calculo_rs"] = _to_float_ptbr(m.group(1))
        out["piscofins_regime"] = m.group(2).strip()

    m = re.search(r"Pis/Pasep\s*\nAl[ií]quota AdValorem:\s*([\d\.,]+)%", text, flags=re.I)
    if not m:
        m = re.search(r"Pis/Pasep\s*\nAliquota AdValorem:\s*([\d\.,]+)%", text_noacc, flags=re.I)
    if m:
        out["pis_aliquota_percent"] = _to_float_ptbr(m.group(1))

    m = re.search(r"Cofins\s*\nAl[ií]quota AdValorem:\s*([\d\.,]+)%", text, flags=re.I)
    if not m:
        m = re.search(r"Cofins\s*\nAliquota AdValorem:\s*([\d\.,]+)%", text_noacc, flags=re.I)
    if m:
        out["cofins_aliquota_percent"] = _to_float_ptbr(m.group(1))

    # 7) ADIÇÕES por bloco (peso e base PIS/COFINS de cada adição)
    adicoes = _parse_adicoes_blocos(text, text_noacc, out.get("modelo_estado", "Amazonas"))
    if adicoes:
        out["adicoes"] = adicoes

    # 8) Importador
    cnpj_m = re.search(r"CNPJ\s*[:\-]?\s*([\d\./\-]+)", text, flags=re.I)
    if not cnpj_m:
        cnpj_m = re.search(r"CNPJ\s*[:\-]?\s*([\d\./\-]+)", text_noacc, flags=re.I)
    if cnpj_m:
        out["cnpj_importador"] = re.sub(r"\D", "", cnpj_m.group(1))

    # 9) Fabricante
    fab_m = re.search(r"Fabricante/Produtor\s*\nNome:\s*([^\n]+)", text, flags=re.I)
    if not fab_m:
        fab_m = re.search(r"Fabricante/Produtor\s*\nNome:\s*([^\n]+)", text_noacc, flags=re.I)
    if fab_m:
        out["fabricante"] = fab_m.group(1).strip()
    else:
        # fallback genérico
        fab_m2 = re.search(r"(?:Exportador|Fabricante|Produtor)\s*:?\s*([^\n]+)", text, flags=re.I)
        if fab_m2:
            out["fabricante"] = fab_m2.group(1).strip()

    # 10) Contagem por MM/N/POL.
    try:
        out["produtos_qtd_por_mmnp"] = contar_produtos_por_mmnp(text)
    except Exception:
        out["produtos_qtd_por_mmnp"] = None

    return out


def _parse_adicoes_blocos(text: str, text_noacc: str, modelo: str = "Amazonas") -> list:
    """
    Extrai bloco por adição (cabeçalho 'Adição: DI/NNN').
    Para cada bloco captura:
      - peso_liquido_kg
      - piscofins_base_calculo_rs_item
      - vcmv_usd (valor total da adição em USD)
      - lista de itens de descrição (qtde + VUCV)
    """
    PAT_ADICAO = re.compile(
        r"(Adi[cç][aã]o:\s*[\d/\-]+\s*/\s*(\d{3})[\s\S]*?)(?=\nAdi[cç][aã]o:|\Z)",
        flags=re.I,
    )
    matches = list(PAT_ADICAO.finditer(text))
    if not matches:
        matches = list(PAT_ADICAO.finditer(text_noacc))

    adicoes = []
    for mblk in matches:
        blk = mblk.group(1)
        adicao_str = mblk.group(2)

        # Peso líquido da adição
        mp = re.search(
            r"Peso\s+L[ií]quido\s+da\s+Adi[cç][aã]o\s*:\s*([\d\.\,]+)\s*K[gG]",
            blk, flags=re.I,
        )
        if not mp:
            mp = re.search(
                r"Peso\s+Liquido\s+da\s+Adicao\s*:\s*([\d\.\,]+)\s*K[gG]",
                _deaccent(blk), flags=re.I,
            )
        peso_liq = _to_float_ptbr(mp.group(1)) if mp else None

        # VCMV (valor total da adição em USD)
        mv = re.search(r"V[C]?MV:\s*([\d\.,]+)\s*(?:DOLAR|D[ÓO]LAR)\b", blk, flags=re.I)
        vcmv_usd = _to_float_ptbr(mv.group(1)) if mv else None

        # Base PIS/COFINS do item
        mbc = re.search(r"Base de C[áa]lculo:\s*R\$\s*([\d\.,]+)", blk, flags=re.I)
        if not mbc:
            mbc = re.search(r"Base de Calculo:\s*R\$\s*([\d\.,]+)", _deaccent(blk), flags=re.I)
        bc_piscofins = _to_float_ptbr(mbc.group(1)) if mbc else None

        # Itens de descrição (múltiplos por adição no BAP)
        itens_desc = _parse_desc_items(blk, modelo)

        adicoes.append({
            "adicao": adicao_str,
            "peso_liquido_kg": peso_liq,
            "vcmv_usd": vcmv_usd,
            "piscofins_base_calculo_rs_item": bc_piscofins,
            "itens_desc": itens_desc,
            # Para compatibilidade com código anterior (usa 1º item quando há só 1)
            "descricao_qtde": itens_desc[0]["qtde"] if itens_desc else None,
            "descricao_vucv_usd": itens_desc[0]["vucv_usd"] if itens_desc else None,
        })

    return sorted(adicoes, key=lambda x: x.get("adicao") or "")


def _parse_desc_items(blk: str, modelo: str = "Amazonas") -> list:
    """
    Dentro de um bloco de adição, extrai cada linha de produto:
      Amazonas: Qtde: X  VUCV: Y  DESCRICAO, CODIGO_MODELO, CODIGO_PRODUTO
      Roraima:  Qtde: X  VUCV: Y  DESCRICAO, MARCA: BAP - CODIGO
    Retorna lista de dicts com qtde, vucv_usd e produto_codigo.
    """
    blk_noacc = _deaccent(blk)

    # Encontra a seção de Descrição Detalhada
    sec_m = re.search(
        r"Descri[cç][aã]o\s+Detalhada\s+da\s+Mercadoria([\s\S]*?)(?=Imposto de Importa|Dados Gerais|\Z)",
        blk, flags=re.I,
    )
    if not sec_m:
        sec_m = re.search(
            r"Descricao\s+Detalhada\s+da\s+Mercadoria([\s\S]*?)(?=Imposto de Importa|Dados Gerais|\Z)",
            blk_noacc, flags=re.I,
        )
    if not sec_m:
        return []

    sec = sec_m.group(1)

    # Divide por ocorrências de "Qtde:"
    # Cada chunk: "Qtde: X  VUCV: Y \n DESCRICAO, MODELO, CODIGO"
    chunks = re.split(r"(?m)^(?=\s*Qtde\s*:)", sec)

    itens = []
    for chunk in chunks:
        chunk = chunk.strip()
        if not chunk:
            continue

        # Qtde
        m_q = re.search(r"Qtde\s*:\s*([\d\.,]+)", chunk, flags=re.I)
        if not m_q:
            continue
        qtde = _to_float_ptbr(m_q.group(1))

        # VUCV (valor unitário)
        m_v = re.search(r"VUCV\s*:\s*([\d\.,]+)", chunk, flags=re.I)
        vucv_usd = _to_float_ptbr(m_v.group(1)) if m_v else None

        # Última linha não-vazia e não-heading com vírgula → código = penúltimo token
        produto_codigo = ""
        desc_linha = ""
        linhas = [ln for ln in chunk.splitlines() if ln.strip()]
        _headings = re.compile(
            r"^(imposto|dados gerais|descri|demonstrativo|taxa|pis|cofins|ipi|qtde|vucv|vcmv)\b",
            flags=re.I,
        )
        for ln in reversed(linhas):
            s = ln.strip()
            if not s or _headings.match(s):
                continue
            if "," in s:
                desc_linha = s
                break

        if desc_linha:
            if modelo == "Roraima":
                # Tenta primeiro o formato "- CODIGO. MARCA:" (ex: "- FLU6002. MARCA: BAP.")
                m_cod = re.search(
                    r'-\s+([A-Z0-9]{2,15})\.\s+MARCA:',
                    chunk,
                    flags=re.I
                )
                if m_cod:
                    produto_codigo = m_cod.group(1).upper()
                else:
                    # Tenta formato "MARCA: BAP - CODIGO" (ex: "MARCA: BAP - PIV5087")
                    m_cod = re.search(
                        r'MARCA\s*:\s*BAP\s*-\s*([A-Z0-9\-]{2,20})',
                        chunk,
                        flags=re.I
                    )
                    if m_cod:
                        produto_codigo = m_cod.group(1).strip().upper()
                    else:
                        # fallback: penúltimo token por vírgula
                        partes = [p.strip().rstrip(".;") for p in desc_linha.split(",")]
                        if len(partes) >= 2:
                            produto_codigo = partes[-2]
                        elif len(partes) == 1:
                            produto_codigo = partes[-1]
            else:
                # Amazonas: formato "MARCA: BAP - PN: BAN14578D"
                m_cod = re.search(
                    r'(?:MARCA\s*:\s*BAP\s*-\s*)?PN\s*:\s*([A-Z0-9\-]{2,20})',
                    chunk,
                    flags=re.I
                )
                if m_cod:
                    produto_codigo = m_cod.group(1).strip().upper()
                else:
                    # Tenta formato legado "- CODIGO. MARCA:"
                    m_cod = re.search(
                        r'-\s+([A-Z0-9]{2,10})\.\s+MARCA:',
                        chunk,
                        flags=re.I
                    )
                    if m_cod:
                        produto_codigo = m_cod.group(1).upper()
                    else:
                        # fallback: penúltimo token por vírgula
                        partes = [p.strip().rstrip(".;") for p in desc_linha.split(",")]
                        if len(partes) >= 2:
                            produto_codigo = partes[-2]
                        elif len(partes) == 1:
                            produto_codigo = partes[-1]

        itens.append({
            "qtde": qtde,
            "vucv_usd": vucv_usd,
            "produto_codigo": produto_codigo,
            "desc_linha": desc_linha,
        })
    return itens


# =========================
# Parser BAP (produtos expandidos)
# =========================
def parse_bap_produtos(texto_pdf: str, modelo: str = "Amazonas") -> list:
    """
    Para BAP: lê cada adição e expande seus itens de descrição em uma lista plana.
    Cada item terá: adicao, qtde, vucv_usd, produto_codigo, peso_liq (rateado por qtde dentro da adição).
    """
    text_noacc = _deaccent(texto_pdf)

    PAT_ADICAO = re.compile(
        r"(Adi[cç][aã]o:\s*[\d/\-]+\s*/\s*(\d{3})[\s\S]*?)(?=\nAdi[cç][aã]o:|\Z)",
        flags=re.I,
    )
    matches = list(PAT_ADICAO.finditer(texto_pdf))
    if not matches:
        matches = list(PAT_ADICAO.finditer(text_noacc))

    itens_planos = []

    for mblk in matches:
        blk = mblk.group(1)
        adicao_str = mblk.group(2)

        # Peso total da adição
        mp = re.search(
            r"Peso\s+L[ií]quido\s+da\s+Adi[cç][aã]o\s*:\s*([\d\.\,]+)\s*K[gG]",
            blk, flags=re.I,
        )
        if not mp:
            mp = re.search(
                r"Peso\s+Liquido\s+da\s+Adicao\s*:\s*([\d\.\,]+)\s*K[gG]",
                _deaccent(blk), flags=re.I,
            )
        peso_liq_adicao = _to_float_ptbr(mp.group(1)) if mp else 0.0

        # Base PIS/COFINS da adição
        mbc = re.search(r"Base de C[áa]lculo:\s*R\$\s*([\d\.,]+)", blk, flags=re.I)
        if not mbc:
            mbc = re.search(r"Base de Calculo:\s*R\$\s*([\d\.,]+)", _deaccent(blk), flags=re.I)
        bc_piscofins = _to_float_ptbr(mbc.group(1)) if mbc else 0.0

        itens_desc = _parse_desc_items(blk, modelo)
        if not itens_desc:
            # adição sem itens identificados → skip silencioso
            continue

        # Rateia o peso da adição proporcional à qtde de cada item
        qtde_total_adicao = sum(i["qtde"] or 0.0 for i in itens_desc) or 1.0
        piscofins_total_adicao = bc_piscofins or 0.0

        for it in itens_desc:
            qtde_i = it["qtde"] or 0.0
            prop = (qtde_i / qtde_total_adicao) if qtde_total_adicao > 0 else 0.0
            peso_i = (peso_liq_adicao or 0.0) * prop
            bc_i = piscofins_total_adicao * prop

            itens_planos.append({
                "adicao": adicao_str,
                "descricao_qtde": qtde_i,
                "descricao_vucv_usd": it["vucv_usd"],
                "produto_codigo": it["produto_codigo"],
                "peso_liquido_kg": peso_i,
                "piscofins_base_calculo_rs_item": bc_i,
            })

    return itens_planos


# =========================
# Invoice (Excel): pesos reais por código
# =========================
def ler_pesos_invoice(caminho: str) -> tuple[dict, str | None]:
    """
    Lê o Excel da invoice e retorna ({cod_produto: peso_kg}, aviso).
    Procura colunas 'Cod. Produto' e 'Peso' (case-insensitive, ignora espaços).
    Aceita vírgula ou ponto como separador decimal. Sem arquivo (ou sem pandas): ({}, None).
    """
    if not caminho or not PANDAS_OK:
        return {}, None
    try:
        # Tenta ler sem cabeçalho fixo para encontrar a linha correta
        df_raw = pd.read_excel(caminho, header=None, dtype=str)

        # Encontra a linha que contém os cabeçalhos
        header_row = None
        col_cod = None
        col_peso = None
        for i, row in df_raw.iterrows():
            for j, cell in enumerate(row):
                if isinstance(cell, str) and "cod" in cell.lower() and "produto" in cell.lower():
                    header_row = i
                    col_cod = j
                if isinstance(cell, str) and "peso" in cell.lower():
                    if header_row == i:  # mesma linha
                        col_peso = j
            if header_row is not None and col_cod is not None and col_peso is not None:
                break

        if header_row is None or col_cod is None or col_peso is None:
            return {}, ("Não foi possível encontrar as colunas 'Cod. Produto' e 'Peso' na planilha.\n"
                        "Verifique se os cabeçalhos estão corretos.")

        # Lê os dados abaixo do cabeçalho
        pesos = {}
        for i in range(header_row + 1, len(df_raw)):
            cod = df_raw.iat[i, col_cod]
            peso = df_raw.iat[i, col_peso]
            if pd.isna(cod) or cod is None or str(cod).strip() == "":
                continue
            cod_str = str(cod).strip().upper()
            peso_f = _to_float_ptbr(str(peso).strip()) if peso and not pd.isna(peso) else None
            if cod_str and peso_f is not None:
                pesos[cod_str] = pesos.get(cod_str, 0.0) + peso_f

        return pesos, None

    except Exception as e:
        return {}, f"Erro ao ler a planilha da invoice:\n{e}"


def _apportion_to_cents(total, weights):
    total = float(total or 0.0)
    n = len(weights)
    if n == 0:
        return []
    sum_w = sum(weights)
    if sum_w <= 0:
        base = int(round(total * 100.0))
        q, r = divmod(base, n)
        cents = [q] * n
        for i in range(r):
            cents[i] += 1
        return [c / 100.0 for c in cents]
    raw = [(total * (w / sum_w)) for w in weights]
    floor_cents = [int(x * 100 // 1) for x in raw]
    remainder = int(round(total * 100)) - sum(floor_cents)
    order = sorted(range(n), key=lambda i: (raw[i] * 100 - floor_cents[i]), reverse=True)
    for i in range(max(0, remainder)):
        floor_cents[order[i % n]] += 1
    return [c / 100.0 for c in floor_cents]


def _num_ptbr(txt, padrao=0.0):
    try:
        return float(Decimal((txt or "0").strip().replace(".", "").replace(",", ".")))
    except Exception:
        return padrao


def _expandir_bap(dados: dict, texto_pdf: str) -> list[str] | None:
    """BAP: troca 'adicoes' pela lista plana de itens (vários por adição); devolve os códigos para a tela."""
    itens_bap = parse_bap_produtos(texto_pdf, modelo=dados.get("modelo_estado", "Amazonas")) or []
    if not itens_bap:
        return None
    dados["adicoes"] = itens_bap
    dados["bap_itens"] = itens_bap
    # Preserva quantidade_adicoes do PDF (já extraído); só define se ainda não veio do PDF
    if not dados.get("quantidade_adicoes"):
        dados["quantidade_adicoes"] = len(itens_bap)
    return [it.get("produto_codigo") or "" for it in itens_bap]


# =========================
# Cálculo (botão Executar)
# =========================
def calcular(entrada: dict, ler_invoice=ler_pesos_invoice) -> tuple[dict, dict]:
    """
    entrada: data, di, tipo ("Padrão"/"BAP"), modelo_estado, pdf_path, invoice_path,
             produtos [{codigo, mva}] (como estão na tela), frete_internacional, armazenagem, despachante
             (texto pt-BR), fornecedor_codigo, exportador_codigo, mva_comum.
    Devolve (dados, tela):
        dados — o resultado (mesmas chaves de antes: itens_detalhe, valor_total_nota, ...)
        tela  — linhas_minimas (Padrão: nº de produtos pelo MM/N/POL.), codigos (BAP: códigos dos itens),
                avisos (invoice) e erro (falha ao ler o PDF; os totais ficam com os valores padrão).
    """
    tipo = entrada.get("tipo", "Padrão")
    pdf = entrada.get("pdf_path") or ""
    dados = {
        "data": entrada.get("data", ""),
        "di": entrada.get("di", ""),
        "tipo": tipo,
        "modelo_estado": entrada.get("modelo_estado", ESTADOS[0]),
        "arquivo_pdf": os.path.basename(pdf) if pdf else "-",
        "produtos": [{"codigo": p.get("codigo", ""), "mva": p.get("mva", "")} for p in entrada.get("produtos", [])],
        "frete_internacional": entrada.get("frete_internacional", "0,00"),
        "armazenagem": entrada.get("armazenagem", "0,00"),
        "despachante": entrada.get("despachante", "0,00"),
        "fornecedor_codigo": entrada.get("fornecedor_codigo", ""),
        "exportador_codigo": entrada.get("exportador_codigo", ""),
    }
    tela = {"linhas_minimas": None, "codigos": None, "avisos": [], "erro": None}

    if pdf and PDF_OK:
        try:
            dados_pdf = parse_pdf_fields(pdf, modelo=dados["modelo_estado"])
            dados.update(dados_pdf)
            texto_pdf = _extract_text(pdf)

            if tipo == "Padrão":
                qtd_prod_mmnp = dados.get("produtos_qtd_por_mmnp")
                if isinstance(qtd_prod_mmnp, int) and qtd_prod_mmnp > 0:
                    tela["linhas_minimas"] = qtd_prod_mmnp

            if tipo == "BAP":
                tela["codigos"] = _expandir_bap(dados, texto_pdf)

            # Heurísticas
            qtd_seal = len(re.findall(r"\bSEAL\b", texto_pdf, flags=re.I))
            dados["transporte"] = qtd_seal * 1200

            qtd_adicoes_final = dados.get("quantidade_adicoes") or len(dados.get("adicoes") or [])
            dados["inmetro"] = qtd_adicoes_final * 53.53

            cif_val = (dados.get("moeda_real") or {}).get("cif") or 0.0

            try:
                arm = float(Decimal(dados["armazenagem"].replace(".", "").replace(",", ".")))
                desp = float(Decimal(dados["despachante"].replace(".", "").replace(",", ".")))
            except Exception:
                arm, desp = 0.0, 0.0

            # PIS/COFINS total suspenso
            base_piscofins = dados.get("piscofins_base_calculo_rs") or 0.0
            pis_aliq = dados.get("pis_aliquota_percent") or 0.0
            cofins_aliq = dados.get("cofins_aliquota_percent") or 0.0
            if dados.get("piscofins_regime", "").strip().upper() in ["SUSPENSO", "SUSPENSAO"]:
                pis_val = 0.0
                cofins_val = 0.0
            else:
                pis_val = base_piscofins * (pis_aliq / 100.0)
                cofins_val = base_piscofins * (cofins_aliq / 100.0)

            siscomex = dados.get("taxa_utilizacao_siscomex_rs") or 0.0

            # ==== Rateio ====
            adicoes = dados.get("adicoes") or []
            n_itens = len(adicoes)

            pesos_raw, qtds_raw = [], []
            for it in adicoes:
                w = it.get("peso_liquido_kg") or 0.0
                q = it.get("descricao_qtde") or 0.0
                try:
                    q = float(q)
                except Exception:
                    q = 0.0
                pesos_raw.append(float(w) if w else 0.0)
                qtds_raw.append(q)

            total_peso_pdf = dados.get("carga_peso_liquido_kg") or 0.0
            criterio_rateio = "igual"

            # === Pesos da Invoice (cruzamento por código de produto) ===
            pesos_invoice, aviso = ler_invoice(entrada.get("invoice_path") or "")
            if aviso:
                tela["avisos"].append(aviso)
            usando_invoice = False

            if pesos_invoice and adicoes:
                # Conta quantas vezes cada código aparece nas adições
                contagem_cod = Counter(
                    (it.get("produto_codigo") or "").strip().upper()
                    for it in adicoes
                )

                pesos_invoice_list = []
                todos_encontrados = True
                for it in adicoes:
                    cod = (it.get("produto_codigo") or "").strip().upper()
                    peso_inv = pesos_invoice.get(cod)
                    if peso_inv is not None:
                        # Divide o peso pelo número de itens com esse código
                        n_ocorrencias = contagem_cod.get(cod, 1) or 1
                        pesos_invoice_list.append(peso_inv / n_ocorrencias)
                    else:
                        pesos_invoice_list.append(None)
                        todos_encontrados = False

                # Aplica pesos da invoice onde encontrou; usa proporcional nos demais
                if any(p is not None for p in pesos_invoice_list):
                    for idx_it, it in enumerate(adicoes):
                        if pesos_invoice_list[idx_it] is not None:
                            it["peso_liquido_kg"] = pesos_invoice_list[idx_it]
                    usando_invoice = True
                    criterio_rateio = "peso(invoice)" if todos_encontrados else "peso(invoice+proporcional)"
                    # Atualiza pesos_raw com os valores já corrigidos
                    pesos_raw = [float(it.get("peso_liquido_kg") or 0.0) for it in adicoes]

                    # Registra no dados para exibição
                    dados["invoice_usada"] = True
                    dados["invoice_arquivo"] = os.path.basename(entrada.get("invoice_path") or "")
                    nao_encontrados = [
                        (it.get("produto_codigo") or "?")
                        for it, p in zip(adicoes, pesos_invoice_list) if p is None
                    ]
                    dados["invoice_nao_encontrados"] = nao_encontrados

            if sum(pesos_raw) > 0:
                pesos_final = pesos_raw[:]
                if not usando_invoice:
                    criterio_rateio = "peso"
                # Preenche faltantes proporcionalmente (só quando NÃO veio da invoice)
                if not usando_invoice and total_peso_pdf and total_peso_pdf > 0:
                    soma_presentes = sum(w for w in pesos_raw if w > 0)
                    faltantes_idx = [i for i, w in enumerate(pesos_raw) if w <= 0]
                    resto = max(0.0, total_peso_pdf - soma_presentes)
                    if faltantes_idx and resto > 0:
                        soma_qtd_falt = sum(qtds_raw[i] for i in faltantes_idx)
                        for i in faltantes_idx:
                            if soma_qtd_falt > 0:
                                pesos_final[i] = (qtds_raw[i] / soma_qtd_falt) * resto
                            else:
                                pesos_final[i] = resto / len(faltantes_idx)
                        criterio_rateio = "peso(pdf)+qtd(faltantes)"
            elif sum(qtds_raw) > 0:
                pesos_final = qtds_raw[:]
                criterio_rateio = "quantidade"
            else:
                pesos_final = [1.0] * n_itens

            sum_calc = sum(pesos_final) or (n_itens or 1.0)
            p_calc = [(w / sum_calc) for w in pesos_final]
            pesos_int = [int(round(w)) for w in pesos_final]
            soma_int = sum(pesos_int) or (n_itens or 1)
            p_view = [(wi / soma_int) for wi in pesos_int]

            dados["criterio_rateio"] = criterio_rateio

            # ==== Totais MOEDA ====
            try:
                frete_int_total = float(Decimal(dados["frete_internacional"].replace(".", "").replace(",", ".")))
            except Exception:
                frete_int_total = 0.0

            # Frete, acrescimo e seguro rateados SEPARADAMENTE para evitar
            # erro de centavos por arredondamento em cima de total combinado.
            frete_somente   = (dados.get("moeda_real") or {}).get("frete") or 0.0
            acrescimo_total = (dados.get("moeda_real") or {}).get("acrescimo") or 0.0
            frete_pdf_total = frete_somente + acrescimo_total  # para exibicao/diferenca
            dados.setdefault("moeda_real", {})["frete_com_acrescimo"] = frete_pdf_total

            seguro_total = (dados.get("moeda_real") or {}).get("seguro") or 0.0
            despesas_di_total = frete_pdf_total + seguro_total
            dados["despesas_di_total"] = despesas_di_total

            diferenca_frete_total = frete_int_total - frete_pdf_total
            dados["diferenca_frete"] = diferenca_frete_total

            siscomex_total = siscomex
            inmetro_total = dados.get("inmetro") or 0.0
            arm_total = arm
            desp_total = desp
            transporte_total = dados.get("transporte") or 0.0

            # Rateios financeiros - frete e acrescimo separados para precisao de centavos
            frete_somente_parts = _apportion_to_cents(frete_somente,   pesos_final)
            acrescimo_parts     = _apportion_to_cents(acrescimo_total,  pesos_final)
            frete_pdf_parts     = [frete_somente_parts[i] + acrescimo_parts[i] for i in range(len(pesos_final))]
            frete_int_parts     = _apportion_to_cents(frete_int_total,  pesos_final)
            seguro_parts        = _apportion_to_cents(seguro_total,     pesos_final)
            siscomex_parts      = _apportion_to_cents(siscomex_total,   pesos_final)

            dados["debug_pesos"] = {
                "sum_pesos_final": round(sum(pesos_final), 3),
                "n_itens": n_itens,
                "primeiros_5_pesos": [round(p, 4) for p in pesos_final[:5]],
                "frete_somente": round(frete_somente, 2),
                "acrescimo_total": round(acrescimo_total, 2),
                "frete_pdf_total": round(frete_pdf_total, 2),
                "seguro_total": round(seguro_total, 2),
                "primeiros_5_frete_parts": [round(x, 4) for x in frete_pdf_parts[:5]],
            }

            taxa_usd = dados.get("taxa_usd") or 0.0
            itens_detalhe = []
            icms_total = 0.0
            fti_total = 0.0
            pis_total = pis_val
            cofins_total = cofins_val

            prod_list = dados.get("produtos") or []

            for idx, it in enumerate(adicoes):
                p_i_calc = p_calc[idx] if idx < len(p_calc) else 0.0
                p_i_view = p_view[idx] if idx < len(p_view) else 0.0

                # Produto / MVA
                prod_codigo = "-"
                mva_val = 0.0

                if tipo == "BAP":
                    # Código vem do item BAP ou da UI
                    prod_codigo = (it.get("produto_codigo") or "")
                    if idx < len(prod_list):
                        ui_cod = (prod_list[idx].get("codigo") or "").strip()
                        if ui_cod:
                            prod_codigo = ui_cod

                    if dados.get("modelo_estado") == "Roraima":
                        # Roraima: MVA individual por produto (campo mva da UI)
                        if idx < len(prod_list):
                            mva_val = _num_ptbr(prod_list[idx].get("mva") or "0")
                        else:
                            mva_val = 0.0
                    else:
                        # Amazonas e demais: MVA comum para todos
                        mva_val = _num_ptbr(entrada.get("mva_comum") or "0")
                else:
                    if idx < len(prod_list):
                        prod_codigo = (prod_list[idx].get("codigo") or "-")
                        mva_val = _num_ptbr(prod_list[idx].get("mva") or "0")

                # FOB do item = VUCV (USD) × Qtde × Taxa
                vucv_usd = it.get("descricao_vucv_usd") or 0.0
                qtde_i = it.get("descricao_qtde") or 0.0
                fob_i = taxa_usd * vucv_usd * qtde_i

                frete_pdf_i = frete_pdf_parts[idx] if idx < len(frete_pdf_parts) else 0.0
                frete_int_i = frete_int_parts[idx] if idx < len(frete_int_parts) else 0.0
                seguro_i = seguro_parts[idx] if idx < len(seguro_parts) else 0.0
                despesas_di_i = frete_pdf_i + seguro_i
                valor_mercadoria_i = fob_i + despesas_di_i
                siscomex_i = siscomex_parts[idx] if idx < len(siscomex_parts) else 0.0
                base_icms_item = fob_i + frete_pdf_i + seguro_i + siscomex_i
                fti_i = 0.01 * valor_mercadoria_i
                fti_total += fti_i

                icms_item = base_icms_item * (mva_val / 100.0)
                icms_total += icms_item

                inmetro_i = inmetro_total * p_i_calc
                arm_i = arm_total * p_i_calc
                desp_i = desp_total * p_i_calc
                transporte_i = transporte_total * p_i_calc
                diferenca_frete_i = diferenca_frete_total * p_i_calc
                pis_val_item = pis_total * p_i_calc
                cofins_val_item = cofins_total * p_i_calc

                cif_i = cif_val * p_i_calc
                outros_i = (
                    pis_val_item + cofins_val_item + siscomex_i
                    + inmetro_i + arm_i + desp_i + fti_i + transporte_i
                )
                vtn_item = (
                    base_icms_item + icms_item + diferenca_frete_i
                    + inmetro_i + arm_i + desp_i + fti_i + transporte_i
                )

                preco_unit_rs = (fob_i / qtde_i) if qtde_i else 0.0
                custo_unit_rs = (vtn_item / qtde_i) if qtde_i else 0.0

                itens_detalhe.append({
                    "adicao": it.get("adicao"),
                    "produto_codigo": prod_codigo,
                    "mva_percent": mva_val,
                    "peso_kg": it.get("peso_liquido_kg"),
                    "peso_perc": p_i_view * 100.0,
                    "fob_item": fob_i,
                    "frete_pdf_item": frete_pdf_i,
                    "frete_int_item": frete_int_i,
                    "seguro_item": seguro_i,
                    "despesas_di_item": despesas_di_i,
                    "valor_mercadoria_item": valor_mercadoria_i,
                    "siscomex_item": siscomex_i,
                    "base_icms_item": base_icms_item,
                    "icms_item": icms_item,
                    "fti": fti_i,
                    "inmetro": inmetro_i,
                    "armazenagem": arm_i,
                    "despachante": desp_i,
                    "transporte": transporte_i,
                    "diferenca_frete_item": diferenca_frete_i,
                    "pis_val": pis_val_item,
                    "cofins_val": cofins_val_item,
                    "cif_item": cif_i,
                    "outros_item": outros_i,
                    "vtn_item": vtn_item,
                    "preco_unit_rs": preco_unit_rs,
                    "custo_unit_rs": custo_unit_rs,
                    "qtde_item": qtde_i,
                })

            dados["fti"] = fti_total
            dados["outros"] = (
                pis_total + cofins_total + siscomex_total
                + inmetro_total + arm_total + desp_total + fti_total + transporte_total
            )
            dados["icms_pago"] = icms_total
            dados["itens_detalhe"] = itens_detalhe
            dados["valor_total_nota"] = (
                (cif_val or 0.0) + siscomex + icms_total
                + diferenca_frete_total + (dados["outros"] - siscomex)
            )

        except Exception as e:
            tela["erro"] = f"Falha ao processar o PDF:\n{e}\n\n{traceback.format_exc()}"
            dados.setdefault("inmetro", 53.53)
            dados.setdefault("transporte", 1200.00)
            dados.setdefault("outros", 1.00)
            dados.setdefault("fti", 1.00)

    return dados, tela


# =========================
# Exportação (tabela de produtos)
# =========================
COLUNAS_EXPORTACAO = [
    "EMPRESA PRODUTO", "FORNECEDOR", "PRODUTO", "QUANTIDADE",
    "PREÇO UNITÁRIO", "BASE DE CALCULO ICMS", "MVA", "ICMS ST",
    "NÚMERO DA DI", "DATA_DESEMBARACO", "LOCA_DESEMBARACO", "UF",
    "VIA DE TRANSPORTE", "TIPO INTERMEDIARIO", "CNPJ CD", "UF",
    "CODIGO DO EXPORTADOR", "NUM", "SEQ", "FABRICANTE",
]


def _fmt2(x):
    try:
        v = float(x)
        return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return "0,00"


def _fmt0(x):
    try:
        return str(int(round(float(x))))
    except Exception:
        return "0"


def _clean_fab(s):
    if not s:
        return ""
    s = s.upper()
    s = re.sub(r"\bNOME\s*:\s*", "", s)
    return s.strip()


def linhas_exportacao(conteudo: dict, mva_comum) -> list[list[str]]:
    """Linhas da tabela de produtos. mva_comum = o que está no campo MVA (comum) na hora de exportar."""
    itens = conteudo.get("itens_detalhe") or []
    produtos = conteudo.get("produtos") or []
    max_len = max(len(itens), len(produtos)) if (itens or produtos) else 0

    uf = ESTADO_TO_UF.get(conteudo.get("modelo_estado"), "")
    empresa_produto = "1"
    fornecedor_cod = (conteudo.get("fornecedor_codigo") or "").upper()
    exportador_cod = (conteudo.get("exportador_codigo") or "").upper()
    numero_di = (conteudo.get("di") or "").upper()
    data_desembaraco = (conteudo.get("data") or "").upper()
    local_desembaraco = "MANAUS"
    cnpj_cd = re.sub(r"\D", "", conteudo.get("cnpj_importador") or "")
    fabricante = _clean_fab(conteudo.get("fabricante") or "")

    data_rows = []
    for i in range(max_len):
        it = itens[i] if i < len(itens) else {}
        prod = produtos[i] if i < len(produtos) else {"mva": "0", "codigo": ""}

        quantidade = it.get("qtde_item") or 0
        preco_unit = it.get("preco_unit_rs") or 0.0
        base_icms = it.get("base_icms_item") or 0.0

        is_bap = (conteudo.get("tipo") or "").upper() == "BAP"
        is_roraima = (conteudo.get("modelo_estado") or "") == "Roraima"

        if is_bap and not is_roraima:
            # Amazonas BAP: MVA comum para todos
            try:
                mva_original = float(str(mva_comum or 0).replace('.', '').replace(',', '.'))
            except Exception:
                mva_original = 0.0
        else:
            # Padrão ou Roraima BAP: MVA individual por produto
            try:
                mva_original = float(str(prod.get("mva") or 0).replace('.', '').replace(',', '.'))
            except Exception:
                mva_original = float(it.get("mva_percent") or 0.0)

        mva_decimal = mva_original / 100.0
        icms_st_val = it.get("icms_item") or (base_icms * mva_decimal)

        produto_codigo = (it.get("produto_codigo") or prod.get("codigo") or "").upper()

        data_rows.append([
            empresa_produto, fornecedor_cod, produto_codigo,
            _fmt0(quantidade), _fmt2(preco_unit), _fmt2(base_icms),
            _fmt2(mva_original), _fmt2(icms_st_val),
            numero_di, data_desembaraco, local_desembaraco, uf,
            "1", "1", cnpj_cd, uf, exportador_cod, "1", exportador_cod,
            fabricante,
        ])
    return data_rows


def nome_exportacao(csv: bool = False) -> str:
    return f"tabela_produtos_{datetime.now():%Y%m%d_%H%M%S}.{'csv' if csv else 'xlsx'}"


def gravar_exportacao(linhas: list[list[str]], caminho: str) -> None:
    """XLSX com pandas; sem pandas (ou caminho .csv), CSV separado por ';'."""
    if PANDAS_OK and not caminho.lower().endswith(".csv"):
        df = pd.DataFrame(linhas, columns=COLUNAS_EXPORTACAO).astype(str)
        df.to_excel(caminho, index=False, engine="openpyxl")
        return
    import csv
    with open(caminho, "w", encoding="utf-8", newline="") as f:
        writer = csv.writer(f, delimiter=';')
        writer.writerow(COLUNAS_EXPORTACAO)
        for r in linhas:
            writer.writerow(r)


# =========================
# Texto "Informações-chave"
# =========================
def fmt_num(n):
    if n is None:
        return "-"
    try:
        return f"{n:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return str(n)


def pis_cofins(d: dict) -> tuple[float, float]:
    base_piscofins = d.get("piscofins_base_calculo_rs") or 0
    pis_aliq = d.get("pis_aliquota_percent") or 0
    cofins_aliq = d.get("cofins_aliquota_percent") or 0
    if d.get("piscofins_regime", "").strip().upper() in ["SUSPENSO", "SUSPENSAO"]:
        return 0, 0
    return base_piscofins * (pis_aliq / 100), base_piscofins * (cofins_aliq / 100)


def resumo(d: dict, mva_comum: str = "", invoice_path: str = "") -> list[str]:
    base_piscofins = d.get("piscofins_base_calculo_rs") or 0
    pis_aliq = d.get("pis_aliquota_percent") or 0
    cofins_aliq = d.get("cofins_aliquota_percent") or 0
    pis_val, cofins_val = pis_cofins(d)

    linhas = [
        "===== Resultado =====",
        f"Data: {d.get('data')}",
        f"DI: {d.get('di')}",
        f"Tipo: {d.get('tipo')}",
        f"Modelo: {d.get('modelo_estado')}",
        f"Arquivo: {d.get('arquivo_pdf')}",
        f"Fornecedor: {d.get('fornecedor_codigo', '')}",
        f"Exportador: {d.get('exportador_codigo', '')}",
    ]

    if d.get("invoice_usada"):
        linhas.append(f"Invoice: {d.get('invoice_arquivo', '')}  ✔ pesos reais aplicados")
        nao_enc = d.get("invoice_nao_encontrados") or []
        if nao_enc:
            linhas.append(f"  ⚠ Códigos não encontrados na invoice (peso proporcional): {', '.join(nao_enc)}")
    elif invoice_path:
        linhas.append("Invoice: (nenhum produto cruzado — usando peso proporcional)")

    if d.get("tipo", "").upper() == "BAP":
        linhas += [f"MVA (comum): {mva_comum}%"]

    linhas += [
        f"Produtos (MM/N/POL.): {d.get('produtos_qtd_por_mmnp', '-')}",
        f"Itens BAP expandidos: {len(d.get('adicoes') or [])}",
        "",
        "Despesas:",
        f"• Frete Internacional: R$ {d.get('frete_internacional')}",
        f"• Armazenagem: R$ {d.get('armazenagem')}",
        f"• Despachante: R$ {d.get('despachante')}",
        f"• Inmetro: R$ {fmt_num(d.get('inmetro'))}",
        f"• Transporte: R$ {fmt_num(d.get('transporte'))}",
        f"• FTI: R$ {fmt_num(d.get('fti'))}",
        f"• Siscomex: R$ {fmt_num(d.get('taxa_utilizacao_siscomex_rs'))}",
        f"• Acréscimo (NA MOEDA): R$ {fmt_num((d.get('moeda_real') or {}).get('acrescimo'))}",
        f"• Despesas DI total: R$ {fmt_num(d.get('despesas_di_total'))}",
        f"• Outros: R$ {fmt_num(d.get('outros'))}",
        f"• ICMS Pago: R$ {fmt_num(d.get('icms_pago'))}",
        f"• Diferença de Frete: R$ {fmt_num(d.get('diferenca_frete'))}",
        f"• Valor Total da Nota: R$ {fmt_num(d.get('valor_total_nota'))}",
        "",
    ]

    itens_det = d.get("itens_detalhe") or []
    if itens_det:
        linhas.append(f"Detalhamento ({d.get('criterio_rateio', 'peso')}) – {len(itens_det)} itens:")
        for it in itens_det:
            linhas.append(
                f"  [{it.get('adicao')}] {it.get('produto_codigo')} "
                f"Qtde:{fmt_num(it.get('qtde_item'))} "
                f"FOB:R${fmt_num(it.get('fob_item'))} "
                f"Merc:R${fmt_num(it.get('valor_mercadoria_item'))} "
                f"BaseICMS:R${fmt_num(it.get('base_icms_item'))} "
                f"ICMS:R${fmt_num(it.get('icms_item'))} "
                f"VTN:R${fmt_num(it.get('vtn_item'))} "
                f"PUnit:R${fmt_num(it.get('preco_unit_rs'))}"
            )
        linhas.append("")

    dbg = d.get("debug_pesos") or {}
    if dbg:
        linhas += [
            "",
            "DEBUG Pesos:",
            f"• n_itens: {dbg.get('n_itens')}",
            f"• soma pesos_final: {dbg.get('sum_pesos_final')}",
            f"• primeiros 5 pesos: {dbg.get('primeiros_5_pesos')}",
            f"• frete_pdf_total: {dbg.get('frete_pdf_total')}",
            f"• seguro_total: {dbg.get('seguro_total')}",
            f"• primeiros 5 frete_parts: {dbg.get('primeiros_5_frete_parts')}",
        ]

    linhas += [
        "PDF – Extração:",
        f"• Qtd. Adições: {d.get('quantidade_adicoes', '-')}",
        f"• Carga Qtde: {d.get('carga_quantidade', '-')}",
        f"• Peso Líquido Total (Kg): {fmt_num(d.get('carga_peso_liquido_kg'))}",
        "",
        "MOEDA (R$):",
        f"• FOB: {fmt_num((d.get('moeda_real') or {}).get('fob'))}",
        f"• Frete+Acréscimo: {fmt_num((d.get('moeda_real') or {}).get('frete_com_acrescimo'))}",
        f"• Seguro: {fmt_num((d.get('moeda_real') or {}).get('seguro'))}",
        f"• CIF: {fmt_num((d.get('moeda_real') or {}).get('cif'))}",
        "",
        f"Taxa US$: {fmt_num(d.get('taxa_usd'))} ({d.get('taxa_usd_data', '-')})",
        f"Siscomex: R$ {fmt_num(d.get('taxa_utilizacao_siscomex_rs'))}",
        "",
        f"II: {d.get('ii_regime', '-')} {fmt_num(d.get('ii_aliquota_percent'))}%",
        f"IPI: {d.get('ipi_regime', '-')} {fmt_num(d.get('ipi_aliquota_percent'))}%",
        f"PIS/COFINS base: R$ {fmt_num(base_piscofins)} regime: {d.get('piscofins_regime', '-')}",
        f"PIS: {fmt_num(pis_aliq)}% = R$ {fmt_num(pis_val)}",
        f"COFINS: {fmt_num(cofins_aliq)}% = R$ {fmt_num(cofins_val)}",
    ]
    return linhas
