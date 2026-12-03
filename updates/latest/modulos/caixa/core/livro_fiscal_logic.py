"""
core/livro_fiscal_logic.py
Lógica pura de análise contábil e comparação Livro Fiscal × Contabilidade.
Sem dependências de UI.
"""

from __future__ import annotations

import re
from datetime import date, datetime

import pandas as pd
import pdfplumber

import logging
from core.cancelamento import checar
log = logging.getLogger(__name__)

# ─────────────────────────────────────────────────────────────────────────────
# CONSTANTES
# ─────────────────────────────────────────────────────────────────────────────

FORMAS_PAGAMENTO: dict[int, str] = {
    6:    "Dinheiro",
    11:   "Pix QrCode",
    2074: "Pix Maquineta",
    1698: "Venda a Prazo",
    1022: "Coligadas",
    2157: "Cartão",
    1253: "GoodCard",
    1179: "Cartão Link",
    989:  "Depósito",
    1677: "Nota Fiscal Depósito",
    1575: "Transitórias",
}

CONTAS_VISTA  = [417, 419, 421, 422]
CONTAS_PRAZO  = [418, 420, 430]
CONTA_DEVOL   = 446

ORDEM_FORMAS = [
    "Dinheiro", "Pix QrCode", "Pix Maquineta", "Venda a Prazo", "Coligadas",
    "Cartão", "GoodCard", "Cartão Link", "Depósito", "Nota Fiscal Depósito",
    "Devolução",
]

CFOPS_EXCLUIDOS = ["5.202", "5202", "6.202", "6202"]

# CFOP excluído só conta como número inteiro: "5202"/"5.202" soltos, nunca
# dentro de outro número (ex.: fatura 75202 ou doc 9705175202 não são CFOP 5.202).
_RE_CFOP_EXCLUIDO = re.compile(r"(?<![\d.,])[56]\.?202(?![\d])")


def _linha_tem_cfop_excluido(linha_txt: str) -> bool:
    return bool(_RE_CFOP_EXCLUIDO.search(linha_txt))


# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _fmt(v) -> str:
    try:
        return f"R$ {float(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return "R$ 0,00"


def _extrair_num_bloco(texto: str) -> int | None:
    if not texto:
        return None
    t = str(texto).upper()
    for padrao in [r"\((\d{3,4})\)", r"CONTA\s*(\d{3,4})", r"\b(\d{3,4})\s*-\s*"]:
        m = re.search(padrao, t)
        if m:
            try:
                return int(m.group(1))
            except Exception:
                pass
    return None


def _extrair_conta_partida(celula) -> int | None:
    s = str(celula) if not pd.isna(celula) else ""
    m = re.search(r"^\s*\d+\s*-\s*(\d+)\s*$", s)
    if m:
        try:
            return int(m.group(1))
        except Exception:
            pass
    m2 = re.search(r"(\d+)", s)
    if m2:
        try:
            return int(m2.group(1))
        except Exception:
            pass
    return None


def _nf_por_1575(doc_str) -> str | None:
    try:
        m = re.search(r"(\d+)\s*-\s*(\d{3})\s*-?", str(doc_str))
        if not m:
            return None
        return "NFCE" if int(m.group(2)) < 25 else "NFS"
    except Exception:
        return None


def _classificar_tipo_doc(conta_num: int | None, doc_raw, texto_valor: str) -> str:
    if conta_num == 1575:
        t = _nf_por_1575(doc_raw)
        if t:
            return t
    if "COLIGADAS" in texto_valor.upper() or conta_num in (1022, 430):
        return "NFS"
    if conta_num == 989 or "DEPÓSITO" in texto_valor.upper():
        return "NFCE"
    if conta_num in (1253, 1179):
        return "NFS"
    try:
        return "NFCE" if 1 <= int(doc_raw) <= 100 else "NFS"
    except Exception:
        return "NFS"


def _parse_data_excel(val) -> str | None:
    try:
        if isinstance(val, (pd.Timestamp, datetime)):
            return val.strftime("%d/%m")
        data_raw = str(val).strip()
        m = re.search(r"(\d{2}[/-]\d{2})(?:[/-](\d{4}))?", data_raw)
        if m:
            dm  = m.group(1).replace("-", "/")
            ano = m.group(2) if m.group(2) else str(date.today().year)
            return pd.to_datetime(f"{dm}/{ano}", dayfirst=True).strftime("%d/%m")
    except Exception:
        pass
    return None


# ─────────────────────────────────────────────────────────────────────────────
# EXTRAÇÃO DO PDF DO LIVRO FISCAL
# ─────────────────────────────────────────────────────────────────────────────

def extrair_tabelas(pdf_path: str, x_tol: float | None = None) -> pd.DataFrame:
    """Extrai as tabelas do PDF do memorando de caixa.
    `x_tol`: tolerância de espaço para PDFs com palavras grudadas (core.extratores_pdf.tolerancia_do_pdf)."""
    import os
    if not pdf_path or not os.path.exists(pdf_path):
        raise FileNotFoundError(f"PDF inválido: {pdf_path}")
    dados = []
    with pdfplumber.open(pdf_path) as pdf:
        for pagina in pdf.pages:
            checar()
            try:
                tabelas = (pagina.extract_tables({"text_x_tolerance": x_tol}) if x_tol
                           else pagina.extract_tables()) or []
            except Exception as e:
                log.exception("Erro em %s", __name__)
                log.warning(f"[livro_fiscal_logic] página {pagina.page_number}: {e}", exc_info=True)
                continue
            for tabela in tabelas:
                if not tabela:
                    continue
                if len(tabela[0]) > 3:
                    df = pd.DataFrame(tabela, columns=["DESCRIÇÃO","X1","ENTRADA","X2","X3","X4"])
                    df = df[["DESCRIÇÃO","ENTRADA"]]; df["SAÍDA"] = 0.0
                else:
                    df = pd.DataFrame(tabela[1:], columns=tabela[0])
                    cu = {str(c).upper().strip(): c for c in df.columns}
                    for orig, dest in [("SAIDA","SAÍDA"),("DESCRICAO","DESCRIÇÃO")]:
                        if dest not in cu and orig in cu:
                            df.rename(columns={cu[orig]: dest}, inplace=True)
                    for col in ["ENTRADA","SAÍDA","DESCRIÇÃO"]:
                        if col not in df.columns:
                            df[col] = 0.0 if col != "DESCRIÇÃO" else ""
                df.columns = [str(c).upper().strip() for c in df.columns]
                for col in ["DESCRIÇÃO","ENTRADA","SAÍDA"]:
                    if col not in df.columns:
                        df[col] = 0.0 if col != "DESCRIÇÃO" else ""
                dados.append(df[["DESCRIÇÃO","ENTRADA","SAÍDA"]])
    if not dados:
        return pd.DataFrame(columns=["DESCRIÇÃO","ENTRADA","SAÍDA"])
    return pd.concat(dados, ignore_index=True)


# CFOPs do Registro de Saídas (RS Modelo P2/A) considerados no livro
CFOPS_LIVRO_VALIDOS   = {"5.102", "5.403", "5.405", "5.646", "5.655", "5.656",
                         "6.108", "6.403", "6.404", "7.102"}
CFOPS_LIVRO_EXCLUIDOS = {"5.409"}
_ESPECIES_LIVRO       = ("NFCE", "NFE", "NFS", "MFE")


def _eh_moeda(t: str) -> bool:
    return bool(re.fullmatch(r"[0-9]{1,3}(?:\.[0-9]{3})*,[0-9]{2}", t)
                or re.fullmatch(r"[0-9]+[.,][0-9]{2}", t))


def _cfop_da_linha(tokens: list[str]) -> str | None:
    """CFOP real: logo após 'ICMS' ou na cauda da linha (ignora número/série)."""
    if "ICMS" in tokens:
        idx = tokens.index("ICMS")
        for t in tokens[idx:idx + 6]:
            if t in CFOPS_LIVRO_VALIDOS or t in CFOPS_LIVRO_EXCLUIDOS:
                return t
    for t in tokens[-6:]:
        if t in CFOPS_LIVRO_VALIDOS or t in CFOPS_LIVRO_EXCLUIDOS:
            return t
    return None


def _valor_contabil_da_linha(tokens: list[str], cfop: str) -> str | None:
    """Valor contábil = último valor monetário imediatamente antes do CFOP."""
    idx = None
    if "ICMS" in tokens:
        icms = len(tokens) - 1 - tokens[::-1].index("ICMS")
        for i in range(icms, max(0, icms - 8) - 1, -1):
            if tokens[i] == cfop:
                idx = i
                break
    if idx is None:
        for i in range(len(tokens) - 1, -1, -1):
            if tokens[i] == cfop:
                idx = i
                break
    if idx is None:
        return None
    for j in range(idx - 1, -1, -1):
        if _eh_moeda(tokens[j]):
            return tokens[j]
    return None


def _data_da_linha(tokens: list[str]) -> str | None:
    for t in tokens:
        if re.match(r"\d{2}[/\-]\d{2}[/\-]\d{4}", t) or re.match(r"\d{4}[/\-]\d{2}[/\-]\d{2}", t):
            return t
    return None


def extrair_livro_como_lista(pdf_path: str) -> list[dict]:
    """
    Extrai os registros do Livro Fiscal (Registro de Saídas P2/A, PDF).
    Linha típica: 'NFCE 001 24.580 01/09/2026 MA 30,81 5.405 ICMS 30,81'
    Retorna dicts com data, fiscal (espécie), serie, numero, cfop, valor_float.
    """
    registros: list[dict] = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            checar()
            texto = page.extract_text() or ""
            for linha in texto.splitlines():
                tokens = linha.split()
                cfop = _cfop_da_linha(tokens)
                if cfop is None or cfop in CFOPS_LIVRO_EXCLUIDOS:
                    continue
                up = [t.upper() for t in tokens]
                for i, t in enumerate(up):
                    if t in _ESPECIES_LIVRO and i + 2 < len(tokens):
                        valor = _valor_contabil_da_linha(tokens, cfop)
                        if valor:
                            registros.append({
                                "data":        _data_da_linha(tokens),
                                "fiscal":      t,
                                "serie":       tokens[i + 1],
                                "numero":      tokens[i + 2],
                                "doc":         tokens[i + 2],
                                "cfop":        cfop,
                                "valor_str":   valor,
                                "valor_float": float(valor.replace(".", "").replace(",", ".")),
                            })
                        break
    return registros


# ─────────────────────────────────────────────────────────────────────────────
# ANÁLISE CONTÁBIL (Razão Modelo I — Intervalo de Contas)
# ─────────────────────────────────────────────────────────────────────────────

def analisar_contabil(caminho: str) -> str:
    """
    Lê o Excel de Razão Modelo I e retorna uma string formatada
    com o relatório completo.
    """
    df = pd.read_excel(caminho, header=None)
    COL_DATA, COL_DOC, COL_HIST = 0, 4, 5
    COL_PART, COL_DEB, COL_CRED = 7, 8, 9

    blocos: dict        = {}
    bloco_atual         = None
    conta_bloco_atual   = None
    valores_por_forma: dict = {}
    resumo_tipo         = {"À Vista": 0.0, "À Prazo": 0.0, "Devolução": 0.0}
    total_cupom = total_nota = total_nota_vista = total_nota_prazo = 0.0
    totais_por_forma: dict = {}
    resumo_por_dia: dict   = {}

    for _, row in df.iterrows():
        texto_cand = (
            ("" if pd.isna(row[COL_PART]) else str(row[COL_PART])) + " " +
            ("" if pd.isna(row[COL_HIST]) else str(row[COL_HIST]))
        ).upper()

        if any(x in texto_cand for x in ["VENDA", "DEVOLU", "CONTA "]):
            nb = _extrair_num_bloco(texto_cand)
            if nb in (417, 418, 419, 420, 421, 422, 430, 446):
                if bloco_atual and valores_por_forma:
                    blocos[bloco_atual] = {"formas": valores_por_forma, "conta": conta_bloco_atual}
                bloco_atual       = texto_cand.strip()
                conta_bloco_atual = nb
                valores_por_forma = {}
                continue

        if bloco_atual is None:
            continue

        cp_str = "" if pd.isna(row[COL_PART]) else str(row[COL_PART]).upper()
        if "TOTAL DEB" in cp_str or "TOTAL CRED" in cp_str:
            continue

        valor = pd.to_numeric(
            row[COL_DEB] if conta_bloco_atual == CONTA_DEVOL else row[COL_CRED],
            errors="coerce",
        )
        if pd.isna(valor) or float(valor) == 0.0:
            continue
        valor = float(valor)

        cp = _extrair_conta_partida(row[COL_PART])

        if cp in (2157, 1253, 1179):
            forma = "Cartão"
        else:
            forma = FORMAS_PAGAMENTO.get(cp, "Outros")

        doc_raw  = row[COL_DOC]
        if cp in (1253, 1179):
            tipo_doc = "NFS"
        else:
            try:
                tipo_doc = "NFCE" if 1 <= int(doc_raw) <= 100 else "NFS"
            except Exception:
                tipo_doc = "NFS"

        chave = f"{forma} ({tipo_doc})"
        valores_por_forma[chave] = valores_por_forma.get(chave, 0.0) + valor
        totais_por_forma[chave]  = totais_por_forma.get(chave,  0.0) + valor

        if conta_bloco_atual != CONTA_DEVOL:
            if tipo_doc == "NFCE":
                total_cupom += valor
            else:
                total_nota += valor
                if conta_bloco_atual in CONTAS_VISTA:
                    total_nota_vista += valor
                elif conta_bloco_atual in CONTAS_PRAZO:
                    total_nota_prazo += valor

        data_raw = str(row[COL_DATA]).strip()
        try:
            dc = re.sub(r"[^0-9]", "/", data_raw)
            data_fmt = pd.to_datetime(f"{dc}/2025", dayfirst=True).strftime("%d/%m")
        except Exception:
            data_fmt = "Desconhecido"

        resumo_por_dia.setdefault(data_fmt, {})
        resumo_por_dia[data_fmt][chave] = resumo_por_dia[data_fmt].get(chave, 0.0) + valor

    if bloco_atual and valores_por_forma:
        blocos[bloco_atual] = {"formas": valores_por_forma, "conta": conta_bloco_atual}

    # ── Formatar saída ────────────────────────────────────────────────────────
    linhas: list[str] = ["\nResumo por Bloco e Forma de Pagamento:\n"]

    for nome_bloco, info in blocos.items():
        formas       = info["formas"]
        conta_bloco  = info["conta"]
        linhas.append(f"\n{nome_bloco}:\n")
        total_bloco  = 0.0
        for forma, total in formas.items():
            linhas.append(f" - {forma}: {_fmt(total)}\n")
            total_bloco += total
        linhas.append(f"Total: {_fmt(total_bloco)}\n")
        if conta_bloco in CONTAS_VISTA:
            resumo_tipo["À Vista"]   += total_bloco
        elif conta_bloco in CONTAS_PRAZO:
            resumo_tipo["À Prazo"]   += total_bloco
        elif conta_bloco == CONTA_DEVOL:
            resumo_tipo["Devolução"] += total_bloco

    linhas.append("\nTotais por Tipo de Venda:\n")
    for k, v in resumo_tipo.items():
        linhas.append(f"{k}: {_fmt(v)}\n")
    linhas.append(
        f"Total Geral (exceto Devolução): "
        f"{_fmt(resumo_tipo['À Vista'] + resumo_tipo['À Prazo'])}\n"
    )

    linhas.append("\nTotais por Tipo de Documento:\n")
    linhas.append(f"Total Cupom Fiscal : {_fmt(total_cupom)}\n")
    linhas.append(f"Nota Fiscal à Vista: {_fmt(total_nota_vista)}\n")
    linhas.append(f"Nota Fiscal a Prazo: {_fmt(total_nota_prazo)}\n")
    linhas.append(f"Total Nota Fiscal  : {_fmt(total_nota)}\n")

    linhas.append("\nTotais por Forma de Pagamento:\n")
    for forma_base in ORDEM_FORMAS:
        for chave, total in sorted(totais_por_forma.items()):
            if chave.startswith(forma_base):
                linhas.append(f"{chave}: {_fmt(total)}\n")

    linhas.append("\nResumo por Dia:\n")
    dias_ord = sorted(
        resumo_por_dia.keys(),
        key=lambda d: datetime.strptime(d, "%d/%m") if d != "Desconhecido" else datetime(1900,1,1),
    )
    for dia in dias_ord:
        formas = resumo_por_dia[dia]
        linhas.append(f"\nDia {dia}:\n")
        total_dia = total_cf_dia = total_nf_dia = 0.0
        for forma, valor in formas.items():
            linhas.append(f" - {forma}: {_fmt(valor)}\n")
            total_dia += valor
            fl = forma.lower()
            if "cupom fiscal" in fl or "nfce" in fl:
                total_cf_dia += valor
            elif "nota fiscal" in fl or "nfs" in fl:
                total_nf_dia += valor
        linhas.append(f" Total Cupom Fiscal: {_fmt(total_cf_dia)}\n")
        linhas.append(f" Total Nota Fiscal : {_fmt(total_nf_dia)}\n")
        linhas.append(f" Total Geral do Dia: {_fmt(total_dia)}\n")

    return "".join(linhas)


# ─────────────────────────────────────────────────────────────────────────────
# COMPARADOR DIÁRIO — LIVRO × CONTABILIDADE
# ─────────────────────────────────────────────────────────────────────────────

def comparar_livro_contabilidade(
    caminho_pdf:   str,
    caminho_excel: str,
) -> str:
    """
    Compara o Livro Fiscal (PDF) com a Contabilidade (Excel)
    e retorna relatório formatado com divergências.
    """
    # ── Livro (PDF) ───────────────────────────────────────────────────────────
    registros_livro = extrair_livro_como_lista(caminho_pdf)
    livro_por_dia: dict[str, dict[str, float]] = {}
    for r in registros_livro:
        try:
            data_fmt = pd.to_datetime(r["data"], dayfirst=True).strftime("%d/%m")
        except Exception:
            continue
        livro_por_dia.setdefault(data_fmt, {"NFCE": 0.0, "NFS": 0.0})
        tipo = "NFCE" if r["fiscal"] == "NFCE" else "NFS"
        livro_por_dia[data_fmt][tipo] += r["valor_float"]

    # ── Contabilidade (Excel) ─────────────────────────────────────────────────
    df = pd.read_excel(caminho_excel, header=None)
    cont_por_dia: dict[str, dict[str, float]] = {}

    for _, row in df.iterrows():
        valor = pd.to_numeric(row[9], errors="coerce")
        if pd.isna(valor):
            continue
        linha_txt = " ".join(str(x) for x in row.values).upper()
        if _linha_tem_cfop_excluido(linha_txt):
            continue

        doc_raw     = row[4]
        texto_valor = str(row[7]).upper()
        match       = pd.Series(texto_valor).str.extract(r"(\d{3,4})")
        conta_num   = (
            int(match.iloc[0, 0])
            if not match.isna().iloc[0, 0]
            else None
        )
        tipo_doc    = _classificar_tipo_doc(conta_num, doc_raw, texto_valor)
        data_fmt    = _parse_data_excel(row[0])
        if data_fmt:
            cont_por_dia.setdefault(data_fmt, {"NFCE": 0.0, "NFS": 0.0})
            cont_por_dia[data_fmt][tipo_doc] += float(valor)

    # ── Relatório ─────────────────────────────────────────────────────────────
    todos_dias = sorted(
        set(livro_por_dia) | set(cont_por_dia),
        key=lambda d: datetime.strptime(d, "%d/%m"),
    )
    linhas: list[str] = ["📘 Livro × Contabilidade\n\n"]

    for dia in todos_dias:
        l_nfce = livro_por_dia.get(dia, {}).get("NFCE", 0.0)
        l_nfs  = livro_por_dia.get(dia, {}).get("NFS",  0.0)
        c_nfce = cont_por_dia.get(dia,  {}).get("NFCE", 0.0)
        c_nfs  = cont_por_dia.get(dia,  {}).get("NFS",  0.0)
        linhas += [
            f"• Dia {dia}:\n",
            f" Livro NFCE  : {_fmt(l_nfce)}\n",
            f" Contab. NFCE: {_fmt(c_nfce)}\n",
            f" Livro NFS   : {_fmt(l_nfs)}\n",
            f" Contab. NFS : {_fmt(c_nfs)}\n\n",
        ]

    tln  = sum(livro_por_dia.get(d,{}).get("NFCE",0.0) for d in todos_dias)
    tlns = sum(livro_por_dia.get(d,{}).get("NFS", 0.0) for d in todos_dias)
    tcn  = sum(cont_por_dia.get(d, {}).get("NFCE",0.0) for d in todos_dias)
    tcns = sum(cont_por_dia.get(d, {}).get("NFS", 0.0) for d in todos_dias)

    linhas += [
        "─" * 40 + "\n",
        "📊 SOMATÓRIA DO PERÍODO\n\n",
        f" Livro   NFCE total: {_fmt(tln)}\n",
        f" Contab. NFCE total: {_fmt(tcn)}\n",
        f" Dif. NFCE:          {_fmt(tln - tcn)}\n\n",
        f" Livro   NFS  total: {_fmt(tlns)}\n",
        f" Contab. NFS  total: {_fmt(tcns)}\n",
        f" Dif. NFS:           {_fmt(tlns - tcns)}\n\n",
        f" Livro   TOTAL:      {_fmt(tln + tlns)}\n",
        f" Contab. TOTAL:      {_fmt(tcn + tcns)}\n",
        "─" * 40 + "\n\n",
    ]

    divs = []
    for dia in todos_dias:
        ln  = livro_por_dia.get(dia, {}).get("NFCE", 0.0)
        ls  = livro_por_dia.get(dia, {}).get("NFS",  0.0)
        cn  = cont_por_dia.get(dia,  {}).get("NFCE", 0.0)
        cs  = cont_por_dia.get(dia,  {}).get("NFS",  0.0)
        if abs(ln - cn) > 0.01:
            divs.append((dia, "NFCE", ln, cn))
        if abs(ls - cs) > 0.01:
            divs.append((dia, "NFS",  ls, cs))

    if divs:
        linhas.append("\n🚨 Divergências encontradas:\n")
        for dia, tipo, vl, vc in divs:
            linhas.append(
                f"• Dia {dia}  {tipo}  "
                f"Livro: {_fmt(vl)}  Contab: {_fmt(vc)}  Dif: {_fmt(vl-vc)}\n"
            )
    else:
        linhas.append("\n✅ Nenhuma divergência encontrada.\n")

    return "".join(linhas)


# ─────────────────────────────────────────────────────────────────────────────
# GERADOR DE PASTAS
# ─────────────────────────────────────────────────────────────────────────────

_MESES_PT = ["Janeiro","Fevereiro","Março","Abril","Maio","Junho",
             "Julho","Agosto","Setembro","Outubro","Novembro","Dezembro"]


def criar_pastas_por_perfil(
    mes_full:      str,
    perfil_nome:   str | None,
    pasta_base:    str,
    usuario:       dict | None = None,
) -> list[str]:
    """
    Cria pasta_base/Loja xx/<DD-MM> para cada dia do mês, em cada loja dos perfis.
    Retorna lista de caminhos criados.
    """
    import calendar
    import os
    from core.controle_logic import carregar_perfis, get_perfis_do_mes

    nome_mes, _, ano_str = mes_full.partition("/")
    mes_num = _MESES_PT.index(nome_mes.strip()) + 1
    ano     = int(ano_str)
    dias    = [f"{d:02d}-{mes_num:02d}"
               for d in range(1, calendar.monthrange(ano, mes_num)[1] + 1)]

    perfis     = carregar_perfis(usuario or {})
    perfis_mes = get_perfis_do_mes(perfis, mes_full)

    if perfil_nome:
        perfis_mes = [p for p in perfis_mes if p.get("nome") == perfil_nome]

    criadas: list[str] = []

    for perfil in perfis_mes:
        for loja in (perfil.get("lojas") or []):
            nome_loja = str(loja.get("loja", "")).strip()
            if not nome_loja:
                continue
            if not nome_loja.lower().startswith("loja"):
                nome_loja = f"Loja {nome_loja}"
            for dia in dias:
                caminho = os.path.join(pasta_base, nome_loja, dia)
                os.makedirs(caminho, exist_ok=True)
                criadas.append(caminho)

    return criadas


def meses_disponiveis(perfis: list[dict]) -> list[str]:
    meses = sorted(
        {p.get("mes", "") for p in perfis if p.get("mes")},
        key=lambda s: (
            int(s.split("/")[1]),
            ["Janeiro","Fevereiro","Março","Abril","Maio","Junho",
             "Julho","Agosto","Setembro","Outubro","Novembro","Dezembro"]
            .index(s.split("/")[0]) + 1,
        ) if "/" in s else (0, 0),
    )
    return meses
