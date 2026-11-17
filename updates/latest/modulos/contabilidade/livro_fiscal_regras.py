"""
livro_fiscal_regras.py — Livro Fiscal de Saída (sem interface).

    Leitura dos PDFs: livro fiscal (por CFOP válido), cupons, notas à vista e notas a prazo
    Livro × Relatórios     — conciliar_relatorios: por número do documento, só no livro, diferenças de valor,
                             comparativo NFC-e/NF-e e geral, notas GoodCard (à vista)
    Livro × Contabilidade  — comparar_diario: NFC-e e NF-e por dia, livro × razão (tipo_documento classifica
                             cada lançamento do razão pela conta: 1575, 989, coligadas, 1022/430, 1253/1179…)

Usado pela tela nova (ui_qt/livro_fiscal.py) e pela antiga (livro_fiscal.py) — mesmas regras.
"""
import os
import re
from datetime import date, datetime

import pandas as pd

# ══════════════════════════════════════════════════════════════════════════════
#  CONSTANTES
# ══════════════════════════════════════════════════════════════════════════════

CFOPS_VALIDOS = {
    "5.102", "5.403", "5.405", "5.646", "5.655", "5.656",
    "6.108", "6.403", "6.404", "7.102",
}
CFOPS_EXCLUIDOS = {"5.409"}

# ══════════════════════════════════════════════════════════════════════════════
#  HELPERS DE PARSING  (sem alterações)
# ══════════════════════════════════════════════════════════════════════════════

def _eh_moeda(s):
    if not s:
        return False
    s = str(s).strip()
    return bool(
        re.fullmatch(r"[0-9]{1,3}(?:\.[0-9]{3})*,[0-9]{2}", s)
        or re.fullmatch(r"[0-9]+[.,][0-9]{2}", s)
    )

def parse_valor(valor_str):
    if not valor_str:
        return 0.0
    v = str(valor_str).replace(".", "").replace(",", ".")
    try:
        return float(v)
    except Exception:
        return 0.0

def _fmt(v):
    try:
        return (f"R$ {float(v):,.2f}"
                .replace(",", "X").replace(".", ",").replace("X", "."))
    except Exception:
        return "R$ 0,00"

def extrair_data(tokens):
    for t in tokens:
        if re.match(r"\d{2}[/\-]\d{2}[/\-]\d{4}", t) or re.match(r"\d{4}[/\-]\d{2}[/\-]\d{2}", t):
            return t
    return None

def extrair_cfop(tokens):
    """Extrai o CFOP real ignorando colunas de NÚMERO, DIA, SÉRIE."""
    if "ICMS" in tokens:
        idx = tokens.index("ICMS")
        for t in tokens[idx:idx + 6]:
            if t in CFOPS_VALIDOS or t in CFOPS_EXCLUIDOS:
                return t
    for t in tokens[-6:]:
        if t in CFOPS_VALIDOS or t in CFOPS_EXCLUIDOS:
            return t
    return None

def extrair_valor_linha_livro(tokens):
    """Retorna o valor contábil imediatamente antes do CFOP."""
    cfop_tok = extrair_cfop(tokens)
    if cfop_tok is None:
        return None

    cfop_idx = None
    if "ICMS" in tokens:
        icms_pos = len(tokens) - 1 - tokens[::-1].index("ICMS")
        start = max(0, icms_pos - 8)
        for i in range(icms_pos, start - 1, -1):
            if tokens[i] == cfop_tok:
                cfop_idx = i
                break

    if cfop_idx is None:
        for i in range(len(tokens) - 1, -1, -1):
            if tokens[i] == cfop_tok:
                cfop_idx = i
                break

    if cfop_idx is None:
        return None

    for j in range(cfop_idx - 1, -1, -1):
        if _eh_moeda(tokens[j]):
            return tokens[j]
    return None

def canonicalizar(serie, numero):
    def clean(x):
        x = re.sub(r"[^\d-]", "", str(x))
        x = x.split("-")[0]
        return x
    try:
        s = str(int(clean(serie)))
        n = str(int(clean(numero)))
        return (s, n)
    except Exception:
        return None

# ══════════════════════════════════════════════════════════════════════════════
#  EXTRATORES DE PDF  (sem alterações)
# ══════════════════════════════════════════════════════════════════════════════

def extrair_livro_como_lista(pdf_path):
    registros = []
    if not os.path.exists(pdf_path):
        return registros
    import pdfplumber
    with pdfplumber.open(pdf_path) as pdf:
        for pagina in pdf.pages:
            texto = pagina.extract_text()
            if not texto:
                continue
            for linha in texto.splitlines():
                tokens = linha.split()
                cfop = extrair_cfop(tokens)
                if cfop is None or cfop in CFOPS_EXCLUIDOS:
                    continue
                tokens_upper = [t.upper() for t in tokens]
                if any(t in tokens_upper for t in ["NFCE", "NFE", "NFS", "MFE"]):
                    for i, t in enumerate(tokens_upper):
                        if t in ["NFCE", "NFE", "NFS", "MFE"] and i + 2 < len(tokens):
                            serie, numero = tokens[i + 1], tokens[i + 2]
                            valor = extrair_valor_linha_livro(tokens)
                            if not valor:
                                break
                            registros.append({
                                "serie":       serie,
                                "numero":      numero,
                                "fiscal":      t,
                                "valor_float": parse_valor(valor),
                                "data":        extrair_data(tokens),
                            })
                            break
    return registros


def extrair_cupons(pdf_path):
    documentos = {}
    if not os.path.exists(pdf_path):
        return documentos
    CANCEL_KEYS = ("CANCEL", "CANCELADO", "CANCELADA", "CANC.", "CANC")
    TOTAL_KEYS  = ("TOTAL", "TOTAIS")
    VENDA_KEYS  = ("VENDA PIX", "VENDA A CARTAO", "VENDA DINHEIRO", "DESCRICAO TOTAIS")

    import pdfplumber
    with pdfplumber.open(pdf_path) as pdf:
        for pagina in pdf.pages:
            texto = pagina.extract_text()
            if not texto:
                continue
            for linha in texto.splitlines():
                tokens = linha.split()
                if any(t in CFOPS_EXCLUIDOS for t in tokens):
                    continue
                if not any(t in CFOPS_VALIDOS for t in tokens):
                    continue
                up = linha.upper()
                if any(key in up for key in CANCEL_KEYS):
                    continue
                if any(key in up for key in TOTAL_KEYS):
                    continue
                if any(key in up for key in VENDA_KEYS):
                    continue
                if "NORMAL" not in up:
                    continue
                numeros = re.findall(r"\d+", linha)
                if len(numeros) < 2:
                    continue
                serie  = numeros[0]
                numero = numeros[1]
                par = canonicalizar(serie, numero)
                if not par:
                    continue
                valores = [t for t in tokens if _eh_moeda(t)]
                if not valores:
                    continue
                documentos[par] = {"tipo": "Cupom", "valor": valores[-1]}
    return documentos


def extrair_notas(pdf_path):
    documentos = {}
    if not os.path.exists(pdf_path):
        return documentos

    import pdfplumber
    with pdfplumber.open(pdf_path) as pdf:
        for pagina in pdf.pages:
            texto = pagina.extract_text() or ""
            for linha in texto.splitlines():
                up = linha.upper().strip()
                if not up:
                    continue
                if up.startswith("VENDA") or up.startswith("CODPOS") or up.startswith("TOTAL"):
                    continue
                tokens_raw = linha.split()
                if any(t in CFOPS_EXCLUIDOS for t in tokens_raw):
                    continue
                if not any(t in CFOPS_VALIDOS for t in tokens_raw):
                    continue

                tokens = [t.strip().strip(".,;:/\\()[]") for t in tokens_raw]
                tokens_upper = [t.upper() for t in tokens]
                if len(tokens) < 2:
                    continue

                tokens_norm = []
                for t in tokens:
                    m = re.match(r"^([A-Za-z\-]+[A-Za-z0-9]*)(\d{1,3}(?:\.\d{3})*,\d{2})$", t)
                    if m:
                        tokens_norm.append(m.group(1))
                        tokens_norm.append(m.group(2))
                    else:
                        tokens_norm.append(t)
                tokens = tokens_norm

                recombined = []
                i = 0
                while i < len(tokens):
                    t = tokens[i]
                    if i + 1 < len(tokens):
                        nxt = tokens[i + 1]
                        if re.fullmatch(r"\d{1,3},\d{2}", nxt) and re.fullmatch(r"\d{1,3}", t):
                            merged = (t + nxt).replace(".", "")
                            recombined.append(merged)
                            i += 2
                            continue
                    recombined.append(t)
                    i += 1
                tokens = recombined
                tokens_upper = [t.upper() for t in tokens]

                cond = None
                for t in tokens_upper:
                    if re.fullmatch(r'GOOD[A-Z]*', t):
                        cond = "GOOD"
                        break

                nota  = tokens[0] if len(tokens) > 0 else None
                serie = tokens[1] if len(tokens) > 1 else None
                if not nota or not serie or not re.fullmatch(r"\d{6}", str(nota)) or not re.fullmatch(r"\d{3}", str(serie)):
                    nums = [t for t in tokens if re.fullmatch(r"\d+", t)]
                    if len(nums) >= 2:
                        nota  = nums[0]
                        serie = nums[1]
                    else:
                        continue

                valor_liquido = None

                def eh_moeda(s):
                    return (re.fullmatch(r"[0-9]{1,3}(?:\.[0-9]{3})*,[0-9]{2}", s)
                            or re.fullmatch(r"[0-9]+[.,][0-9]{2}", s))

                forma_idx = None
                for i, t in enumerate(tokens):
                    if re.fullmatch(r"[A-Z]{2,}\-?[A-Z0-9]*", t):
                        forma_idx = i
                        break
                if forma_idx is not None:
                    for j in range(forma_idx + 1, len(tokens)):
                        if eh_moeda(tokens[j]) and parse_valor(tokens[j]) > 0:
                            valor_liquido = tokens[j]
                            break

                if not valor_liquido:
                    cfop_idx = None
                    for i, t in enumerate(tokens):
                        if t in CFOPS_VALIDOS:
                            cfop_idx = i
                            break
                    if cfop_idx is not None:
                        valores_antes = [
                            (parse_valor(tokens[j]), tokens[j])
                            for j in range(cfop_idx - 1, -1, -1)
                            if eh_moeda(tokens[j]) and parse_valor(tokens[j]) > 0
                        ]
                        if valores_antes:
                            valores_antes.sort(reverse=True)
                            valor_liquido = valores_antes[0][1]

                if not valor_liquido:
                    for j in range(len(tokens) - 1, -1, -1):
                        if eh_moeda(tokens[j]) and parse_valor(tokens[j]) > 0:
                            valor_liquido = tokens[j]
                            break

                if not valor_liquido:
                    continue

                par = canonicalizar(serie, nota)
                if not par:
                    continue

                documentos[par] = {
                    "tipo":  "Nota",
                    "valor": valor_liquido,
                    "data":  extrair_data(tokens),
                    "cond":  cond,
                }

    return documentos


def extrair_prazo(pdf_path):
    documentos = {}
    if not os.path.exists(pdf_path):
        return documentos

    pad = re.compile(
        r'(?:^|\s)'
        r'(\d{1,2})\s+'
        r'(\d{4,6})\s+'
        r'(\d{1,3})\s+'
        r'.*?'
        r'([0-9]{1,3}(?:\.[0-9]{3})*,[0-9]{2})'
        r'(?:\s+[Ss])?\b'
    )

    def _canon(serie, nota):
        return (str(serie).strip(), str(nota).strip())

    import pdfplumber
    with pdfplumber.open(pdf_path) as pdf:
        for pagina in pdf.pages:
            texto = pagina.extract_text() or ""
            for linha in texto.splitlines():
                u = (linha or "").upper().strip()
                eh_total_resumo = (
                    u.startswith("TOTAL") or
                    "TOTAL FILIAL" in u or
                    "TOTAL GERAL" in u or
                    u.startswith("CLIENTE TOTAL")
                )
                if eh_total_resumo:
                    continue
                m = pad.search(linha)
                if not m:
                    continue
                filial, nota, serie, valor = m.groups()
                par = _canon(serie, nota)
                documentos[par] = {"tipo": "Prazo", "valor": valor, "data": None}

    return documentos


# ══════════════════════════════════════════════════════════════════════════════
#  LIVRO × RELATÓRIOS  (antes dentro da tela Tk)
# ══════════════════════════════════════════════════════════════════════════════

def normalizar_numero(n):
    n = str(n).replace(".", "").replace(",", "").strip()
    return n.lstrip("0") or "0"


def agrupar_lista(registros):
    """Livro: soma por número (normalizado) e a 1ª série vista de cada número."""
    agrupado, mapa_series = {}, {}
    for r in registros:
        numero = normalizar_numero(r.get("numero"))
        agrupado[numero] = agrupado.get(numero, 0.0) + r.get("valor_float", 0.0)
        if numero not in mapa_series:
            mapa_series[numero] = str(r.get("serie")).strip()
    return agrupado, mapa_series


def agrupar_dict(docs):
    """Relatórios: soma por número (normalizado)."""
    agrupado = {}
    for key, meta in docs.items():
        if not (isinstance(key, tuple) and len(key) >= 2):
            continue
        numero = normalizar_numero(key[1])
        agrupado[numero] = agrupado.get(numero, 0.0) + parse_valor(meta.get("valor"))
    return agrupado


def _ordem_numero(n):
    return re.sub(r"[^0-9]", "", str(n)).lstrip("0") or "0"


def conciliar_relatorios(registros_livro, docs_cupons, docs_notas, docs_prazo):
    """Livro × (cupons + notas à vista + notas a prazo), pelo número do documento.

    Retorna: so_no_livro [{numero, serie, valor}], diferencas [{numero, serie, livro, relatorio, dif}],
    total_difs, em_ambos (qtd), por_tipo {NFCE/NFS: {livro, relatorio, dif}}, geral {livro, relatorio, dif},
    notas_good [{serie, numero, valor}].
    """
    docs_outros = {**docs_cupons, **docs_notas, **docs_prazo}
    docs_outros = {k: v for k, v in docs_outros.items() if isinstance(k, tuple) and len(k) >= 2}
    livro_ag, mapa_series = agrupar_lista(registros_livro)
    outros_ag = agrupar_dict(docs_outros)
    so_no_livro = set(livro_ag) - set(outros_ag)
    em_ambos = set(livro_ag) & set(outros_ag)

    diferencas, total_difs = [], 0.0
    for numero in sorted(em_ambos):
        vl, vo = livro_ag[numero], outros_ag[numero]
        if abs(vl - vo) > 0.01:
            total_difs += abs(vl - vo)
            diferencas.append({"numero": numero, "serie": mapa_series.get(numero, "-"), "livro": vl,
                               "relatorio": vo, "dif": vl - vo})

    nfce_livro = sum(r["valor_float"] for r in registros_livro if r["fiscal"] == "NFCE")
    nfs_livro = sum(r["valor_float"] for r in registros_livro if r["fiscal"] == "NFS")
    cupons = sum(agrupar_dict(docs_cupons).values())
    vista = sum(parse_valor(m.get("valor")) for m in docs_notas.values() if m.get("valor"))
    prazo = sum(parse_valor(m.get("valor")) for m in docs_prazo.values() if m.get("valor"))
    notas = vista + prazo

    good = []
    for key, meta in docs_notas.items():
        c = meta.get("cond")
        if isinstance(key, tuple) and c is not None and c.startswith("GOOD"):
            serie, numero = key[:2]
            good.append({"serie": str(serie), "numero": str(numero),
                         "valor": parse_valor(meta.get("valor")) if meta.get("valor") else 0.0})
    good.sort(key=lambda g: (g["serie"], _ordem_numero(g["numero"])))

    return {
        "so_no_livro": [{"numero": n, "serie": mapa_series.get(n, "-"), "valor": livro_ag.get(n, 0.0)}
                        for n in sorted(so_no_livro)],
        "em_ambos": len(em_ambos),
        "diferencas": diferencas,
        "total_difs": total_difs,
        "por_tipo": {"NFCE": {"livro": nfce_livro, "relatorio": cupons, "dif": nfce_livro - cupons},
                     "NFS": {"livro": nfs_livro, "relatorio": notas, "dif": nfs_livro - notas}},
        "geral": {"livro": nfce_livro + nfs_livro, "relatorio": cupons + notas,
                  "dif": (nfce_livro + nfs_livro) - (cupons + notas)},
        "notas_good": good,
        "contagem": {"livro": len(registros_livro), "cupons": len(docs_cupons), "vista": len(docs_notas),
                     "prazo": len(docs_prazo)},
    }


def analisar_relatorios(livro, cupons, notas, prazo):
    return conciliar_relatorios(extrair_livro_como_lista(livro), extrair_cupons(cupons), extrair_notas(notas),
                                extrair_prazo(prazo))


# ══════════════════════════════════════════════════════════════════════════════
#  LIVRO × CONTABILIDADE (diário)  (antes dentro da tela Tk)
# ══════════════════════════════════════════════════════════════════════════════

def _nf_por_1575(doc_str):
    """Conta 1575: série < 25 no documento 'nnn - sss' = NFCE; senão NFS."""
    try:
        m = re.search(r'(\d+)\s*-\s*(\d{3})\s*-?', str(doc_str))
        if not m:
            return None
        return "NFCE" if int(m.group(2)) < 25 else "NFS"
    except Exception:
        return None


def _por_documento(doc_raw):
    try:
        return "NFCE" if 1 <= int(doc_raw) <= 100 else "NFS"
    except Exception:
        return "NFS"


def tipo_documento(doc_raw, texto_conta):
    """Classifica o lançamento da contabilidade em NFCE ou NFS (mesmas regras da tela antiga)."""
    texto_valor = str(texto_conta).upper()
    match = re.search(r'(\d{3,4})', texto_valor)
    conta_num = int(match.group(1)) if match else None
    if conta_num == 1575:
        return _nf_por_1575(doc_raw) or _por_documento(doc_raw)
    if "COLIGADAS" in texto_valor or conta_num in (1022, 430):
        return "NFS"
    if conta_num == 989 or "DEPÓSITO" in texto_valor:
        return "NFCE"
    if conta_num is not None and conta_num in (1253, 1179):
        return "NFS"
    return _por_documento(doc_raw)


def livro_por_dia(registros_livro):
    out = {}
    for r in registros_livro:
        try:
            data_fmt = pd.to_datetime(r.get("data", ""), dayfirst=True).strftime("%d/%m")
        except Exception:
            data_fmt = None
        if data_fmt:
            tipo = "NFCE" if r["fiscal"] == "NFCE" else "NFS"
            out.setdefault(data_fmt, {"NFCE": 0.0, "NFS": 0.0})
            out[data_fmt][tipo] += r["valor_float"]
    return out


def _data_contab(v):
    if isinstance(v, (pd.Timestamp, datetime)):
        return v.strftime("%d/%m")
    m = re.search(r'(\d{2}[/-]\d{2})(?:[/-](\d{4}))?', str(v).strip())
    if not m:
        return None
    ano = m.group(2) if m.group(2) else str(date.today().year)
    try:
        return pd.to_datetime(f"{m.group(1).replace('-', '/')}/{ano}", dayfirst=True).strftime("%d/%m")
    except Exception:
        return None


def contabilidade_por_dia(df):
    """Razão (sem cabeçalho): data na coluna 0, documento na 4, conta na 7, valor na 9; CFOP 5.409 fora."""
    out = {}
    for _, row in df.iterrows():
        valor = pd.to_numeric(row[9], errors="coerce")
        if pd.isna(valor):
            continue
        if any(cfop in " ".join(str(x) for x in row.values).upper() for cfop in CFOPS_EXCLUIDOS):
            continue
        data_fmt = _data_contab(row[0])
        if data_fmt:
            tipo = tipo_documento(row[4], row[7])
            out.setdefault(data_fmt, {"NFCE": 0.0, "NFS": 0.0})
            out[data_fmt][tipo] += valor
    return out


def _ordem_dia(d):
    dia, mes = d.split("/")
    return int(mes), int(dia)


def comparar_diario(livro_dia, contab_dia):
    """dias [{dia, livro_nfce, cont_nfce, livro_nfs, cont_nfs}], totais e divergências (dia, tipo, livro, contab)."""
    dias = []
    for d in sorted(set(livro_dia) | set(contab_dia), key=_ordem_dia):
        l, c = livro_dia.get(d, {}), contab_dia.get(d, {})
        dias.append({"dia": d, "livro_nfce": l.get("NFCE", 0.0), "cont_nfce": c.get("NFCE", 0.0),
                     "livro_nfs": l.get("NFS", 0.0), "cont_nfs": c.get("NFS", 0.0)})
    tot = {k: sum(x[k] for x in dias) for k in ("livro_nfce", "cont_nfce", "livro_nfs", "cont_nfs")}
    div = []
    for x in dias:
        if abs(x["livro_nfce"] - x["cont_nfce"]) > 0.01:
            div.append({"dia": x["dia"], "tipo": "NFCE", "livro": x["livro_nfce"], "contab": x["cont_nfce"]})
        if abs(x["livro_nfs"] - x["cont_nfs"]) > 0.01:
            div.append({"dia": x["dia"], "tipo": "NFS", "livro": x["livro_nfs"], "contab": x["cont_nfs"]})
    return {"dias": dias, "totais": tot, "divergencias": div}


def analisar_contabilidade(pdf, excel):
    return comparar_diario(livro_por_dia(extrair_livro_como_lista(pdf)),
                           contabilidade_por_dia(pd.read_excel(excel, header=None)))
