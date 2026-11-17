"""
conciliador/regras_livro.py — Livro Fiscal de Entradas (PDF) × Contabilidade (conta 446), sem interface.

    ler_livro          — valor contábil por dia e CFOP (CFOPS_ALVO) e as notas de cada dia
    ler_contabilidade  — débitos da conta 446 por dia (Razão em Excel) e os lançamentos de cada dia
    analisar           — o resultado da tela: dia a dia, total do período, CFOPs e, nos dias com
                         divergência, os lançamentos sem par do lado maior (mesma regra da tela antiga)

Usado pela tela nova (ui_qt/conciliador.py) e pela antiga (conciliador/livro_entrada.py).
"""
from datetime import datetime
import pandas as pd
import re
import os

# ─────────────────────────────────────────────
#  CFOPs desta aplicação
# ─────────────────────────────────────────────
CFOPS_ALVO = {
    "1.202","1.209","1.210","1.411","1.553","1.661","1.662",
    "2.201","2.202","2.203","2.209","2.210","2.411","2.553",
    "2.661","2.918","2.921","3.202",
}
CONTA_CONTAB = 446

# ─────────────────────────────────────────────
#  Helpers
# ─────────────────────────────────────────────
def _eh_moeda(s):
    s = str(s).strip()
    return bool(
        re.fullmatch(r"[0-9]{1,3}(?:\.[0-9]{3})*,[0-9]{2}", s)
        or re.fullmatch(r"[0-9]+[.,][0-9]{2}", s)
    )

def _parse_valor(v):
    if not v: return 0.0
    return float(str(v).replace(".", "").replace(",", "."))

def _fmt(v):
    try:
        return (f"R$ {float(v):,.2f}"
                .replace(",","X").replace(".",",").replace("X","."))
    except:
        return "R$ 0,00"

def _extrair_data(tokens):
    for t in tokens:
        if re.match(r"\d{2}[/\-]\d{2}[/\-]\d{4}", t):
            return t
    return None

# ─────────────────────────────────────────────
#  Extração do CFOP  (layout Entradas: valor → CFOP → ICMS)
# ─────────────────────────────────────────────
def _extrair_cfop(tokens):
    if "ICMS" in tokens:
        idx = tokens.index("ICMS")
        for i in range(max(0, idx - 4), idx):
            if tokens[i] in CFOPS_ALVO:
                return tokens[i]
    for t in tokens:
        if t in CFOPS_ALVO:
            return t
    return None

def _valor_contabil_livro(tokens, cfop_tok):
    for i, t in enumerate(tokens):
        if t == cfop_tok and i > 0:
            for j in range(i - 1, -1, -1):
                if _eh_moeda(tokens[j]):
                    return tokens[j]
    return None

# ─────────────────────────────────────────────
#  Leitura do Livro (PDF)
#  Retorna:
#    por_dia   → {dd/mm: {cfop: float}}
#    registros → {dd/mm: [ {esp, ser, numero, emitente, cfop, valor} ]}
# ─────────────────────────────────────────────
def ler_livro(pdf_path):
    por_dia   = {}
    registros = {}
    if not os.path.exists(pdf_path):
        return por_dia, registros

    import pdfplumber
    with pdfplumber.open(pdf_path) as pdf:
        for pagina in pdf.pages:
            texto = pagina.extract_text()
            if not texto:
                continue
            for linha in texto.splitlines():
                tokens = linha.split()
                cfop = _extrair_cfop(tokens)
                if cfop is None:
                    continue
                valor_str = _valor_contabil_livro(tokens, cfop)
                if valor_str is None:
                    continue
                data_raw = _extrair_data(tokens)
                if data_raw is None:
                    continue
                try:
                    data_fmt = pd.to_datetime(data_raw, dayfirst=True).strftime("%d/%m")
                except:
                    continue

                por_dia.setdefault(data_fmt, {})
                por_dia[data_fmt][cfop] = por_dia[data_fmt].get(cfop, 0.0) + _parse_valor(valor_str)

                esp    = tokens[1] if len(tokens) > 1 else ""
                ser    = tokens[2] if len(tokens) > 2 else ""
                numero = tokens[3] if len(tokens) > 3 else ""

                # emitente: tokens após ICMS + código, retirando inscrição estadual (só dígitos) no fim
                emitente = ""
                if "ICMS" in tokens:
                    icms_i      = tokens.index("ICMS")
                    nome_tokens = tokens[icms_i + 2:]
                    if nome_tokens and re.fullmatch(r"\d+", nome_tokens[-1]):
                        nome_tokens = nome_tokens[:-1]
                    emitente = " ".join(nome_tokens)

                registros.setdefault(data_fmt, []).append({
                    "esp":      esp,
                    "ser":      ser,
                    "numero":   numero,
                    "emitente": emitente,
                    "cfop":     cfop,
                    "valor":    _parse_valor(valor_str),
                })

    return por_dia, registros


# ─────────────────────────────────────────────
#  Leitura da Contabilidade (Excel, conta 446)
#  Retorna:
#    por_dia   → {dd/mm: float}
#    registros → {dd/mm: [ {seq, doc, hist, conta_partida, valor} ]}
# ─────────────────────────────────────────────
def _extrair_conta_num(texto):
    if not isinstance(texto, str):
        texto = "" if pd.isna(texto) else str(texto)
    m = re.search(r'\b(\d{3,4})\b', texto.upper())
    if m:
        try: return int(m.group(1))
        except: pass
    return None

def ler_contabilidade(excel_path):
    por_dia = {}
    registros = {}

    if not excel_path or not os.path.exists(excel_path):
        return por_dia, registros

    try:
        # Escolhe engine conforme extensão (.xls antigo exige xlrd)
        ext = os.path.splitext(excel_path)[1].lower()
        engine = "xlrd" if ext == ".xls" else None

        # Lê TODAS as abas
        all_sheets = pd.read_excel(excel_path, header=None, sheet_name=None,
                                   engine=engine)

        # Junta tudo
        df = pd.concat(all_sheets.values(), ignore_index=True)

    except Exception as e:
        raise ValueError(f"Não foi possível ler o Excel:\n{e}\n\n"
                         "Dica: arquivos .xls precisam da biblioteca xlrd.") from e

    COL_DATA, COL_SEQ, COL_DOC, COL_HIST, COL_CONTA, COL_DEB = 0, 1, 4, 5, 7, 8
    dentro_bloco = False

    for _, row in df.iterrows():
        texto_bloco = (
            ("" if pd.isna(row[COL_CONTA]) else str(row[COL_CONTA])) + " " +
            ("" if pd.isna(row[COL_HIST])  else str(row[COL_HIST]))
        ).upper()

        if str(CONTA_CONTAB) in texto_bloco or "DEVOLU" in texto_bloco:
            nb = _extrair_conta_num(texto_bloco)
            if nb == CONTA_CONTAB:
                dentro_bloco = True
                continue

        if not dentro_bloco:
            continue

        cp_txt = "" if pd.isna(row[COL_CONTA]) else str(row[COL_CONTA]).upper()
        if "TOTAL DEB" in cp_txt or "TOTAL CRED" in cp_txt:
            dentro_bloco = False
            continue

        valor = pd.to_numeric(row[COL_DEB], errors="coerce")
        if pd.isna(valor) or float(valor) == 0.0:
            continue

        data_raw = row[COL_DATA]
        if isinstance(data_raw, (pd.Timestamp, datetime)):
            data_fmt = data_raw.strftime("%d/%m")
        else:
            m = re.search(r"(\d{2}[/-]\d{2})(?:[/-](\d{4}))?", str(data_raw))
            if not m:
                continue
            dm  = m.group(1).replace("-","/")
            ano = m.group(2) if m.group(2) else str(datetime.today().year)
            try:
                data_fmt = pd.to_datetime(f"{dm}/{ano}", dayfirst=True).strftime("%d/%m")
            except:
                continue

        por_dia[data_fmt] = por_dia.get(data_fmt, 0.0) + float(valor)

        registros.setdefault(data_fmt, []).append({
            "seq":           "" if pd.isna(row[COL_SEQ])  else str(row[COL_SEQ]).strip(),
            "doc":           "" if pd.isna(row[COL_DOC])  else str(row[COL_DOC]).strip(),
            "hist":          "" if pd.isna(row[COL_HIST]) else str(row[COL_HIST]).strip(),
            "conta_partida": "" if pd.isna(row[COL_CONTA])else str(row[COL_CONTA]).strip(),
            "valor":         float(valor),
        })

    return por_dia, registros


# ─────────────────────────────────────────────
#  Helpers de divergência
# ─────────────────────────────────────────────

def _regs_sem_par(regs_origem, valores_destino, tol=0.02):
    """
    Retorna os registros de `regs_origem` cujo valor não tem correspondente
    (dentro da tolerância `tol`) na lista `valores_destino`.
    Usa matching one-to-one: cada valor de destino só "cobre" um registro.
    """
    disponiveis = list(valores_destino)  # cópia para consumir
    sem_par = []
    for r in regs_origem:
        v = r["valor"]
        encontrou = False
        for i, vd in enumerate(disponiveis):
            if abs(v - vd) <= tol:
                disponiveis.pop(i)
                encontrou = True
                break
        if not encontrou:
            sem_par.append(r)
    return sem_par


def _buscar_candidatos(regs, alvo, tol=0.02):
    """
    Tenta encontrar o subconjunto de `regs` cuja soma ≈ `alvo`.
    Retorna a lista de registros se encontrar, [] caso contrário.
    Limita a busca para evitar explosão combinatória (≤ 20 itens).
    """
    if not regs or alvo <= 0:
        return []

    n = len(regs)
    if n > 20:
        return []  # muitos itens, pula busca exaustiva

    from itertools import combinations
    valores = [r["valor"] for r in regs]

    for tamanho in range(1, n + 1):
        for indices in combinations(range(n), tamanho):
            if abs(sum(valores[i] for i in indices) - alvo) <= tol:
                return [regs[i] for i in indices]
    return []


def _ordem_dia(d):
    """'dd/mm' → (mês, dia): mesma ordem de antes, sem depender de ano (29/02 não quebra)."""
    dia, mes = d.split("/")
    return int(mes), int(dia)


def analisar(livro_por_dia, livro_regs, cont_por_dia, cont_regs) -> dict:
    """Mesma análise da tela antiga, em dados em vez de texto.

    dias: [{dia, livro, contab, dif, ok, cfops: {cfop: valor}}]
    divergencias: [{dia, livro, contab, dif, lado: 'livro' | 'contab', lancamentos: [...],
                    todos: True quando não houve candidato nem sem-par e mostra o dia inteiro}]
    """
    todos = sorted(set(livro_por_dia) | set(cont_por_dia), key=_ordem_dia)
    dias, divergencias = [], []
    for dia in todos:
        cfops = livro_por_dia.get(dia, {})
        tl, tc = sum(cfops.values()), cont_por_dia.get(dia, 0.0)
        dif = tl - tc
        ok = abs(dif) < 0.01
        dias.append({"dia": dia, "livro": tl, "contab": tc, "dif": dif, "ok": ok, "cfops": dict(cfops)})
        if ok:
            continue
        if dif > 0:
            # Livro maior: notas do livro sem correspondência na contabilidade
            regs = livro_regs.get(dia, [])
            outros = sorted(r["valor"] for r in cont_regs.get(dia, []))
            candidatos = _buscar_candidatos(regs, abs(dif))
            sem_par = _regs_sem_par(regs, outros)
            exibir = sem_par if sem_par else (candidatos if candidatos else regs)
            lado = "livro"
        else:
            # Contabilidade maior: lançamentos da 446 sem correspondência no livro
            regs = cont_regs.get(dia, [])
            outros = sorted(r["valor"] for r in livro_regs.get(dia, []))
            candidatos = _buscar_candidatos(regs, abs(dif))
            sem_par = _regs_sem_par(regs, outros)
            exibir = candidatos if candidatos else (sem_par if sem_par else regs)
            lado = "contab"
        divergencias.append({"dia": dia, "livro": tl, "contab": tc, "dif": dif, "lado": lado,
                             "lancamentos": exibir if regs else [],
                             "todos": bool(regs) and not candidatos and not sem_par})
    tot_l = sum(sum(v.values()) for v in livro_por_dia.values())
    tot_c = sum(cont_por_dia.values())
    cfop_periodo = {}
    for d in livro_por_dia.values():
        for cfop, val in d.items():
            cfop_periodo[cfop] = cfop_periodo.get(cfop, 0.0) + val
    return {"dias": dias, "divergencias": divergencias, "total_livro": tot_l, "total_contab": tot_c,
            "total_dif": tot_l - tot_c, "cfops": dict(sorted(cfop_periodo.items()))}


def analisar_arquivos(pdf_path: str, excel_path: str = "") -> dict:
    livro_por_dia, livro_regs = ler_livro(pdf_path)
    cont_por_dia, cont_regs = ler_contabilidade(excel_path) if excel_path else ({}, {})
    res = analisar(livro_por_dia, livro_regs, cont_por_dia, cont_regs)
    res["sem_446"] = bool(excel_path) and not cont_por_dia
    return res
