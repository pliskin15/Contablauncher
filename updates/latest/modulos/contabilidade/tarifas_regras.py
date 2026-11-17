# -*- coding: utf-8 -*-
"""
tarifas_regras.py — Robô de Busca (sem interface).

Percorre uma pasta (com subpastas), lê os Excel, localiza Data/Histórico/Valor pelo nome do cabeçalho e
exporta para CSV as linhas cujo Histórico atende ao parâmetro de busca (termos + modo: começa com /
contém / igual). Os termos, o modo e as pastas ficam salvos entre execuções.

Usado pela tela nova (ui_qt/tarifas.py) e pela antiga (tarifas.py).
"""
import csv
import datetime as dt
import json
import os
import re
import unicodedata

PREFIXOS_PADRAO = ["TAR LIQ", "TAR BAIXA", "TAR PIX", "TARIFA"]
MODOS = {"Começa com": "starts", "Contém": "contains", "Igual a": "equals"}
NOMES_DATA = ["data", "dt", "data lancamento", "data movimento", "dt lancamento", "dia"]
NOMES_HIST = ["historico", "hist", "descricao", "descricao do lancamento", "lancamento"]
NOMES_VALOR = ["valor", "vlr", "valor r$", "valor (r$)", "montante"]
LINHAS_CAB = 40
EXTENSOES = (".xlsx", ".xlsm", ".xls")
CFG_PATH = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "Cofre", "tarifas", "tarifas_config.json")


# ---------------- configuração salva ----------------
def carregar_cfg():
    try:
        with open(CFG_PATH, "r", encoding="utf-8") as f:
            c = json.load(f)
        if isinstance(c.get("termos"), list):
            return c
    except Exception:
        pass
    return {"termos": list(PREFIXOS_PADRAO), "modo": "Começa com", "pasta": "", "saida": ""}


def salvar_cfg(c):
    try:
        os.makedirs(os.path.dirname(CFG_PATH), exist_ok=True)
        with open(CFG_PATH, "w", encoding="utf-8") as f:
            json.dump(c, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


# ---------------- núcleo (sem tela) ----------------
def norm(s):
    if s is None:
        return ""
    s = unicodedata.normalize("NFKD", str(s))
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s).strip().lower()


def montar_filtro(termos, modo):
    ts = [norm(t) for t in termos if norm(t)]
    def ok(hist):
        h = norm(hist)
        if modo == "starts":
            return any(h.startswith(t) for t in ts)
        if modo == "contains":
            return any(t in h for t in ts)
        return any(h == t for t in ts)
    return ok


def para_data(v):
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%d/%m/%Y")
    if isinstance(v, (int, float)):
        try:
            return (dt.datetime(1899, 12, 30) + dt.timedelta(days=float(v))).strftime("%d/%m/%Y")
        except Exception:
            return str(v)
    s = str(v).strip()
    for f in ("%d/%m/%Y", "%d/%m/%y", "%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%d-%m-%Y", "%d.%m.%Y"):
        try:
            return dt.datetime.strptime(s, f).strftime("%d/%m/%Y")
        except ValueError:
            pass
    return s


def para_numero(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("R$", "").replace(" ", "")
    neg = (s.startswith("(") and s.endswith(")")) or s.endswith("-")
    s = s.strip("()-")
    if s.startswith("-"):
        neg, s = True, s[1:]
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        n = float(s)
        return -n if neg else n
    except ValueError:
        return None


def achar_cabecalho(linhas):
    for i, row in enumerate(linhas[:LINHAS_CAB]):
        cd = ch = cv = None
        for j, cel in enumerate(row):
            n = norm(cel)
            if not n:
                continue
            if cd is None and n in NOMES_DATA:
                cd = j
            elif ch is None and n in NOMES_HIST:
                ch = j
            elif cv is None and n in NOMES_VALOR:
                cv = j
        if None not in (cd, ch, cv):
            return i, cd, ch, cv
    return None


def ler_abas(caminho):
    if caminho.lower().endswith(".xls"):
        import xlrd
        wb = xlrd.open_workbook(caminho)
        for sh in wb.sheets():
            linhas = []
            for r in range(sh.nrows):
                row = []
                for c in range(sh.ncols):
                    cell = sh.cell(r, c)
                    v = cell.value
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        v = xlrd.xldate_as_datetime(v, wb.datemode)
                    elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                        v = None
                    row.append(v)
                linhas.append(tuple(row))
            yield sh.name, linhas
    else:
        import openpyxl
        wb = openpyxl.load_workbook(caminho, read_only=True, data_only=True)
        try:
            for ws in wb.worksheets:
                yield ws.title, [tuple(r) for r in ws.iter_rows(values_only=True)]
        finally:
            wb.close()


def extrair(pasta, saida, termos, modo, log, parar=lambda: False, progresso=lambda a, b: None,
            por_arquivo=lambda rel, qtd, situacao, erro: None):
    """Retorna (total_linhas, sem_cabecalho, erros).

    por_arquivo(rel, qtd, situacao, erro): chamado a cada arquivo — situacao 'ok', 'sem_cabecalho' ou 'erro'."""
    ok = montar_filtro(termos, modo)
    arquivos = []
    for raiz, _, nomes in os.walk(pasta):
        for n in nomes:
            if n.lower().endswith(EXTENSOES) and not n.startswith("~$"):
                arquivos.append(os.path.join(raiz, n))
    arquivos.sort()
    log(f"{len(arquivos)} arquivo(s) Excel encontrado(s).")
    total, erros, sem_cab = 0, [], []
    with open(saida, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["Data", "Historico", "Valor", "Arquivo", "Aba"])
        for k, caminho in enumerate(arquivos, 1):
            if parar():
                log("Interrompido pelo usuário.")
                break
            rel = os.path.relpath(caminho, pasta)
            try:
                achou, qtd = False, 0
                for aba, linhas in ler_abas(caminho):
                    cab = achar_cabecalho(linhas)
                    if not cab:
                        continue
                    achou = True
                    i, cd, ch, cv = cab
                    for row in linhas[i + 1:]:
                        if len(row) <= max(cd, ch, cv) or row[ch] is None or not ok(row[ch]):
                            continue
                        n = para_numero(row[cv])
                        w.writerow([para_data(row[cd]) if row[cd] is not None else "",
                                    str(row[ch]).strip(),
                                    "" if n is None else f"{n:.2f}".replace(".", ","),
                                    rel, aba])
                        qtd += 1
                total += qtd
                if not achou:
                    sem_cab.append(rel)
                log(f"[{k}/{len(arquivos)}] {rel}: {qtd} linha(s)")
                por_arquivo(rel, qtd, "ok" if achou else "sem_cabecalho", "")
            except Exception as e:
                erros.append((rel, str(e)))
                log(f"[{k}/{len(arquivos)}] ERRO em {rel}: {e}")
                por_arquivo(rel, 0, "erro", str(e))
            progresso(k, len(arquivos))
    if sem_cab or erros:
        with open(os.path.splitext(saida)[0] + "_pendencias.txt", "w", encoding="utf-8") as g:
            g.write("SEM CABECALHO RECONHECIDO:\n" + "\n".join(sem_cab) +
                    "\n\nERROS:\n" + "\n".join(f"{r}: {e}" for r, e in erros))
    return total, sem_cab, erros


def caminho_pendencias(saida):
    """Arquivo que extrair() grava quando há arquivo sem cabeçalho ou com erro."""
    return os.path.splitext(saida)[0] + "_pendencias.txt"


def saida_padrao(pasta):
    return os.path.join(pasta, f"tarifas_{dt.datetime.now():%Y%m%d_%H%M%S}.csv")


def ler_csv(saida, limite=5000):
    """Linhas exportadas (para mostrar na tela): [[Data, Historico, Valor, Arquivo, Aba], ...]."""
    with open(saida, newline="", encoding="utf-8-sig") as f:
        r = csv.reader(f, delimiter=";")
        next(r, None)
        linhas = []
        for row in r:
            linhas.append(row)
            if len(linhas) >= limite:
                break
        return linhas


def normalizar_termo(t):
    """Como a tela antiga guarda um termo novo: sem espaços nas pontas, em maiúsculas."""
    return (t or "").strip().upper()
