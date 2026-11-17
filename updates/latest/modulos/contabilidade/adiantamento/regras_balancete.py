"""
adiantamento/regras_balancete.py — Balancete × Financeiro (sem interface).

  • comparar: saldo do Balancete × soma do SALDO ATUAL do Financeiro por fornecedor (emp, cod)
  • conciliar_debito_credito: débito × crédito de mesmo valor dentro do mesmo centro de custo

Usado pela tela nova (ui_qt/adiantamentos.py) e pela antiga (adiantamento/balancete_financeiro.py).
"""
import csv
from collections import defaultdict

import openpyxl

TOLERANCIA_PADRAO = 0.05
STATUS = ("OK", "Divergente", "Só no Balancete", "Só no Financeiro")


# ── Lógica de negócio ─────────────────────────────────────────────────────────
def parse_balancete(ws):
    """Retorna dict  (emp, cod) -> saldo  do sheet Balancete."""
    data = {}
    skip_header = True
    for row in ws.iter_rows(values_only=True):
        if skip_header:
            if row[2] == "FORNECEDOR_EMP-FORNECEDOR_COD":
                skip_header = False
            continue
        chave_raw = row[2]
        saldo     = row[3]
        if chave_raw is None or saldo is None:
            continue
        try:
            partes = str(chave_raw).strip().split("-")
            if len(partes) < 2:
                continue
            emp = int(partes[0])
            cod = int(partes[1])
            # soma caso haja duplicatas no balancete
            data[(emp, cod)] = data.get((emp, cod), 0) + float(saldo)
        except (ValueError, TypeError):
            continue
    return data


def parse_financeiro(ws):
    """Retorna dict  (emp, cod) -> saldo_total  do sheet Financeiro (soma de parcelas)."""
    data = defaultdict(float)
    skip_header = True
    for row in ws.iter_rows(values_only=True):
        if skip_header:
            if row[1] == "EMPRESA_COD":
                skip_header = False
            continue
        try:
            emp   = int(row[2])   # FORNECEDOR_EMP
            cod   = int(row[3])   # FORNECEDOR_COD
            saldo = row[6]        # SALDO ATUAL
            if saldo is None:
                continue
            data[(emp, cod)] += float(saldo)
        except (TypeError, ValueError, IndexError):
            continue
    return data


def build_nome_map(ws):
    """Monta (emp,cod)->nome  a partir do Financeiro."""
    nomes = {}
    skip_header = True
    for row in ws.iter_rows(values_only=True):
        if skip_header:
            if row[1] == "EMPRESA_COD":
                skip_header = False
            continue
        try:
            emp  = int(row[2])
            cod  = int(row[3])
            nome = str(row[4]).strip() if row[4] else ""
            if (emp, cod) not in nomes and nome:
                nomes[(emp, cod)] = nome
        except (TypeError, ValueError, IndexError):
            continue
    return nomes


def comparar(bal, fin, nomes, tolerancia=0.05):
    """Retorna lista de dicts com divergências e matches."""
    resultados = []
    todas_chaves = set(bal) | set(fin)
    for (emp, cod) in sorted(todas_chaves):
        v_bal = bal.get((emp, cod))
        v_fin = fin.get((emp, cod))
        nome  = nomes.get((emp, cod), "")

        if v_bal is None:
            status = "Só no Financeiro"
            dif    = v_fin
        elif v_fin is None:
            status = "Só no Balancete"
            dif    = v_bal
        else:
            dif = v_bal - v_fin
            if abs(dif) <= tolerancia:
                status = "OK"
            else:
                status = "Divergente"

        resultados.append({
            "emp":    emp,
            "cod":    cod,
            "nome":   nome,
            "bal":    v_bal,
            "fin":    v_fin,
            "dif":    dif,
            "status": status,
        })
    return resultados


# ── Conciliação Débito x Crédito (por valor + Centro de Custo) ────────────────
def parse_centro_custo(valor):
    """Extrai (codigo, nome) de uma string 'COD - NOME' da coluna CENTRO DE CUSTO."""
    if valor is None:
        return None, ""
    s = str(valor).strip()
    partes = s.split("-", 1)
    if len(partes) == 2:
        cod  = partes[0].strip()
        nome = partes[1].strip()
    else:
        cod, nome = s, ""
    return cod, nome


def parse_lancamentos_conciliacao(ws):
    """
    Lê a planilha de lançamentos (colunas DATA, ..., HISTORICO,
    CENTRO DE CUSTO, CONTA PARTIDA, DEBITO, CREDITO) e retorna uma
    lista de dicts, um por lançamento (só linhas com débito ou crédito).
    """
    lancamentos = []
    header_ok = False
    for row in ws.iter_rows(values_only=True):
        if not header_ok:
            if row[0] == "DATA" and row[6] == "CENTRO DE CUSTO":
                header_ok = True
            continue
        if row[6] is None:
            continue
        try:
            data       = row[0]
            historico  = row[5]
            centro_raw = row[6]
            debito     = row[8]
            credito    = row[9]
        except IndexError:
            continue

        cod, nome = parse_centro_custo(centro_raw)
        try:
            debito  = float(debito)  if debito  not in (None, "") else 0.0
            credito = float(credito) if credito not in (None, "") else 0.0
        except (TypeError, ValueError):
            continue
        if debito == 0 and credito == 0:
            continue

        lancamentos.append({
            "data":        data,
            "historico":   historico,
            "centro_cod":  cod,
            "centro_nome": nome,
            "debito":      debito,
            "credito":     credito,
        })
    return lancamentos


def conciliar_debito_credito(lancamentos, tolerancia=0.01):
    """
    Concilia lançamentos de DÉBITO com os de CRÉDITO.

    Critérios:
      - VALOR: um débito só concilia com um crédito de mesmo valor
        (dentro da tolerância).
      - CENTRO DE CUSTO: o "casamento" só é feito dentro do mesmo
        código de centro de custo — é ele quem garante que o débito
        está sendo baixado contra o crédito do fornecedor correto
        (dois fornecedores podem ter o mesmo nome, mas nunca o mesmo
        código de centro de custo).

    Cada débito consome, no máximo, um crédito de mesmo valor no
    mesmo centro de custo (e vice-versa). Sobras de ambos os lados
    são consideradas NÃO conciliadas.

    Retorna (conciliados, nao_conciliados):
      - conciliados: lista de pares {centro_cod, centro_nome, valor,
        data_debito, historico_debito, data_credito, historico_credito}
      - nao_conciliados: lançamentos que sobraram, cada um com uma
        chave extra "tipo" ("DÉBITO" ou "CRÉDITO")
    """
    por_centro = defaultdict(lambda: {"deb": [], "cred": []})
    for lanc in lancamentos:
        grupo = por_centro[lanc["centro_cod"]]
        if lanc["debito"] > 0:
            grupo["deb"].append(lanc)
        if lanc["credito"] > 0:
            grupo["cred"].append(lanc)

    conciliados = []
    nao_conciliados = []

    for centro_cod, grupo in por_centro.items():
        debitos     = grupo["deb"]
        creditos    = grupo["cred"]
        cred_usado  = [False] * len(creditos)

        for deb in debitos:
            match_idx = None
            for i, cred in enumerate(creditos):
                if cred_usado[i]:
                    continue
                if abs(deb["debito"] - cred["credito"]) <= tolerancia:
                    match_idx = i
                    break
            if match_idx is not None:
                cred_usado[match_idx] = True
                cred = creditos[match_idx]
                conciliados.append({
                    "centro_cod":       centro_cod,
                    "centro_nome":      deb["centro_nome"] or cred["centro_nome"],
                    "valor":            deb["debito"],
                    "data_debito":      deb["data"],
                    "historico_debito": deb["historico"],
                    "data_credito":     cred["data"],
                    "historico_credito": cred["historico"],
                })
            else:
                nao_conciliados.append({**deb, "tipo": "DÉBITO"})

        for i, cred in enumerate(creditos):
            if not cred_usado[i]:
                nao_conciliados.append({**cred, "tipo": "CRÉDITO"})

    conciliados.sort(key=lambda r: (str(r["centro_cod"])))
    nao_conciliados.sort(key=lambda r: (str(r["centro_cod"]), r["tipo"]))
    return conciliados, nao_conciliados


def exportar_conciliacao_xlsx(conciliados, nao_conciliados, path):
    """Exporta o resultado da conciliação para um .xlsx com 2 abas:
    'Conciliados' e 'Não conciliados'."""
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()

    header_fill = PatternFill("solid", fgColor="313147")
    header_font = Font(color="FFFFFF", bold=True)

    # ── Aba: Conciliados ──
    ws1 = wb.active
    ws1.title = "Conciliados"
    headers1 = ["Cód. CC", "Fornecedor (Centro de Custo)", "Valor (R$)",
                "Data Débito", "Histórico Débito",
                "Data Crédito", "Histórico Crédito"]
    ws1.append(headers1)
    for cell in ws1[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    fill_ok = PatternFill("solid", fgColor="E1F5EC")
    for r in conciliados:
        ws1.append([r["centro_cod"], r["centro_nome"], r["valor"],
                   r["data_debito"], r["historico_debito"],
                   r["data_credito"], r["historico_credito"]])
        for cell in ws1[ws1.max_row]:
            cell.fill = fill_ok
        ws1.cell(row=ws1.max_row, column=3).number_format = "#,##0.00"

    widths1 = [10, 40, 14, 12, 45, 12, 45]
    for i, w in enumerate(widths1, start=1):
        ws1.column_dimensions[get_column_letter(i)].width = w
    ws1.freeze_panes = "A2"

    # ── Aba: Não conciliados ──
    ws2 = wb.create_sheet("Não conciliados")
    headers2 = ["Tipo", "Data", "Cód. CC", "Fornecedor (Centro de Custo)",
                "Valor (R$)", "Histórico"]
    ws2.append(headers2)
    for cell in ws2[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    fill_deb  = PatternFill("solid", fgColor="FDE2E2")
    fill_cred = PatternFill("solid", fgColor="E1F5EC")
    for r in nao_conciliados:
        valor = r["debito"] if r["tipo"] == "DÉBITO" else r["credito"]
        ws2.append([r["tipo"], r["data"], r["centro_cod"], r["centro_nome"],
                   valor, r["historico"]])
        row_fill = fill_deb if r["tipo"] == "DÉBITO" else fill_cred
        for cell in ws2[ws2.max_row]:
            cell.fill = row_fill
        ws2.cell(row=ws2.max_row, column=5).number_format = "#,##0.00"

    widths2 = [10, 12, 10, 40, 14, 55]
    for i, w in enumerate(widths2, start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.freeze_panes = "A2"

    wb.save(path)


# ── leitura do arquivo e CSV (antes dentro da tela Tk) ────────────────────────
def carregar_comparacao(path, tolerancia=TOLERANCIA_PADRAO):
    """Lê as abas Balancete e Financeiro do arquivo e compara (mesma sequência da tela antiga)."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    bal = parse_balancete(wb["Balancete"])
    fin = parse_financeiro(wb["Financeiro"])
    wb2 = openpyxl.load_workbook(path, read_only=True, data_only=True)
    nomes = build_nome_map(wb2["Financeiro"])
    return comparar(bal, fin, nomes, tolerancia)


def conciliar_arquivo(path, tolerancia=TOLERANCIA_PADRAO):
    """Débito × Crédito da 1ª aba do arquivo. Retorna (conciliados, nao_conciliados, total_lancamentos)."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    lancamentos = parse_lancamentos_conciliacao(wb.worksheets[0])
    conciliados, nao_conciliados = conciliar_debito_credito(lancamentos, tolerancia)
    return conciliados, nao_conciliados, len(lancamentos)


def contagem(res):
    return {"total": len(res), **{st: sum(1 for r in res if r["status"] == st) for st in STATUS}}


def exportar_csv(res, path):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=["emp", "cod", "nome", "bal", "fin", "dif", "status"])
        w.writeheader()
        w.writerows(res)
