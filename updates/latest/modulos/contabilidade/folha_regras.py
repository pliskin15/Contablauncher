"""
folha_regras.py — Folha de Pagamento x Contábil, sem interface.

    ler_base             — base exportada (DEBITO, CREDITO, VALOR EVENTO, DESCRICAO, DATA, COD_EVENTO...)
    resumo_conta         — débito, crédito, saldo e lançamentos de UMA conta
    visao_por_conta      — débito, crédito, saldo e quantidade de TODAS as contas
    parse_folha_analitica — Folha Analítica (PDF), só as páginas de TOTAL GERAL quando existirem
    comparar_pdf         — base × PDF por código de evento (todas as contas)
    ler_razao / razao_da_filial — Razão Modelo I (.xlsx/.ods), uma planilha por filial ou o TOTAL
    comparar_tres_vias   — base × PDF × razão da conta informada (crosswalk PemazaWeb, código direto, valor)
    gravar_txt_folha / exportar_excel — exportações

Regras da tela antiga (fopag_v2.py), que passou a importar daqui; usadas também pela tela nova
(ui_qt/folha.py).
"""
from __future__ import annotations

import difflib
import os
import re
import unicodedata

import pandas as pd
import pdfplumber

COL_DEBITO = "DEBITO"
COL_CREDITO = "CREDITO"
COL_VALOR = "VALOR EVENTO"
COL_DESC = "DESCRICAO"
COL_DATA = "DATA"
COL_CODCOLIGADA = "CODCOLIGADA"


# ----------------------------------------------------------------------------
# Exportação para o layout TXT (formato "FOLHA_jun26.txt")
#
# Layout de cada linha (separado por TAB, terminador de linha CRLF, sem
# cabeçalho):
#   1. CODCOLIGADA  - fixo "101" (ou coluna CODCOLIGADA da base, se existir)
#   2. Flag         - fixo "X"
#   3. DEBITO       - conta de débito
#   4. CREDITO      - conta de crédito
#   5. VALOR        - 10 dígitos, zero-padded, sem separador decimal
#                      (os 2 últimos dígitos são os centavos)
#   6. DESCRICAO    - preenchida/cortada para exatamente 100 caracteres
#   7. DATA         - formato DDMMAAAA
# ----------------------------------------------------------------------------
def gerar_linhas_txt_folha(df):
    """
    Recebe o DataFrame já importado (mesmas colunas usadas no restante do
    programa: DEBITO, CREDITO, VALOR EVENTO, DESCRICAO, DATA[, CODCOLIGADA])
    e devolve a lista de linhas (strings) no layout do TXT da folha.
    """
    linhas = []
    tem_codcoligada = COL_CODCOLIGADA in df.columns

    for _, r in df.iterrows():
        codcoligada = str(r[COL_CODCOLIGADA]).strip() if tem_codcoligada and pd.notna(r[COL_CODCOLIGADA]) else "101"

        debito = str(r[COL_DEBITO]).strip()
        credito = str(r[COL_CREDITO]).strip()

        valor = float(r[COL_VALOR]) if pd.notna(r[COL_VALOR]) else 0.0
        valor_centavos = int(round(abs(valor) * 100))
        valor_txt = f"{valor_centavos:010d}"

        descricao = str(r.get(COL_DESC, "")).strip() if pd.notna(r.get(COL_DESC, "")) else ""
        descricao_txt = f"{descricao:<100}"[:100]

        data_txt = ""
        if COL_DATA in df.columns and pd.notna(r[COL_DATA]):
            try:
                data_txt = pd.to_datetime(r[COL_DATA]).strftime("%d%m%Y")
            except Exception:
                data_txt = str(r[COL_DATA])

        linha = "\t".join([codcoligada, "X", debito, credito, valor_txt, descricao_txt, data_txt])
        linhas.append(linha)

    return linhas


# ----------------------------------------------------------------------------
# Parser da "Folha Analítica" (PDF) - relatório de folha com Cod/Descrição/
# N.F./Ref/Valor em DUAS colunas lado a lado por linha.
#
# Usa a posição (x0/x1) de cada palavra na página para separar corretamente
# as colunas, em vez de regex simples no texto corrido (que quebra porque
# a descrição pode conter números, %, barras, pontos, etc.).
# ----------------------------------------------------------------------------
def _clean_pdf_text(t):
    # a fonte do relatório usa um glyph "(cid:3)" para representar espaço
    return t.replace("(cid:3)", " ")


def parse_folha_analitica(path, apenas_total_geral=True):
    """
    Lê um PDF no formato 'FOLHA ANALITICA' (relatório de folha de
    pagamento, com colunas Cod/Descrição/N.F./Ref/Valor duplicadas lado a
    lado) e retorna uma lista de dicts:
        {'cod': '0002', 'descricao': 'SALARIO BASE', 'nf': '48',
         'ref': '1.304,00', 'valor': 123.45, 'is_base': False}

    'is_base' = True indica linhas marcadas com "B" no relatório, que
    representam bases de cálculo (não são lançamentos financeiros reais
    e por padrão são ignoradas na comparação com a base contábil).

    O relatório costuma trazer as páginas de cada Seção E as páginas de
    "TOTAL GERAL" (que repetem os mesmos valores, consolidados). Somar tudo
    contaria cada valor 2x. Por isso, quando o PDF tem páginas de TOTAL GERAL
    só elas são usadas (apenas_total_geral=True); sem elas, usa todas as páginas.
    """
    records = []
    paginas = []   # (é_total_geral, índice_inicial, índice_final) em `records`
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            ini = len(records)
            eh_total = "TOTAL GERAL" in _clean_pdf_text(page.extract_text() or "").upper()
            words = page.extract_words()
            header_tops = sorted(set(round(w["top"], 1) for w in words if w["text"] == "Cod"))
            for htop in header_tops:
                hdr = [w for w in words if abs(w["top"] - htop) < 1]

                def get(label, occ):
                    matches = sorted([w for w in hdr if w["text"] == label], key=lambda w: w["x0"])
                    return matches[occ] if len(matches) > occ else None

                cod1, cod2 = get("Cod", 0), get("Cod", 1)
                desc1, desc2 = get("Descrição", 0), get("Descrição", 1)
                nf1, nf2 = get("N.F.", 0), get("N.F.", 1)
                ref1, ref2 = get("Ref", 0), get("Ref", 1)
                val1, val2 = get("Valor", 0), get("Valor", 1)
                if not all([cod1, cod2, desc1, desc2, nf1, nf2, ref1, ref2, val1, val2]):
                    continue  # não é o cabeçalho esperado (formato diferente)

                def mid(a, b):
                    return (a + b) / 2

                cod1_desc1_mid = mid(cod1["x1"], desc1["x0"])
                desc1_nf1_thresh = nf1["x0"] - 3
                nf1_ref1_mid = mid(nf1["x1"], ref1["x1"])
                ref1_val1_mid = mid(ref1["x1"], val1["x1"])
                val1_flag_mid = mid(val1["x1"], cod2["x0"])
                cod2_thresh = cod2["x0"] - 3
                cod2_desc2_mid = mid(cod2["x1"], desc2["x0"])
                desc2_nf2_thresh = nf2["x0"] - 3
                nf2_ref2_mid = mid(nf2["x1"], ref2["x1"])
                ref2_val2_mid = mid(ref2["x1"], val2["x1"])

                def classify(w):
                    x0, x1 = w["x0"], w["x1"]
                    if x0 < desc1_nf1_thresh:
                        return "cod1" if x0 < cod1_desc1_mid else "desc1"
                    if x1 <= nf1_ref1_mid:
                        return "nf1"
                    if x1 <= ref1_val1_mid:
                        return "ref1"
                    if x1 <= val1_flag_mid:
                        return "valor1"
                    if x0 < cod2_thresh:
                        return "flag"
                    if x0 < desc2_nf2_thresh:
                        return "cod2" if x0 < cod2_desc2_mid else "desc2"
                    if x1 <= nf2_ref2_mid:
                        return "nf2"
                    if x1 <= ref2_val2_mid:
                        return "ref2"
                    return "valor2"

                data_words = [w for w in words if w["top"] > htop + 1]
                rows = {}
                for w in data_words:
                    rows.setdefault(round(w["top"], 1), []).append(w)

                for _, wlist in sorted(rows.items()):
                    wlist.sort(key=lambda w: w["x0"])
                    buckets = {k: [] for k in [
                        "cod1", "desc1", "nf1", "ref1", "valor1", "flag",
                        "cod2", "desc2", "nf2", "ref2", "valor2"
                    ]}
                    for w in wlist:
                        buckets[classify(w)].append(_clean_pdf_text(w["text"]))

                    codv1 = " ".join(buckets["cod1"]).strip()
                    if re.match(r"^\d{3,4}$", codv1):
                        valor_txt = " ".join(buckets["valor1"]).strip()
                        records.append({
                            "cod": codv1.zfill(4),
                            "descricao": " ".join(buckets["desc1"]).strip(),
                            "nf": " ".join(buckets["nf1"]).strip(),
                            "ref": " ".join(buckets["ref1"]).strip(),
                            "valor": _parse_valor_br(valor_txt),
                            "is_base": bool(buckets["flag"]),
                        })
                    codv2 = " ".join(buckets["cod2"]).strip()
                    if re.match(r"^\d{3,4}$", codv2):
                        valor_txt = " ".join(buckets["valor2"]).strip()
                        records.append({
                            "cod": codv2.zfill(4),
                            "descricao": " ".join(buckets["desc2"]).strip(),
                            "nf": " ".join(buckets["nf2"]).strip(),
                            "ref": " ".join(buckets["ref2"]).strip(),
                            "valor": _parse_valor_br(valor_txt),
                            "is_base": False,
                        })
            paginas.append((eh_total, ini, len(records)))

    if apenas_total_geral and any(t for t, _, _ in paginas):
        records = [r for t, a, b in paginas if t for r in records[a:b]]
    return records


def _parse_valor_br(txt):
    """Converte '1.234,56' -> 1234.56. Retorna 0.0 se não conseguir."""
    txt = txt.strip()
    if not txt:
        return 0.0
    try:
        return float(txt.replace(".", "").replace(",", "."))
    except ValueError:
        return 0.0


# ----------------------------------------------------------------------------
# Parser do Razão (Modelo I) - aceita .xlsx e .ods.
#
# O relatório traz, para uma conta específica, uma sequência de lançamentos
# com as colunas DATA / SEQUENCIA / LOTE / VOUCHER / DOC. NRO. / HISTORICO /
# CENTRO DE CUSTO / CONTA PARTIDA / DEBITO / CREDITO. O cabeçalho real não
# está na primeira linha (tem um bloco de identificação da empresa antes),
# por isso localizamos a linha que contém "HISTORICO" para achar o começo
# da tabela. Linhas de subtotal ("SALDO FINAL" por dia/mês) são descartadas.
#
# A "SEQUENCIA" de cada lançamento é o código de evento do lado do razão
# (equivalente, em espírito, ao COD_EVENTO da base e ao Cod da folha em
# PDF) e é o que usamos para expor o de-para na aba "Comparação 3 Vias".
# ----------------------------------------------------------------------------
def listar_sheets_razao(path):
    """
    Retorna a lista de nomes das planilhas (sheets) de um arquivo de Razão.
    Alguns razões vêm com mais de uma sheet no mesmo arquivo, uma por
    filial (ex.: "101 - MATRIZ", "102 - FILIAL SP" etc.).
    """
    ext = os.path.splitext(path)[1].lower()
    engine = "odf" if ext == ".ods" else None
    xls = pd.ExcelFile(path, engine=engine)
    return xls.sheet_names


def _extrair_evento_cod_conta_partida(cp):
    """
    Extrai o código de evento (conta contábil de contrapartida) da coluna
    CONTA PARTIDA do Razão Modelo I.

    O formato da coluna é "filial - conta_cod", por exemplo:
        "31 - 282"   →  "282"
        "1 - 641"    →  "641"
        "28 - 1365"  →  "1365"
    """
    cp = str(cp).strip()
    partes = cp.split(" - ")
    return partes[-1].strip() if len(partes) >= 2 else cp


def carregar_mapeamento_pemazaweb(path):
    """
    Lê a aba 'PemazaWeb' de CONTAS_E_LANCTO_FOLHA_DE_PAGAMENTO.xlsx e
    devolve um dict  { 'codigo_str': 'NOME DA RUBRICA' }  para uso como
    de-para rápido entre o código numérico de evento (coluna DÉBITO ou
    CRÉDITO do PemazaWeb) e o nome da rubrica (coluna CONTAS).

    Exemplo de entrada (PemazaWeb):
        CONTAS              HISTÓRICO           DÉBITO  CRÉDITO
        PROVISÃO DE FÉRIAS  Provisao de Ferias  648     335
        SALARIO BASE        —                   641     333
        IRRF                IRF S/ SALARIOS     1439    284

    Resultado:
        { '648': 'PROVISÃO DE FÉRIAS',
          '335': 'PROVISÃO DE FÉRIAS',   ← crédito do mesmo evento
          '641': 'SALARIO BASE',
          '333': 'SALARIOS A PAGAR',
          '1439': 'IRRF',
          '284': 'IRRF', ... }

    Quando um mesmo código aparece em mais de um evento (ex.: 641 é
    DÉBITO de SALARIO BASE mas também CRÉDITO de FALTA), o primeiro
    mapeamento encontrado prevalece (ordem de leitura da planilha).
    """
    try:
        df = pd.read_excel(path, sheet_name="PemazaWeb")
    except Exception:
        try:
            # aceita qualquer nome de aba, desde que tenha as colunas certas
            xls = pd.ExcelFile(path)
            df = None
            for sh in xls.sheet_names:
                tentativa = pd.read_excel(path, sheet_name=sh)
                cols_upper = [str(c).strip().upper() for c in tentativa.columns]
                if "CONTAS" in cols_upper and ("DÉBITO" in cols_upper or "DEBITO" in cols_upper):
                    tentativa.columns = cols_upper
                    tentativa = tentativa.rename(columns={"DEBITO": "DÉBITO", "CREDITO": "CRÉDITO"})
                    df = tentativa
                    break
            if df is None:
                return {}
        except Exception:
            return {}

    mapa = {}
    for _, row in df.iterrows():
        rubrica = str(row["CONTAS"]).strip() if pd.notna(row.get("CONTAS")) else ""
        if not rubrica or rubrica.lower() == "nan":
            continue
        for col in ["DÉBITO", "CRÉDITO"]:
            if col in row and pd.notna(row[col]):
                try:
                    cod_str = str(int(row[col]))
                except (ValueError, TypeError):
                    continue
                if cod_str not in mapa:
                    mapa[cod_str] = rubrica
    return mapa


def parse_razao(path, sheet_name=0, pemazaweb_path=None):
    """
    Lê um Razão Modelo I (.xlsx ou .ods) e devolve um DataFrame com as
    colunas:
        SEQUENCIA (int)   — sequência interna do lançamento
        HISTORICO (str)   — histórico do lançamento
        DEBITO (float)    — valor no débito (0 se o lançamento é crédito)
        CREDITO (float)   — valor no crédito (0 se o lançamento é débito)
        EVENTO_COD (str)  — código do evento extraído de CONTA PARTIDA
                            (número após "filial - ", ex.: "282", "641")
        RUBRICA (str)     — nome da rubrica via PemazaWeb (vazio se não
                            houver mapeamento ou se pemazaweb_path=None)

    Apenas linhas de lançamento real são mantidas; linhas de saldo/subtotal
    e o cabeçalho são descartados.

    Parâmetros
    ----------
    path           : caminho para o arquivo do Razão
    sheet_name     : planilha a ler (padrão = 0, primeira)
    pemazaweb_path : caminho para o xlsx com a aba PemazaWeb; quando
                     fornecido, popula a coluna RUBRICA via de-para.
    """
    ext = os.path.splitext(path)[1].lower()
    engine = "odf" if ext == ".ods" else None
    raw = pd.read_excel(path, header=None, engine=engine, sheet_name=sheet_name)

    header_row = None
    for i in range(min(10, len(raw))):
        linha = raw.iloc[i].fillna("").astype(str)
        if linha.str.contains("HISTORICO", case=False, na=False).any():
            header_row = i
            break
    if header_row is None:
        raise ValueError(
            "Não encontrei o cabeçalho 'HISTORICO' nas primeiras linhas do "
            "arquivo. Verifique se é um Razão no formato Modelo I."
        )

    df = raw.iloc[header_row + 1:].copy()
    df.columns = [str(c).strip() for c in raw.iloc[header_row]]

    colunas_necessarias = ["SEQUENCIA", "HISTORICO", "DEBITO", "CREDITO", "DATA"]
    faltando = [c for c in colunas_necessarias if c not in df.columns]
    if faltando:
        raise ValueError(f"Colunas não encontradas no razão: {faltando}")

    df = df[df["HISTORICO"].notna()]
    df = df[df["HISTORICO"] != "SALDO FINAL"]
    # mantém só linhas de lançamento real (DATA no formato dd/mm/aaaa)
    df = df[df["DATA"].fillna("").astype(str).str.match(r"^\d{2}/\d{2}/\d{4}$")]

    df["DEBITO"] = pd.to_numeric(df["DEBITO"], errors="coerce").fillna(0.0)
    df["CREDITO"] = pd.to_numeric(df["CREDITO"], errors="coerce").fillna(0.0)
    df["SEQUENCIA"] = pd.to_numeric(df["SEQUENCIA"], errors="coerce")
    df = df.dropna(subset=["SEQUENCIA"]).copy()
    df["SEQUENCIA"] = df["SEQUENCIA"].astype(int)
    df["HISTORICO"] = df["HISTORICO"].astype(str).str.strip()

    # Extrai EVENTO_COD da coluna CONTA PARTIDA ("filial - cod" → "cod")
    if "CONTA PARTIDA" in df.columns:
        df["EVENTO_COD"] = df["CONTA PARTIDA"].apply(_extrair_evento_cod_conta_partida)
    else:
        df["EVENTO_COD"] = ""

    # De-para com PemazaWeb → coluna RUBRICA
    mapa_pema = carregar_mapeamento_pemazaweb(pemazaweb_path) if pemazaweb_path else {}
    df["RUBRICA"] = df["EVENTO_COD"].map(lambda c: mapa_pema.get(str(c), ""))

    cols = ["SEQUENCIA", "HISTORICO", "DEBITO", "CREDITO", "EVENTO_COD", "RUBRICA"]
    return df[cols].reset_index(drop=True)


def _normalizar_texto(s):
    """Maiúsculas, sem acento, sem pontuação, espaços colapsados."""
    if s is None:
        return ""
    s = str(s).upper()
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("ascii")
    s = re.sub(r"[^A-Z0-9 ]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def montar_crosswalk_evento_cod(df_base, mapa_pema):
    """
    Monta o de-para  EVENTO_COD (código de conta partida do Razão, ex. '641')
    -> COD_EVENTO (código de rubrica da Base/PDF, ex. '0002'), usando a
    RUBRICA (nome) como ponte:

        EVENTO_COD --(mapa_pema)--> RUBRICA --(nome bate com DESCRICAO da
        Base)--> COD_EVENTO

    Sem essa ponte, EVENTO_COD e COD_EVENTO são numerações diferentes e
    nunca batem diretamente — é a causa raiz de lançamentos do Razão
    caírem em "SÓ NO RAZÃO" mesmo quando existem na Base/PDF.

    Retorna:
        crosswalk       : { 'evento_cod_str': 'cod4' }
        rubricas_base    : { 'DESCRICAO_NORMALIZADA': 'cod4' }  (para o
                            fallback por similaridade de texto)
    """
    crosswalk = {}
    rubricas_base = {}

    if df_base is None or "COD_EVENTO" not in df_base.columns or "DESCRICAO" not in df_base.columns:
        return crosswalk, rubricas_base

    cod_num = pd.to_numeric(df_base["COD_EVENTO"], errors="coerce")
    tmp = df_base.assign(_cod_num=cod_num).dropna(subset=["_cod_num"])
    # nome de rubrica (DESCRICAO) -> cod4 mais frequente para essa descrição
    rub_to_cod = (
        tmp.groupby("DESCRICAO")["_cod_num"]
        .agg(lambda s: str(int(s.value_counts().idxmax())).zfill(4))
    )
    rub_to_cod_norm = {_normalizar_texto(k): v for k, v in rub_to_cod.items()}
    rubricas_base = rub_to_cod_norm

    for evento_cod, rubrica in mapa_pema.items():
        cod4 = rub_to_cod_norm.get(_normalizar_texto(rubrica))
        if cod4:
            crosswalk[str(evento_cod)] = cod4

    return crosswalk, rubricas_base


def _seq_para_exibicao(valor):
    """
    Converte SEQUENCIA para exibição na tabela. Pode vir como número único
    (ex.: 21875) ou como string agregada de várias sequências, uma por
    filial (ex.: '1.0, 2.0, 3.0'), produzida quando o razão de múltiplas
    filiais é agrupado por EVENTO_COD. Nesse segundo caso, int() direto
    quebra — aqui tratamos os dois formatos sem lançar exceção.
    """
    try:
        return int(valor)
    except (TypeError, ValueError):
        pass
    texto = str(valor).strip()
    partes = [p.strip() for p in texto.split(",") if p.strip()]
    if not partes:
        return texto
    nums = []
    for p in partes:
        try:
            nums.append(str(int(float(p))))
        except ValueError:
            nums.append(p)
    return ", ".join(nums)


def resolver_cod4_por_similaridade(historico, rubricas_base, limiar=0.72):
    """
    Fallback quando o crosswalk via pemazaweb não resolve: tenta achar a
    rubrica da Base cujo nome tem maior similaridade textual com o
    HISTORICO do lançamento do Razão (ex.: 'DESCONTADO ATRASOS N/FUNC...'
    contém 'ATRASO'). Só devolve resultado se a similaridade for boa o
    bastante (limiar), senão devolve None — para não arriscar casamento
    errado silenciosamente.
    """
    alvo = _normalizar_texto(historico)
    if not alvo or not rubricas_base:
        return None
    melhor_cod, melhor_score = None, 0.0
    for nome_norm, cod4 in rubricas_base.items():
        if not nome_norm:
            continue
        score = difflib.SequenceMatcher(None, alvo, nome_norm).ratio()
        # bônus se o nome da rubrica aparece inteiro dentro do histórico
        if nome_norm in alvo:
            score = max(score, 0.9)
        if score > melhor_score:
            melhor_score, melhor_cod = score, cod4
    return melhor_cod if melhor_score >= limiar else None



# ----------------------------------------------------------------------------
# Base exportada
# ----------------------------------------------------------------------------
def ler_base(path):
    """Lê a base e limpa linhas de rodapé/vazias. ValueError se faltar coluna obrigatória."""
    df = pd.read_excel(path, sheet_name=0, header=0)

    # Normaliza nomes de colunas (remove espaços extras)
    df.columns = [str(c).strip() for c in df.columns]

    colunas_necessarias = [COL_DEBITO, COL_CREDITO, COL_VALOR]
    faltando = [c for c in colunas_necessarias if c not in df.columns]
    if faltando:
        raise ValueError(
            f"As colunas obrigatórias não foram encontradas na planilha: {faltando}\n\n"
            f"Colunas encontradas: {list(df.columns)}"
        )

    # Remove linhas de rodapé/vazias (ex.: linha "Filtros aplicados...")
    df = df.dropna(subset=[COL_DEBITO, COL_CREDITO, COL_VALOR]).copy()
    df[COL_DEBITO] = df[COL_DEBITO].astype(str).str.strip()
    df[COL_CREDITO] = df[COL_CREDITO].astype(str).str.strip()
    df[COL_VALOR] = pd.to_numeric(df[COL_VALOR], errors="coerce")
    df = df.dropna(subset=[COL_VALOR])
    return df


def resumo_conta(df, conta):
    """{encontrada, debito, credito, saldo, lancamentos[{data, debito, credito, valor, descricao, cod_evento}]}."""
    deb_mask = df[COL_DEBITO] == conta
    cred_mask = df[COL_CREDITO] == conta
    total_debito = df.loc[deb_mask, COL_VALOR].sum()
    total_credito = df.loc[cred_mask, COL_VALOR].sum()

    sub = df[deb_mask | cred_mask].copy()
    if COL_DATA in sub.columns:
        sub = sub.sort_values(COL_DATA)
    lancamentos = []
    for _, r in sub.iterrows():
        data_fmt = ""
        if COL_DATA in sub.columns and pd.notna(r[COL_DATA]):
            try:
                data_fmt = pd.to_datetime(r[COL_DATA]).strftime("%d/%m/%Y")
            except Exception:
                data_fmt = str(r[COL_DATA])
        lancamentos.append({
            "data": data_fmt,
            "debito": r[COL_DEBITO],
            "credito": r[COL_CREDITO],
            "valor": r[COL_VALOR],
            "descricao": r.get(COL_DESC, ""),
            "cod_evento": r.get("COD_EVENTO", ""),
        })
    return {"encontrada": bool(deb_mask.any() or cred_mask.any()), "debito": total_debito,
            "credito": total_credito, "saldo": total_debito - total_credito, "lancamentos": lancamentos}


def visao_por_conta(df):
    """Uma linha por conta (todas as da base), na ordem das contas."""
    deb_group = df.groupby(COL_DEBITO)[COL_VALOR].agg(["sum", "count"])
    cred_group = df.groupby(COL_CREDITO)[COL_VALOR].agg(["sum", "count"])

    todas_contas = sorted(set(deb_group.index) | set(cred_group.index))
    saida = []
    for conta in todas_contas:
        total_deb = deb_group["sum"].get(conta, 0.0)
        qtd_deb = int(deb_group["count"].get(conta, 0))
        total_cred = cred_group["sum"].get(conta, 0.0)
        qtd_cred = int(cred_group["count"].get(conta, 0))
        saida.append({
            "Conta": conta,
            "Total Débito": total_deb,
            "Total Crédito": total_cred,
            "Saldo (Débito - Crédito)": total_deb - total_cred,
            "Qtd. Lançamentos": qtd_deb + qtd_cred,
        })
    return saida


# ----------------------------------------------------------------------------
# Comparações
# ----------------------------------------------------------------------------
TOLERANCIA = 0.01


class SemCodEvento(ValueError):
    """A base não tem a coluna COD_EVENTO."""


def _pdf_por_codigo(pdf_records):
    # agrega o PDF por código, ignorando linhas de base de cálculo (flag "B")
    pdf_group = {}
    for r in pdf_records:
        if r["is_base"]:
            continue
        cod = r["cod"]
        if cod not in pdf_group:
            pdf_group[cod] = {"valor": 0.0, "descricao": r["descricao"]}
        pdf_group[cod]["valor"] += r["valor"]
    return pdf_group


def comparar_pdf(df, pdf_records):
    """De-para por código de evento — TODAS as contas da base × Cod da folha em PDF."""
    if "COD_EVENTO" not in df.columns:
        raise SemCodEvento("A base importada não possui a coluna 'COD_EVENTO', necessária para "
                           "cruzar com o código de evento (Cod) do PDF.")

    base = df.dropna(subset=["COD_EVENTO"]).copy()
    base["_cod4"] = base["COD_EVENTO"].apply(lambda v: str(int(v)).zfill(4))
    base_group = base.groupby("_cod4").agg(
        valor=(COL_VALOR, "sum"),
        descricao=(COL_DESC, "first"),
        contas_debito=(COL_DEBITO, lambda s: ", ".join(sorted(set(s)))),
        contas_credito=(COL_CREDITO, lambda s: ", ".join(sorted(set(s)))),
    )
    pdf_group = _pdf_por_codigo(pdf_records)
    todos_codigos = sorted(set(base_group.index) | set(pdf_group.keys()))

    resultado = []
    for cod in todos_codigos:
        tem_base = cod in base_group.index
        tem_pdf = cod in pdf_group

        valor_base = float(base_group.loc[cod, "valor"]) if tem_base else None
        valor_pdf = float(pdf_group[cod]["valor"]) if tem_pdf else None
        descricao = (base_group.loc[cod, "descricao"] if tem_base
                     else pdf_group[cod]["descricao"])
        conta_deb = base_group.loc[cod, "contas_debito"] if tem_base else ""
        conta_cred = base_group.loc[cod, "contas_credito"] if tem_base else ""

        if tem_base and tem_pdf:
            diferenca = valor_base - valor_pdf
            status = "OK" if abs(diferenca) <= TOLERANCIA else "DIVERGENTE"
        elif tem_base and not tem_pdf:
            diferenca = valor_base
            status = "SÓ NA BASE (XLSX)"
        else:
            diferenca = -valor_pdf
            status = "SÓ NO PDF"

        resultado.append({
            "Cód. Evento": cod,
            "Descrição": descricao,
            "Conta Débito": conta_deb,
            "Conta Crédito": conta_cred,
            "Valor na Base": valor_base if tem_base else None,
            "Valor no PDF": valor_pdf if tem_pdf else None,
            "Diferença": diferenca,
            "Status": status,
        })
    return resultado


def status_3vias(valor_base, valor_pdf, valor_razao, tolerancia=TOLERANCIA):
    presentes = [v for v in (valor_base, valor_pdf, valor_razao) if v is not None]
    if len(presentes) < 2:
        if valor_base is not None:
            return "SÓ NA BASE"
        if valor_pdf is not None:
            return "SÓ NO PDF"
        return "SÓ NO RAZÃO"
    if max(presentes) - min(presentes) <= tolerancia:
        if len(presentes) == 3:
            return "OK"
        faltando = "RAZÃO" if valor_razao is None else ("PDF" if valor_pdf is None else "BASE")
        return f"OK (SEM {faltando})"
    return "DIVERGENTE"


def _agregar_razao_por_evento(df_raz, col_valor):
    """
    Agrega o razão por EVENTO_COD somando col_valor (um evento presente em N filiais vira uma linha).
    Retorna DataFrame com: EVENTO_COD, col_valor (soma), HISTORICO (primeiro),
    RUBRICA (primeiro não-vazio), SEQUENCIA (lista como string).
    """
    if "EVENTO_COD" not in df_raz.columns:
        # Sem EVENTO_COD não é possível agrupar — retorna pool individual
        sub = df_raz[df_raz[col_valor] > 0].copy()
        sub["used"] = False
        return sub

    sub = df_raz[df_raz[col_valor] > 0].copy()
    if sub.empty:
        return sub

    grp = sub.groupby("EVENTO_COD", sort=False).agg(
        **{
            col_valor: (col_valor, "sum"),
            "HISTORICO": ("HISTORICO", "first"),
            "RUBRICA": ("RUBRICA", lambda s: next((v for v in s if v), "")),
            "SEQUENCIA": ("SEQUENCIA", lambda s: ", ".join(str(v) for v in s)),
        }
    ).reset_index()
    grp["used"] = False
    return grp


def comparar_tres_vias(df, pdf_records, df_razao, conta, pemazaweb_path=None):
    """
    Cruza, para a conta informada:
      - Base: agregada por COD_EVENTO + lado (débito/crédito) em que a conta aparece;
      - PDF: agregado por Cod, ignorando linhas de base de cálculo ("B");
      - Razão: agregado por EVENTO_COD e casado com cada código por (1) crosswalk PemazaWeb/similaridade,
        (2) EVENTO_COD igual ao código, (3) valor + lado.
    Lançamentos do razão sem par aparecem como "SÓ NO RAZÃO".
    """
    if "COD_EVENTO" not in df.columns:
        raise SemCodEvento("A base importada não possui a coluna 'COD_EVENTO', necessária para "
                           "cruzar com o PDF e com o Razão.")
    tolerancia = TOLERANCIA

    # ---- 1) Base: lançamentos da conta alvo, agregados por cod + lado ----
    sub = df[(df[COL_DEBITO] == conta) | (df[COL_CREDITO] == conta)].copy()
    sub = sub.dropna(subset=["COD_EVENTO"])
    sub["_cod4"] = sub["COD_EVENTO"].apply(lambda v: str(int(v)).zfill(4))
    sub["_lado"] = sub.apply(lambda r: "DEBITO" if r[COL_DEBITO] == conta else "CREDITO", axis=1)
    base_group = sub.groupby(["_cod4", "_lado"]).agg(
        valor=(COL_VALOR, "sum"),
        descricao=(COL_DESC, "first"),
    )

    # ---- 2) PDF agregado por cod ----
    pdf_group = _pdf_por_codigo(pdf_records)

    # ---- 3) Razão agregado por EVENTO_COD + lado ----
    raz = df_razao
    deb_pool = _agregar_razao_por_evento(raz, "DEBITO")
    cred_pool = _agregar_razao_por_evento(raz, "CREDITO")
    pools = {"DEBITO": (deb_pool, "DEBITO"), "CREDITO": (cred_pool, "CREDITO")}

    # ---- 3b) Crosswalk EVENTO_COD (razão) -> COD_EVENTO (base/pdf) ----
    mapa_pema = carregar_mapeamento_pemazaweb(pemazaweb_path) if pemazaweb_path else {}
    crosswalk, rubricas_base = montar_crosswalk_evento_cod(df, mapa_pema)

    def _cod4_para_linha_razao(row):
        evt = str(row.get("EVENTO_COD", "")).strip()
        cod4 = crosswalk.get(evt)
        if cod4:
            return cod4
        # fallback: similaridade de texto entre HISTORICO e nomes de rubrica da base
        return resolver_cod4_por_similaridade(row.get("HISTORICO", ""), rubricas_base)

    for pool, _ in pools.values():
        if not pool.empty and "EVENTO_COD" in pool.columns:
            pool["COD4_CROSSWALK"] = pool.apply(_cod4_para_linha_razao, axis=1)
        elif not pool.empty:
            pool["COD4_CROSSWALK"] = None

    cods_base = set(cod for cod, _ in base_group.index)
    todos_cods = sorted(cods_base | set(pdf_group.keys()))

    resultados = []
    for cod in todos_cods:
        lados = set(l for c, l in base_group.index if c == cod) or {"DEBITO", "CREDITO"}
        for lado in lados:
            tem_base = (cod, lado) in base_group.index
            valor_base = float(base_group.loc[(cod, lado), "valor"]) if tem_base else None
            valor_pdf = pdf_group.get(cod, {}).get("valor")
            if not tem_base and valor_pdf is None:
                continue
            if not tem_base and lado not in ("DEBITO", "CREDITO"):
                continue
            descricao = (base_group.loc[(cod, lado), "descricao"] if tem_base
                         else pdf_group.get(cod, {}).get("descricao", ""))

            pool, col = pools[lado]
            historico_razao, seq_razao, valor_razao = None, None, None
            evento_cod_razao, rubrica_razao = None, None
            metodo_match = None

            cod_num = str(int(cod)) if cod.isdigit() else cod

            # Critério 1 (preferencial): crosswalk EVENTO_COD -> COD_EVENTO via rubrica
            if "COD4_CROSSWALK" in pool.columns:
                cand = pool[(~pool["used"]) & (pool["COD4_CROSSWALK"] == cod)]
                if not cand.empty:
                    idx = cand.index[0]
                    pool.loc[idx, "used"] = True
                    historico_razao = pool.loc[idx, "HISTORICO"]
                    seq_razao = str(pool.loc[idx, "SEQUENCIA"])
                    valor_razao = float(pool.loc[idx, col])
                    evento_cod_razao = pool.loc[idx, "EVENTO_COD"]
                    rubrica_razao = pool.loc[idx, "RUBRICA"] if "RUBRICA" in pool.columns else None
                    metodo_match = "crosswalk"

            # Critério 2: EVENTO_COD cru bate direto com o cod
            if valor_razao is None and "EVENTO_COD" in pool.columns:
                cand = pool[(~pool["used"]) & (pool["EVENTO_COD"].astype(str) == cod_num)]
                if not cand.empty:
                    idx = cand.index[0]
                    pool.loc[idx, "used"] = True
                    historico_razao = pool.loc[idx, "HISTORICO"]
                    seq_razao = str(pool.loc[idx, "SEQUENCIA"])   # pode ser "seq1, seq2, ..."
                    valor_razao = float(pool.loc[idx, col])
                    evento_cod_razao = pool.loc[idx, "EVENTO_COD"]
                    rubrica_razao = pool.loc[idx, "RUBRICA"] if "RUBRICA" in pool.columns else None
                    metodo_match = "evento_cod_direto"

            # Fallback: casamento por valor
            if valor_razao is None:
                for alvo in [v for v in (valor_base, valor_pdf) if v is not None]:
                    cand = pool[(~pool["used"]) & (pool[col].round(2) == round(alvo, 2))]
                    if not cand.empty:
                        idx = cand.index[0]
                        pool.loc[idx, "used"] = True
                        historico_razao = pool.loc[idx, "HISTORICO"]
                        seq_razao = str(pool.loc[idx, "SEQUENCIA"])
                        valor_razao = float(pool.loc[idx, col])
                        evento_cod_razao = pool.loc[idx, "EVENTO_COD"] if "EVENTO_COD" in pool.columns else None
                        rubrica_razao = pool.loc[idx, "RUBRICA"] if "RUBRICA" in pool.columns else None
                        metodo_match = "valor"
                        break

            status = status_3vias(valor_base, valor_pdf, valor_razao, tolerancia)
            resultados.append({
                "Cód. Evento": cod,
                "Descrição": descricao,
                "Lado": lado,
                "Valor Base": valor_base,
                "Valor PDF": valor_pdf,
                "Valor Razão": valor_razao,
                "Histórico (Razão)": historico_razao,
                "Cód. Conta Partida": evento_cod_razao,
                "Rubrica PemazaWeb": rubrica_razao,
                "Seq. Razão": seq_razao,
                "Status": status,
                "Método Match": metodo_match,
            })

    # ---- 4) Sobras do razão (lançamentos que não casaram com nada) ----
    for lado, (pool, col) in pools.items():
        for _, r in pool[~pool["used"]].iterrows():
            resultados.append({
                "Cód. Evento": "-",
                "Descrição": r["HISTORICO"],
                "Lado": lado,
                "Valor Base": None,
                "Valor PDF": None,
                "Valor Razão": float(r[col]),
                "Histórico (Razão)": r["HISTORICO"],
                "Cód. Conta Partida": r["EVENTO_COD"] if "EVENTO_COD" in r.index else None,
                "Rubrica PemazaWeb": r["RUBRICA"] if "RUBRICA" in r.index else None,
                "Seq. Razão": _seq_para_exibicao(r["SEQUENCIA"]),
                "Status": "SÓ NO RAZÃO",
                "Método Match": None,
            })
    return resultados


# ----------------------------------------------------------------------------
# Razão por filial
# ----------------------------------------------------------------------------
OPCAO_TOTAL = "TOTAL (todas as filiais)"


def ler_razao(path, pemazaweb_path=None):
    """({filial: DataFrame}, erros) — cada planilha que tem o formato Razão Modelo I vira uma filial."""
    sheets = listar_sheets_razao(path)
    df_por_filial, erros = {}, []
    for sh in sheets:
        try:
            df_sh = parse_razao(path, sheet_name=sh, pemazaweb_path=pemazaweb_path)
        except Exception as e:
            erros.append(f"{sh}: {e}")
            continue
        if not df_sh.empty:
            df_por_filial[str(sh)] = df_sh
    return df_por_filial, erros


def razao_da_filial(df_por_filial, sel):
    """O razão da filial escolhida, ou todas juntas (TOTAL), com a coluna FILIAL. None se não existir."""
    if sel.startswith("TOTAL"):
        partes = []
        for filial, df_f in df_por_filial.items():
            df_c = df_f.copy()
            df_c["FILIAL"] = filial
            partes.append(df_c)
        return pd.concat(partes, ignore_index=True)
    df_f = df_por_filial.get(sel)
    if df_f is None:
        return None
    df_c = df_f.copy()
    df_c["FILIAL"] = sel
    return df_c


# ----------------------------------------------------------------------------
# Exportações
# ----------------------------------------------------------------------------
def gravar_txt_folha(df, path):
    """TXT da folha (ASCII, CRLF). Devolve o número de linhas."""
    linhas = gerar_linhas_txt_folha(df)
    with open(path, "w", encoding="ascii", errors="replace", newline="\r\n") as f:
        f.write("\n".join(linhas))
        if linhas:
            f.write("\n")
    return len(linhas)


def exportar_excel(path, visao, divergencias=None, tres_vias=None):
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        pd.DataFrame(visao).to_excel(writer, sheet_name="Visao_por_Conta", index=False)
        if divergencias:
            pd.DataFrame(divergencias).to_excel(writer, sheet_name="Divergencias_x_PDF", index=False)
        if tres_vias:
            pd.DataFrame(tres_vias).to_excel(writer, sheet_name="Comparacao_3_Vias", index=False)


def fmt(valor):
    try:
        v = float(valor)
    except (TypeError, ValueError):
        return "R$ 0,00"
    sinal = "-" if v < 0 else ""
    v = abs(v)
    return f"{sinal}R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
