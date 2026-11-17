"""
transmit_regras.py — Conversor NF-e: Banco Geral → Modelo ICMS Unificado (sem interface).

    ler_banco        — lê o banco geral (Excel) como texto
    ler_tabela_cnpj  — tabela CNPJ → UF (procura a linha com as colunas CNPJ e UF)
    processar        — monta as colunas do modelo; os campos de ICMS vêm, em cascata, do grupo de CST
                       preenchido na linha (CST_GROUPS); UF Destinatário pela tabela de CNPJ.
                       Correção de 11/11/2026 (pedida pelo usuário): base e valor de ST do grupo de CST
                       passam a ir para "Vlr BC ST" / "Vlr total ICMS ST" (antes se perdiam) e a desoneração
                       ("Vlr ICMS Deson NN" do grupo ou "Vlr ICMS Deson" do banco) deixou de sair sempre vazia
    salvar_xlsx      — grava o modelo
    converter        — tudo acima em sequência (o que o botão Converter faz)

Usado pela tela nova (ui_qt/transmit.py) e pela antiga (transmit.py) — mesmas regras.
"""
import os
import sys

CNPJ_PADRAO = "CNPJ Dest att.xlsx"


def _achar_tabela_cnpj():
    """Procura a tabela CNPJ->UF distribuída com o app (ao lado do .exe,
    dentro do bundle ou na pasta do projeto). Retorna None se não existir."""
    pastas = []
    if getattr(sys, "frozen", False):
        pastas.append(os.path.dirname(sys.executable))
        if hasattr(sys, "_MEIPASS"):
            pastas.append(sys._MEIPASS)
    pastas.append(os.path.dirname(os.path.abspath(__file__)))
    for pasta in pastas:
        caminho = os.path.join(pasta, CNPJ_PADRAO)
        if os.path.isfile(caminho):
            return caminho
    return None

try:
    import pandas as pd
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    import xlsxwriter
except ImportError as _e:
    # NAO tente instalar via pip aqui: em um .exe compilado (PyInstaller),
    # sys.executable e o proprio programa, entao chamar
    # "sys.executable -m pip install ..." acaba executando o proprio app
    # de novo (e por isso parece que ele "volta ao menu"). Se isso disparar,
    # e sinal de que a dependencia nao foi empacotada corretamente no build.
    raise ImportError(
        f"Dependencia ausente no executavel: {_e}. "
        "Reempacote o programa incluindo pandas, openpyxl e xlsxwriter "
        "(ex.: pyinstaller --hidden-import=pandas --hidden-import=openpyxl "
        "--hidden-import=xlsxwriter)."
    ) from _e

# ── mapeamento de grupos CST ──────────────────────────────────────────────────
CST_GROUPS = [
    {"cst": "00", "origem": "Origem ICMS 00", "cst_col": "CST ICMS 00",
     "bc": "Vlr BC ICMS 00", "aliq": "Alíquota ICMS 00", "vlr": "Vlr ICMS 00",
     "bc_st": None, "aliq_st": None, "vlr_st": None},
    {"cst": "02", "origem": "Origem ICMS 02", "cst_col": "CST ICMS 02",
     "bc": "Vlr BC ICMS 02", "aliq": "Alíquota ICMS 02", "vlr": "Vlr ICMS 02",
     "bc_st": None, "aliq_st": None, "vlr_st": None},
    {"cst": "10", "origem": "Origem ICMS 10", "cst_col": "CST ICMS 10",
     "bc": "Vlr BC ICMS 10", "aliq": "Alíquota ICMS 10", "vlr": "Vlr ICMS 10",
     "bc_st": None, "aliq_st": None, "vlr_st": None},
    {"cst": "15", "origem": "Origem ICMS 15", "cst_col": "CST ICMS 15",
     "bc": None, "aliq": None, "vlr": "Vlr ICMS Mono 15",
     "bc_st": None, "aliq_st": None, "vlr_st": None},
    {"cst": "20", "origem": "Origem ICMS 20", "cst_col": "CST ICMS 20",
     "bc": "Vlr BC ICMS 20", "aliq": "Alíquota ICMS 20", "vlr": "Vlr ICMS 20",
     "bc_st": None, "aliq_st": None, "vlr_st": None},
    {"cst": "30", "origem": "Origem ICMS 30", "cst_col": "CST ICMS 30",
     "bc": None, "aliq": None, "vlr": None,
     "bc_st": "Vlr BC ST ICMS 30", "aliq_st": "Alíquota ST ICMS 30", "vlr_st": "Vlr ST ICMS 30"},
    {"cst": "40", "origem": "Origem ICMS 40", "cst_col": "CST ICMS 40",
     "bc": None, "aliq": None, "vlr": None,
     "bc_st": None, "aliq_st": None, "vlr_st": None},
    {"cst": "51", "origem": "Origem ICMS 51", "cst_col": "CST ICMS 51",
     "bc": "Vlr BC ICMS 51", "aliq": "Alíquota ICMS 51", "vlr": "Vlr ICMS 51",
     "bc_st": None, "aliq_st": None, "vlr_st": None},
    {"cst": "53", "origem": "Origem ICMS 53", "cst_col": "CST ICMS 53",
     "bc": None, "aliq": None, "vlr": "Vlr mono op ICMS 53",
     "bc_st": None, "aliq_st": None, "vlr_st": None},
    {"cst": "60", "origem": "Origem ICMS 60", "cst_col": "CST ICMS 60",
     "bc": "Vlr BC ST ret ICMS 60", "aliq": "Alíquota ST ICMS 60", "vlr": None,
     "bc_st": "Vlr BC ST ret ICMS 60", "aliq_st": "Alíquota ST ICMS 60", "vlr_st": "Vlr subst ICMS 60"},
    {"cst": "61", "origem": "Origem ICMS 61", "cst_col": "CST ICMS 61",
     "bc": None, "aliq": None, "vlr": "Vlr mono ret ICMS 61",
     "bc_st": None, "aliq_st": None, "vlr_st": None},
    {"cst": "70", "origem": "Origem ICMS 70", "cst_col": "CST ICMS 70",
     "bc": "Vlr BC ICMS 70", "aliq": "Alíquota ICMS 70", "vlr": "Vlr ICMS 70",
     "bc_st": None, "aliq_st": None, "vlr_st": None},
    {"cst": "90", "origem": "Origem ICMS 90", "cst_col": "CST ICMS 90",
     "bc": "Vlr BC ICMS 90", "aliq": "Alíquota ICMS 90", "vlr": "Vlr ICMS 90",
     "bc_st": None, "aliq_st": None, "vlr_st": None},
]

MODELO_COLS = [
    "Chave NF-e", "Status da Nota", "Nat. Operação", "Série NF", "Num NF",
    "UF Emitente", "CNPJ Emitente","Nome Emitente","UF Destinatário", "CNPJ Dest", "Nome Dest",
    "Data Emissão", "Vlr Unit Trib", "Item Nº", "Código Prod", "Descrição Prod",
    "NCM", "CEST", "CNPJ Fabr. Prod.", "EX TIPI", "CFOP", "Unid Comercial",
    "Qtd Comercial", "Vlr Unit Com", "Vlr Total Item", "Unid Trib", "Qtd Trib",
    "Vlr Frete", "Vlr Seguro", "Vlr Desc", "Vlr Outros", "Vlr Tributos",
    "Origem ICMS", "CST ICMS", "Vlr BC ICMS", "Alíquota ICMS", "Vlr ICMS",
    "Vlr BC ST", "Alíquota ST ICMS", "Vlr total ICMS ST","Vlr IPI", "Vlr ICMS Deson", "Valor IPITrib",
]


def get_val(row, col):
    if col is None:
        return None
    v = row.get(col)
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    return v


def processar(df, log_fn, cnpj_map=None):
    cols = set(df.columns)
    active_groups = [g for g in CST_GROUPS if g["cst_col"] in cols]
    csts_found = [g["cst"] for g in active_groups]
    log_fn(f"Grupos CST detectados: {', '.join(csts_found)}")

    CAMPOS_ESPECIAIS = {
        "UF Destinatário",
        "Origem ICMS", "CST ICMS", "Vlr BC ICMS", "Alíquota ICMS", "Vlr ICMS",
        "Vlr BC ST", "Alíquota ST ICMS", "Vlr total ICMS ST", "Vlr ICMS Deson",
    }

    # campos diretos — copia vetorialmente
    df_out = pd.DataFrame(index=df.index)
    for c in MODELO_COLS:
        if c not in CAMPOS_ESPECIAIS:
            df_out[c] = df[c] if c in cols else None

    # UF Destinatário — lookup vetorizado
    if cnpj_map and "CNPJ Dest" in cols:
        serie = df["CNPJ Dest"].astype(str).str.strip().str.replace(r'\D', '', regex=True)
        df_out["UF Destinatário"] = serie.map(cnpj_map)
        sem_uf = serie[df_out["UF Destinatário"].isna() & serie.notna() & (serie != "None")].unique()
        if len(sem_uf):
            amostra = ", ".join(sorted(sem_uf)[:5])
            sufixo = "..." if len(sem_uf) > 5 else ""
            log_fn(f"⚠ {len(sem_uf)} CNPJ(s) sem UF: {amostra}{sufixo}")
    else:
        df_out["UF Destinatário"] = None

    # campos ICMS por CST — combina em cascata vetorialmente
    def build_icms_col(field):
        result = pd.Series(None, index=df.index, dtype=object)
        for g in active_groups:
            # desoneração: coluna do próprio grupo ("Vlr ICMS Deson 20", "... 40" etc.), se o banco tiver
            src = f"Vlr ICMS Deson {g['cst']}" if field == "deson" else g.get(field)
            if not src or src not in cols:
                continue
            mask = df[g["cst_col"]].notna() & (df[g["cst_col"]].astype(str).str.strip() != "")
            result = result.where(~mask, df[src])
        return result

    def com_reserva(serie, coluna_banco):
        """Valor do grupo de CST; onde a linha não tem, o da coluna de mesmo nome do banco (se existir)."""
        if coluna_banco not in cols:
            return serie
        vazio = serie.isna() | (serie.astype(str).str.strip() == "")
        return serie.where(~vazio, df[coluna_banco])

    df_out["Origem ICMS"]       = build_icms_col("origem")
    df_out["CST ICMS"]          = build_icms_col("cst_col")
    df_out["Vlr BC ICMS"]       = build_icms_col("bc")
    df_out["Alíquota ICMS"]     = build_icms_col("aliq")
    df_out["Vlr ICMS"]          = build_icms_col("vlr")
    # ST: nomes do modelo (antes o valor calculado ia para colunas que não existem no modelo e se perdia)
    df_out["Vlr BC ST"]         = com_reserva(build_icms_col("bc_st"), "Vlr BC ST")
    df_out["Alíquota ST ICMS"]  = build_icms_col("aliq_st")
    df_out["Vlr total ICMS ST"] = com_reserva(build_icms_col("vlr_st"), "Vlr total ICMS ST")
    # desoneração: antes sempre vazia (nenhum grupo dizia de onde vinha); agora grupo de CST ou coluna do banco
    df_out["Vlr ICMS Deson"]    = com_reserva(build_icms_col("deson"), "Vlr ICMS Deson")

    df_out = df_out[MODELO_COLS]
    log_fn(f"Linhas processadas: {len(df_out):,}")
    return df_out, csts_found


def salvar_xlsx(df_out, caminho, log_fn):
    COR_HEADER   = "#1F5FA6"
    COR_ICMS_HDR = "#2E7D32"
    COR_LINHA_A  = "#EEF3FB"
    COR_LINHA_B  = "#FFFFFF"

    icms_start = MODELO_COLS.index("Origem ICMS")  # 0-based

    wb = xlsxwriter.Workbook(caminho, {"constant_memory": True, "nan_inf_to_errors": True})
    ws = wb.add_worksheet("Modelo")

    # formatos
    hdr_base = {"bold": True, "font_color": "#FFFFFF", "font_name": "Arial",
                "font_size": 9, "align": "center", "valign": "vcenter",
                "text_wrap": True, "border": 1, "border_color": "#BDBDBD"}
    fmt_hdr_azul  = wb.add_format({**hdr_base, "bg_color": COR_HEADER})
    fmt_hdr_verde = wb.add_format({**hdr_base, "bg_color": COR_ICMS_HDR})

    cell_base = {"font_name": "Arial", "font_size": 9,
                 "border": 1, "border_color": "#BDBDBD", "valign": "vcenter"}
    fmt_a = wb.add_format({**cell_base, "bg_color": COR_LINHA_A})
    fmt_b = wb.add_format({**cell_base, "bg_color": COR_LINHA_B})

    # cabeçalho
    for ci, col_name in enumerate(MODELO_COLS):
        fmt = fmt_hdr_verde if ci >= icms_start else fmt_hdr_azul
        ws.write(0, ci, col_name, fmt)
        ws.set_column(ci, ci, min(max(len(col_name), 10) + 2, 30))

    ws.freeze_panes(1, 0)
    ws.autofilter(0, 0, 0, len(MODELO_COLS) - 1)

    # dados
    for ri, row in enumerate(df_out.itertuples(index=False), start=1):
        fmt = fmt_a if ri % 2 == 0 else fmt_b
        for ci, val in enumerate(row):
            if val is None or (isinstance(val, float) and (pd.isna(val) or val != val)):
                val = ""
            ws.write(ri, ci, val, fmt)

    wb.close()
    log_fn(f"Arquivo salvo: {os.path.basename(caminho)}")


def ler_banco(caminho, log_fn=lambda m: None):
    """Banco geral como texto; calamine (rápido) quando disponível, senão openpyxl."""
    try:
        import python_calamine  # noqa: F401
        engine = "calamine"
    except ImportError:
        engine = "openpyxl"
    df = pd.read_excel(caminho, dtype=str, engine=engine)
    df.columns = [str(c).strip() for c in df.columns]
    log_fn(f"Linhas: {len(df):,}   Colunas: {len(df.columns)}  (engine: {engine})")
    return df, engine


def ler_tabela_cnpj(caminho, log_fn=lambda m: None):
    """{cnpj só dígitos: UF}. None se a tabela não tiver as colunas CNPJ e UF."""
    df_cnpj = pd.read_excel(caminho, dtype=str, header=None)
    header_row = None
    for i, row in df_cnpj.iterrows():
        vals = [str(v).strip().upper() for v in row if pd.notna(v)]
        if "CNPJ" in vals and "UF" in vals:
            header_row = i
            break
    if header_row is None:
        log_fn("⚠ Tabela CNPJ não contém colunas 'CNPJ' e 'UF' — UF Destinatário ficará vazio")
        return None
    df_cnpj.columns = [str(v).strip() if pd.notna(v) else f"_col{i}" for i, v in enumerate(df_cnpj.iloc[header_row])]
    df_cnpj = df_cnpj.iloc[header_row + 1:].reset_index(drop=True)
    col_cnpj = next((c for c in df_cnpj.columns if c.upper() == "CNPJ"), None)
    col_uf = next((c for c in df_cnpj.columns if c.upper() == "UF"), None)
    df_cnpj = df_cnpj.dropna(subset=[col_cnpj, col_uf])
    cnpj_limpo = df_cnpj[col_cnpj].str.strip().str.replace(r'\D', '', regex=True)
    cnpj_map = dict(zip(cnpj_limpo, df_cnpj[col_uf].str.strip()))
    log_fn(f"Tabela CNPJ carregada: {len(cnpj_map):,} registros")
    return cnpj_map


def cnpjs_sem_uf(df, cnpj_map):
    """Os mesmos CNPJs que processar() aponta no aviso de 'sem UF'."""
    if not cnpj_map or "CNPJ Dest" not in df.columns:
        return []
    serie = df["CNPJ Dest"].astype(str).str.strip().str.replace(r'\D', '', regex=True)
    uf = serie.map(cnpj_map)
    return sorted(serie[uf.isna() & serie.notna() & (serie != "None")].unique())


def converter(entrada, saida, tabela_cnpj=None, log_fn=lambda m: None):
    """Lê, converte e grava. Retorna um resumo para a tela."""
    log_fn(f"Lendo: {os.path.basename(entrada)}")
    df, engine = ler_banco(entrada, log_fn)
    cnpj_map = None
    if tabela_cnpj:
        log_fn(f"Carregando tabela CNPJ: {os.path.basename(tabela_cnpj)}")
        cnpj_map = ler_tabela_cnpj(tabela_cnpj, log_fn)
    df_out, csts = processar(df, log_fn, cnpj_map)
    log_fn("Gravando xlsx...")
    salvar_xlsx(df_out, saida, log_fn)
    return {"linhas": len(df), "colunas": len(df.columns), "csts": csts, "engine": engine,
            "sem_uf": cnpjs_sem_uf(df, cnpj_map), "com_tabela": cnpj_map is not None,
            "previa": df_out.head(200), "saida": saida}


def saida_sugerida(entrada):
    return os.path.splitext(entrada)[0] + "_modelo.xlsx"
