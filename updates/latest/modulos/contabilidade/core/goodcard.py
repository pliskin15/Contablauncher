"""
core/goodcard.py — regras da conciliação Vendas GOODCARD × Razão (sem interface).

Leitura das bases (Vendas Goodcard, Razão modelo I da conta Goodcard e, opcional, Razão da 2157),
conciliação por filial, exportação para Excel, ajuste manual e o resumo por loja. Usado pela tela
nova em PyQt6 (ui_qt/goodcard.py) e pela antiga em Tkinter (core/lojas.py) — mesmas regras.
"""

import json
import os
import re
import unicodedata
from collections import defaultdict

# ── Persistência local (apenas conciliações) ──────────────────────────────── #
_DATA_FILE = os.path.join(os.path.dirname(__file__), "lojas_data.json")


def _load_data() -> dict:
    """Carrega dados salvos em disco (apenas conciliações)."""
    if os.path.exists(_DATA_FILE):
        try:
            with open(_DATA_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {"conciliacoes": {}}


def _save_data(data: dict):
    """Persiste dados em disco (apenas conciliações)."""
    with open(_DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


# ── Supabase: busca lojas ──────────────────────────────────────────────────── #
def _fetch_lojas_supabase() -> list:
    """
    Retorna lista de dicts com as chaves: loja, cnpj, regional.
    Ex: [{"loja": "Loja Centro", "cnpj": "00.000.000/0001-00", "regional": "AM"}, ...]
    Levanta a exceção do Supabase em caso de erro (quem chama avisa o usuário).
    """
    from core.supabase_config import supabase
    resp = supabase.table("lojas").select("loja, cnpj, regional").execute()
    return resp.data or []


# ── Utilitários ────────────────────────────────────────────────────────────── #
def _parse_value(v) -> float:
    """Converte string monetária → float."""
    try:
        s = str(v).strip().replace("R$", "").replace(" ", "")
        if "," in s:
            s = s.replace(".", "").replace(",", ".")
        f = float(s)
        return 0.0 if f != f else f          # NaN → 0
    except Exception:
        return 0.0



# ══════════════════════════════════════════════════════════════════════════════
#   LEITURA DAS BASES  (Vendas Goodcard  ×  Razão modelo I da conta Goodcard)
# ══════════════════════════════════════════════════════════════════════════════
TOL_VALOR   = 0.015   # tolerância (R$) ao comparar valores
JANELA_DIAS = 7       # janela de datas ao casar por valor (quando não há NF)

_STATUS_TXT = {
    "verde":    "✔ OK",
    "amarelo":  "⚠ Atenção",
    "vermelho": "✖ Não encontrado",
    "cinza":    "— Fora do período",
    "roxo":     "↪ Lançada na 2157",
}


def _norm(s) -> str:
    """Maiúsculas, sem acento, espaços colapsados (para comparar cabeçalhos)."""
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s).strip().upper()


def _find_col(df, *candidates, exact=False):
    """Localiza coluna por nome normalizado (exato; se exact=False, também 'contém')."""
    cols = {_norm(c): c for c in df.columns}
    for cand in candidates:
        n = _norm(cand)
        if n in cols:
            return cols[n]
    if not exact:
        for cand in candidates:
            n = _norm(cand)
            for k, c in cols.items():
                if n in k:
                    return c
    return None


def _clean_doc(v) -> str:
    s = str(v).strip()
    if s.lower() in ("", "nan", "none", "nat"):
        return ""
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".")[0]
    return s


def _brl(v) -> str:
    """1234.5 → '1.234,50'."""
    try:
        return f"{float(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return str(v)


def _engine(path: str) -> str:
    return "xlrd" if path.lower().endswith(".xls") else "openpyxl"


def _meta_valores(raw, label: str, n: int = 1) -> list:
    """Acha `label` numa célula e devolve as n próximas células preenchidas da linha."""
    for i in range(len(raw)):
        vals = raw.iloc[i].tolist()
        for j, c in enumerate(vals):
            if _norm(c) == label:
                resto = [str(x).strip() for x in vals[j + 1:]
                         if str(x).strip().lower() not in ("", "nan", "none")]
                return resto[:n]
    return []


def _ler_razao(path: str):
    """
    Lê o Razão Modelo I (.xls/.xlsx) — cabeçalho detectado automaticamente
    (linha em que a 1ª coluna é 'DATA' e existe 'CONTA PARTIDA').

    Retorna (df, meta):
      df   — linhas de lançamento + coluna auxiliar `_filial`
      meta — {filial: {"ini": Timestamp, "fim": Timestamp, "conta": str}}
    """
    import pandas as pd
    xl = pd.ExcelFile(path, engine=_engine(path))
    frames, meta = [], {}
    for sh in xl.sheet_names:
        raw = xl.parse(sh, header=None, dtype=str)
        hdr = next((i for i in range(min(len(raw), 30))
                    if _norm(raw.iat[i, 0]) == "DATA"
                    and any(_norm(x) == "CONTA PARTIDA" for x in raw.iloc[i].tolist())),
                   None)
        if hdr is None:
            continue
        top = raw.iloc[:hdr]

        fil = _meta_valores(top, "FILIAL")
        m = re.search(r"\d+", fil[0]) if fil else None
        if not m:
            m = re.search(r"\d+", sh)
        filial = m.group(0) if m else sh

        per = _meta_valores(top, "PERIODO")
        datas = re.findall(r"\d{2}/\d{2}/\d{4}", per[0]) if per else []
        ini = pd.to_datetime(datas[0], format="%d/%m/%Y") if len(datas) >= 2 else None
        fim = pd.to_datetime(datas[1], format="%d/%m/%Y") if len(datas) >= 2 else None
        conta = " · ".join(_meta_valores(top, "CONTA", 2))

        d = raw.iloc[hdr + 1:].copy()
        d.columns = [str(c).strip() for c in raw.iloc[hdr]]
        d = d[d["DATA"].fillna("").str.match(r"^\d{2}/\d{2}/\d{4}")].copy()
        d["_filial"] = filial
        frames.append(d)
        meta[filial] = {"ini": ini, "fim": fim, "conta": conta}

    if not frames:
        raise ValueError("Não encontrei o cabeçalho do Razão (colunas DATA … CONTA PARTIDA) "
                         "em nenhuma aba do arquivo.")
    return pd.concat(frames, ignore_index=True), meta


def _resumo_razao(df, meta) -> str:
    partes = []
    for fil, m in meta.items():
        per = (f"{m['ini']:%d/%m/%Y}–{m['fim']:%d/%m/%Y}" if m.get("ini") is not None else "período ?")
        partes.append(f"Filial {fil} · {per}")
    return f"{len(df)} lançamentos · " + " | ".join(partes)


def _parse_dt(x: str, us: bool):
    """Interpreta a data/hora de uma venda."""
    import pandas as pd
    x = x.strip()
    if not x:
        return pd.NaT
    if re.match(r"^\d{4}-\d{2}-\d{2}", x):
        d = pd.to_datetime(x[:19], errors="coerce")
        if pd.isna(d):
            return pd.NaT
        # Excel (pt-BR) leu 'MM/DD/AAAA' como 'DD/MM/AAAA' e inverteu dia e mês
        if us and d.day <= 12:
            d = d.replace(month=d.day, day=d.month)
        return d
    fmts = (["%m/%d/%Y %H:%M", "%m/%d/%Y"] if us else ["%d/%m/%Y %H:%M", "%d/%m/%Y"])
    for f in fmts:
        d = pd.to_datetime(x, format=f, errors="coerce")
        if not pd.isna(d):
            return d
    return pd.NaT


def _datas_vendas(serie):
    """
    Normaliza a coluna 'Data / Hora' da base de Vendas.
    A base mistura texto 'MM/DD/AAAA hh:mm' (dia > 12) com datas reais que o Excel
    gerou invertendo dia/mês (dia ≤ 12). Só inverte de volta quando há texto
    inequivocamente em formato americano e nenhum em formato brasileiro.
    """
    s = serie.fillna("").astype(str).str.strip()
    us_n = br_n = 0
    for x in s:
        m = re.match(r"^(\d{1,2})/(\d{1,2})/\d{4}", x)
        if m:
            if int(m.group(2)) > 12:
                us_n += 1
            if int(m.group(1)) > 12:
                br_n += 1
    us = us_n > 0 and br_n == 0
    return [_parse_dt(x, us) for x in s]


def _ler_vendas(path: str):
    """
    Lê a base de Vendas Goodcard (todas as abas 'Filial NN').
    Cabeçalho detectado pela linha cuja 1ª coluna é 'Estabelecimento'.
    Adiciona colunas auxiliares: `_filial`, `_data` (Timestamp).
    """
    import pandas as pd
    xl = pd.ExcelFile(path, engine=_engine(path))
    frames = []
    for sh in xl.sheet_names:
        raw = xl.parse(sh, header=None, dtype=str)
        hdr = next((i for i in range(min(len(raw), 30))
                    if _norm(raw.iat[i, 0]) == "ESTABELECIMENTO"), None)
        if hdr is None:
            continue
        d = raw.iloc[hdr + 1:].copy()
        d.columns = [str(c).strip() for c in raw.iloc[hdr]]
        c_cod = _find_col(d, "Cód. de Venda", exact=True)
        if c_cod is None:
            continue
        d = d[d[c_cod].fillna("").str.strip().str.fullmatch(r"\d+")].copy()
        m = re.search(r"\d+", sh)
        d["_filial"] = m.group(0) if m else sh
        frames.append(d)

    if not frames:
        raise ValueError("Não encontrei o cabeçalho da base de Vendas "
                         "(linha com 'Estabelecimento') em nenhuma aba.")
    df = pd.concat(frames, ignore_index=True)
    c_dat = _find_col(df, "Data / Hora", "Data")
    if c_dat is None:
        raise ValueError("Base de Vendas sem a coluna 'Data / Hora'.")
    df["_data"] = _datas_vendas(df[c_dat])
    return df


def _resumo_vendas(df) -> str:
    cont = df["_filial"].value_counts().sort_index()
    return f"{len(df)} vendas · " + ", ".join(f"Filial {f} ({n})" for f, n in cont.items())


# ══════════════════════════════════════════════════════════════════════════════
#   CONCILIAÇÃO
# ══════════════════════════════════════════════════════════════════════════════
def _conciliar_filial(sales: list, debs: list, creds: list, ini, fim) -> None:
    """
    Preenche s["tag"], s["lines"], s["obs"], s["crit"] em cada venda.

      1) Período   — venda fora do período do razão → 'cinza'
      2) Por NF    — Nota Fiscal (Peça/Serviço) da venda = DOC. NRO. do razão;
                     soma das vendas da NF = soma dos débitos da NF → 'verde',
                     senão → 'amarelo'
      3) Valor+Data— sem NF casada: débito de valor igual, dentro de ±JANELA_DIAS,
                     1 lançamento para 1 venda (mais próximo primeiro) → 'amarelo'
      4) Resto     — 'vermelho'
      5) Devolução — venda casada cuja NF tem crédito (DEV.) no razão → 'amarelo'
    """
    import pandas as pd

    deb_by_doc = defaultdict(list)
    for l in debs:
        if l["doc"]:
            deb_by_doc[l["doc"]].append(l)
    cred_by_nf = defaultdict(list)
    for c in creds:
        if c["nf"]:
            cred_by_nf[c["nf"]].append(c)

    for s in sales:
        s.update(tag=None, lines=[], obs="", crit="—")

    # 1) período
    if ini is not None and fim is not None:
        for s in sales:
            if pd.isna(s["data"]):
                continue
            d0 = s["data"].normalize()
            if d0 < ini or d0 > fim:
                s["tag"] = "cinza"
                s["obs"] = (f"Venda de {s['data']:%d/%m/%Y} fora do período do razão "
                            f"({ini:%d/%m/%Y} a {fim:%d/%m/%Y})")

    # 2) por NF
    grupos = defaultdict(list)
    for s in sales:
        if s["tag"]:
            continue
        chave = next((n for n in s["nfs"] if n in deb_by_doc), None)
        if chave:
            grupos[chave].append(s)
    for chave, gs in grupos.items():
        linhas = deb_by_doc[chave]
        for l in linhas:
            l["used"] = True
        tot_l = round(sum(l["valor"] for l in linhas), 2)
        tot_s = round(sum(s["valor"] for s in gs), 2)
        ok = abs(tot_l - tot_s) < TOL_VALOR
        for s in gs:
            s["lines"], s["crit"] = linhas, "NF"
            if ok:
                s["tag"] = "verde"
                s["obs"] = f"NF {chave} — {len(linhas)} lançamento(s) no razão"
            else:
                s["tag"] = "amarelo"
                s["obs"] = f"NF {chave}: vendas R$ {_brl(tot_s)} × razão R$ {_brl(tot_l)}"

    # 3) valor + data (1 × 1)
    pend = [s for s in sales if not s["tag"]]
    idx = defaultdict(list)
    for l in debs:
        if not l["used"]:
            idx[f"{l['valor']:.2f}"].append(l)
    pares = []
    for si, s in enumerate(pend):
        if pd.isna(s["data"]):
            continue
        for l in idx.get(f"{s['valor']:.2f}", []):
            if pd.isna(l["data"]):
                continue
            dd = abs((l["data"] - s["data"].normalize()).days)
            if dd <= JANELA_DIAS:
                pares.append((dd, si, l["i"], l))
    pares.sort(key=lambda p: (p[0], p[1], p[2]))
    for dd, si, _, l in pares:
        s = pend[si]
        if s["tag"] or l["used"]:
            continue
        l["used"] = True
        s["tag"], s["lines"], s["crit"] = "amarelo", [l], "Valor+Data"
        nf_txt = f"NF {s['nfs'][0]} não está no razão; " if s["nfs"] else "Sem NF; "
        s["obs"] = f"{nf_txt}casado por valor e data (Δ {dd} dia(s))"

    # 4) não encontrado
    for s in pend:
        if s["tag"]:
            continue
        s["tag"] = "vermelho"
        mesmos = [l for l in debs if abs(l["valor"] - s["valor"]) < TOL_VALOR
                  and not pd.isna(l["data"])]
        if mesmos and not pd.isna(s["data"]):
            l = min(mesmos, key=lambda l: abs((l["data"] - s["data"].normalize()).days))
            usado = " (já usado em outra venda)" if l["used"] else ""
            s["obs"] = (f"Valor igual no razão em {l['data']:%d/%m/%Y}, "
                        f"fora da janela de {JANELA_DIAS} dias{usado}")
        else:
            s["obs"] = "Nenhum débito de mesmo valor no razão"

    # 5) devolução
    for s in sales:
        if s["tag"] in ("verde", "amarelo") and s["lines"]:
            docs = {l["doc"] for l in s["lines"]}
            cs = [c for d in docs for c in cred_by_nf.get(d, [])]
            if cs:
                tot = round(sum(c["valor"] for c in cs), 2)
                tipo = "total" if any("TOTAL" in c["hist"].upper() for c in cs) else "parcial"
                s["tag"] = "amarelo"
                s["obs"] = (s["obs"] + " | " if s["obs"] else "") + \
                           f"Devolução {tipo} no razão: R$ {_brl(tot)}"
                s["devol"] = [c["raw"] for c in cs]


def _colunas_razao(df_c) -> dict:
    need = {k: _find_col(df_c, k, exact=True)
            for k in ("DATA", "DOC. NRO.", "CONTA PARTIDA", "DEBITO", "CREDITO")}
    faltam = [k for k, v in need.items() if v is None]
    if faltam:
        raise ValueError(f"Razão: coluna(s) não encontrada(s): {', '.join(faltam)}.\n\n"
                         f"Colunas: {list(df_c.columns)}")
    return need


def _extrair_lancamentos(sub_c, need, c_hist):
    """Separa as linhas do razão em débitos e créditos."""
    import pandas as pd
    debs, creds = [], []
    for i, (_, r) in enumerate(sub_c.iterrows()):
        d   = pd.to_datetime(str(r[need["DATA"]]).strip(), format="%d/%m/%Y", errors="coerce")
        deb = _parse_value(r[need["DEBITO"]])
        cre = _parse_value(r[need["CREDITO"]])
        raw = {str(k): ("" if str(v) in ("nan", "None") else str(v))
               for k, v in r.items() if not str(k).startswith("_")}
        hist = raw.get(c_hist, "") if c_hist else ""
        if deb > 0:
            debs.append(dict(i=i, data=d, valor=deb, used=False, raw=raw,
                             doc=_clean_doc(r[need["DOC. NRO."]]),
                             partida=raw.get(need["CONTA PARTIDA"], "")))
        if cre > 0:
            mnf = re.search(r"NF\.?\s*NR\.?\s*(\d+)", hist.upper())
            creds.append(dict(data=d, valor=cre, hist=hist, raw=raw,
                              nf=mnf.group(1) if mnf else ""))
    return debs, creds


def conciliar_bases(df_v, df_c, meta_c: dict, df_c2=None):
    """
    Concilia a base de Vendas Goodcard com o Razão (conta Goodcard: venda = débito,
    devolução = crédito em conta de partida de devolução).

    df_c2 (opcional) — Razão da conta 2157 (outra conta de cartão). As vendas que
    não forem encontradas no razão principal são procuradas nela; se casarem,
    ficam 'roxo' (venda lançada na conta errada).
    Retorna (rows, aviso). Levanta ValueError se faltar coluna.
    """
    import pandas as pd

    # ── colunas das Vendas ──
    c_val = _find_col(df_v, "Valor Bruto", exact=True)
    if c_val is None:
        raise ValueError("Base de Vendas: coluna 'Valor Bruto' não encontrada.\n\n"
                         f"Colunas: {list(df_v.columns)}")
    c_os  = _find_col(df_v, "Ordem de Servico", exact=True)
    c_pl  = _find_col(df_v, "Placa", exact=True)
    c_cli = _find_col(df_v, "Cliente", exact=True)
    c_cod = _find_col(df_v, "Cód. de Venda", exact=True)
    c_nfs = [c for c in (_find_col(df_v, "Nota Fiscal Peça", exact=True),
                         _find_col(df_v, "Nota Fiscal Serviço", exact=True),
                         _find_col(df_v, "Nota Fiscal", exact=True)) if c]

    # ── colunas do Razão ──
    need = _colunas_razao(df_c)
    c_hist = _find_col(df_c, "HISTORICO", exact=True)
    need2 = _colunas_razao(df_c2) if df_c2 is not None else None
    c_hist2 = _find_col(df_c2, "HISTORICO", exact=True) if df_c2 is not None else None

    if not meta_c:
        meta_c = {f: {"ini": None, "fim": None} for f in df_c["_filial"].unique()}

    rows, avisos = [], []
    for fil, m in meta_c.items():
        sub_v = df_v[df_v["_filial"] == fil]
        sub_c = df_c[df_c["_filial"] == fil]
        if sub_v.empty:
            avisos.append(f"Filial {fil} do razão não existe na base de Vendas")
            continue

        sales = []
        for _, r in sub_v.iterrows():
            valor = _parse_value(r[c_val])
            if valor <= 0:
                continue
            nfs = [n for n in (_clean_doc(r[c]) for c in c_nfs) if n]
            os_ = _clean_doc(r[c_os]) if c_os else ""
            sales.append(dict(
                data=r["_data"], valor=valor, nfs=nfs,
                doc=nfs[0] if nfs else (f"OS {os_}" if os_ else "—"),
                ordem=os_,
                placa=_clean_doc(r[c_pl]) if c_pl else "",
                cliente=_clean_doc(r[c_cli]) if c_cli else "",
                cod=_clean_doc(r[c_cod]) if c_cod else "",
            ))

        debs, creds = _extrair_lancamentos(sub_c, need, c_hist)

        _conciliar_filial(sales, debs, creds, m.get("ini"), m.get("fim"))

        # 2ª passada: vendas não encontradas → procura no razão da 2157
        if df_c2 is not None:
            sub_c2 = df_c2[df_c2["_filial"] == fil]
            reds = [x for x in sales if x["tag"] == "vermelho"]
            if reds and not sub_c2.empty:
                debs2, _ = _extrair_lancamentos(sub_c2, need2, c_hist2)
                obs0 = {id(x): x["obs"] for x in reds}
                _conciliar_filial(reds, debs2, [], None, None)
                for x in reds:
                    if x["tag"] in ("verde", "amarelo"):
                        x["tag"] = "roxo"
                        x["crit"] = "2157 · " + x["crit"]
                        x["obs"] = ("Encontrada na conta 2157 (possível lançamento na conta "
                                    "errada) — " + x["obs"])
                        x["conta2"] = True
                    else:
                        x["tag"], x["obs"] = "vermelho", obs0[id(x)]

        def _ordem(s):
            return (pd.isna(s["data"]), s["data"] if not pd.isna(s["data"]) else pd.Timestamp(0), s["doc"])

        for s in sorted(sales, key=_ordem):
            linhas = [l["raw"] for l in s["lines"]] + s.get("devol", [])
            partidas = sorted({l["partida"] for l in s["lines"] if l["partida"]})
            if s.get("conta2"):
                partidas = ["2157 ← " + p for p in partidas] or ["2157"]
            ok_dt = not pd.isna(s["data"])
            rows.append({
                "filial":       fil,
                "data":         f"{s['data']:%d/%m/%Y}" if ok_dt else "—",
                "hora":         f"{s['data']:%H:%M}" if ok_dt else "",
                "doc":          s["doc"],
                "valor_venda":  s["valor"],
                "conta_contab": ", ".join(partidas) if partidas else "—",
                "status":       _STATUS_TXT[s["tag"]],
                "status_tag":   s["tag"],
                "obs":          s["obs"],
                "criterio":     s["crit"],
                "cliente":      s["cliente"],
                "placa":        s["placa"],
                "ordem":        s["ordem"],
                "cod_venda":    s["cod"],
                "linhas_contab": linhas,
                "linha_contab":  linhas[0] if linhas else {},
            })

    outras = {}
    for f in df_v["_filial"]:
        if f not in meta_c:
            outras[f] = outras.get(f, 0) + 1
    if outras:
        avisos.append("Vendas de outras filiais ignoradas: " +
                      ", ".join(f"{f} ({n})" for f, n in sorted(outras.items())))
    if not rows:
        raise ValueError("Nenhuma venda pôde ser conciliada.\n" + "\n".join(avisos))
    return rows, " | ".join(avisos)



# ══════════════════════════════════════════════════════════════════════════════
#   EXPORTAÇÃO PARA EXCEL
# ══════════════════════════════════════════════════════════════════════════════
def _to_date(s):
    import pandas as pd
    d = pd.to_datetime(str(s).strip(), format="%d/%m/%Y", errors="coerce")
    return None if pd.isna(d) else d.to_pydatetime()


def exportar_conciliacao_excel(path: str, loja: str, rows: list) -> None:
    """
    Gera o Excel da conciliação da loja:
      • aba 'Conciliação' — uma linha por venda (+ valor/data do razão e diferença)
      • aba 'Resumo'      — quantidade e valor por status (fórmulas sobre a aba Conciliação)
    """
    from collections import Counter
    from datetime import datetime
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    FONT = "Arial"
    f_norm = Font(name=FONT, size=10)
    f_bold = Font(name=FONT, size=10, bold=True)
    f_hdr  = Font(name=FONT, size=10, bold=True, color="FFFFFF")
    fill_h = PatternFill("solid", fgColor="1F3A5F")
    fills  = {
        "verde":    PatternFill("solid", fgColor="C6EFCE"),
        "amarelo":  PatternFill("solid", fgColor="FFEB9C"),
        "vermelho": PatternFill("solid", fgColor="FFC7CE"),
        "cinza":    PatternFill("solid", fgColor="E7E6E6"),
        "roxo":     PatternFill("solid", fgColor="E4D4F4"),
    }
    borda = Border(*(Side(style="thin", color="BFBFBF"),) * 4)
    NUM = '#,##0.00;(#,##0.00);"-"'

    wb = Workbook()
    ws = wb.active
    ws.title = "Conciliação"

    headers = ["Filial", "Data Venda", "NF / Doc", "Cliente", "Placa", "Ordem Serviço",
               "Cód. Venda", "Valor Venda (R$)", "Conta Partida", "Data Razão",
               "Valor Razão (R$)", "Diferença (R$)", "Status", "Critério", "Observação"]
    ws.append(headers)
    for c in ws[1]:
        c.font, c.fill, c.border = f_hdr, fill_h, borda
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 30

    # NF repartida entre várias vendas → valor do razão não é comparável linha a linha
    nf_cont = Counter(r.get("doc") for r in rows if r.get("criterio") == "NF")

    for r in rows:
        linhas = r.get("linhas_contab") or ([r["linha_contab"]] if r.get("linha_contab") else [])
        val_razao, dt_razao = None, None
        if r.get("ajuste_conta"):                              # ajuste manual
            val_razao = r["valor_venda"]
            dt_razao  = _to_date(r.get("ajuste_data", ""))
        elif linhas and not (r.get("criterio") == "NF" and nf_cont[r.get("doc")] > 1):
            deb = [l for l in linhas if _parse_value(l.get("DEBITO", "")) > 0]
            if deb:
                val_razao = round(sum(_parse_value(l["DEBITO"]) for l in deb), 2)
                ds = [d for d in (_to_date(l.get("DATA", "")) for l in deb) if d]
                dt_razao = min(ds) if ds else None

        dt_venda = _to_date(r.get("data", ""))
        n = ws.max_row + 1
        ws.append([
            r.get("filial", ""),
            dt_venda if dt_venda else r.get("data", ""),
            r.get("doc", ""),
            r.get("cliente", ""),
            r.get("placa", ""),
            r.get("ordem", ""),
            r.get("cod_venda", ""),
            r["valor_venda"],
            r.get("conta_contab", ""),
            dt_razao,
            val_razao,
            f'=IF(K{n}="","",H{n}-K{n})',
            r.get("status", ""),
            r.get("criterio", ""),
            r.get("obs", ""),
        ])
        ws.cell(n, 13).fill = fills.get(r.get("status_tag"), fills["cinza"])

    ultima = ws.max_row
    for row in ws.iter_rows(min_row=2, max_row=ultima):
        for c in row:
            c.font, c.border = f_norm, borda
            c.alignment = Alignment(vertical="top", wrap_text=(c.column == 15))
        row[1].number_format = row[9].number_format = "dd/mm/yyyy"
        for i in (7, 10, 11):
            row[i].number_format = NUM
    for col, w in zip("ABCDEFGHIJKLMNO", (7, 12, 14, 38, 10, 14, 12, 16, 14, 12, 16, 14, 18, 12, 70)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:O{ultima}"

    # ── Resumo ──
    rs = wb.create_sheet("Resumo")
    rs["A1"] = "Conciliação Goodcard — Vendas × Razão"
    rs["A1"].font = Font(name=FONT, size=14, bold=True)
    rs["A2"], rs["B2"] = "Loja:", loja
    rs["A3"], rs["B3"] = "Gerado em:", datetime.now().strftime("%d/%m/%Y %H:%M")
    for a in ("A2", "A3"):
        rs[a].font = f_bold
    for a in ("B2", "B3"):
        rs[a].font = f_norm

    for i, h in enumerate(["Status", "Qtde", "Valor (R$)", "% do valor"], start=1):
        c = rs.cell(5, i, h)
        c.font, c.fill, c.border = f_hdr, fill_h, borda
        c.alignment = Alignment(horizontal="center")
    grupos = [("✔ OK", "verde"), ("⚠ Atenção", "amarelo"),
              ("✖ Não encontrado", "vermelho"), ("— Fora do período", "cinza"),
              ("↪ Lançada na 2157", "roxo")]
    rng_s = f"'Conciliação'!$M$2:$M${ultima}"
    rng_v = f"'Conciliação'!$H$2:$H${ultima}"
    for k, (txt, tag) in enumerate(grupos):
        n = 6 + k
        rs.cell(n, 1, txt)
        rs.cell(n, 2, f'=COUNTIF({rng_s},A{n}&"*")')
        rs.cell(n, 3, f'=SUMIF({rng_s},A{n}&"*",{rng_v})')
        rs.cell(n, 4, f"=IF($C$11=0,0,C{n}/$C$11)")
        rs.cell(n, 1).fill = fills[tag]
    rs.cell(11, 1, "Total")
    rs.cell(11, 2, "=SUM(B6:B10)")
    rs.cell(11, 3, "=SUM(C6:C10)")
    rs.cell(11, 4, "=SUM(D6:D10)")
    for row in rs.iter_rows(min_row=6, max_row=11, max_col=4):
        for c in row:
            c.font = f_bold if row[0].row == 11 else f_norm
            c.border = borda
        row[1].number_format = "#,##0"
        row[2].number_format = NUM
        row[3].number_format = "0.0%"
    rs["A13"] = ("Status e valores calculados por fórmula sobre a aba 'Conciliação'. "
                 "'Fora do período' = venda fora do período coberto pelo razão importado. "
                 "'Lançada na 2157' = não está na conta principal, mas foi achada na 2157.")
    rs["A13"].font = Font(name=FONT, size=9, italic=True)
    rs.column_dimensions["A"].width = 22
    for col in "BCD":
        rs.column_dimensions[col].width = 16

    wb.calculation.fullCalcOnLoad = True
    wb.save(path)


# ══════════════════════════════════════════════════════════════════════════════
#   AJUSTE MANUAL E RESUMO POR LOJA  (antes dentro da tela Tk)
# ══════════════════════════════════════════════════════════════════════════════
def aplicar_ajuste(row: dict, data_aj: str, conta_aj: str, valor_aj: str) -> None:
    """Lançamento informado à mão para uma venda não encontrada → considerada conciliada.
    Levanta ValueError se faltar a Conta Partida."""
    data_aj, conta_aj, valor_aj = data_aj.strip(), conta_aj.strip(), valor_aj.strip()
    if not conta_aj:
        raise ValueError("Informe a Conta Partida.")
    valor_num = _parse_value(valor_aj) if valor_aj else row["valor_venda"]
    row["ajuste_data"] = data_aj
    row["ajuste_conta"] = conta_aj
    row["ajuste_valor"] = valor_aj
    row["status"] = "✔ OK (Manual)"
    row["status_tag"] = "verde"
    row["conta_contab"] = conta_aj
    row["obs"] = "Ajuste manual"
    if data_aj:
        row["data"] = data_aj
    row["valor_venda"] = valor_num


def no_periodo(row: dict, mes=None, ano=None) -> bool:
    """Filtro Mês/Ano do resumo. mes='01'..'12' ou None (todos); ano='2026' ou None.
    Linha sem data legível entra sempre (como antes)."""
    import pandas as pd
    try:
        dt = pd.to_datetime(row.get("data", ""), dayfirst=True, errors="coerce")
        if pd.isna(dt):
            return True
        if mes and str(dt.month).zfill(2) != mes:
            return False
        if ano and str(dt.year) != ano:
            return False
    except Exception:
        pass
    return True


def resumo_loja(rows: list, mes=None, ano=None) -> dict:
    """Números do card da loja: vendas no período (sem as 'fora do período'), total, divergências."""
    filtradas = [r for r in rows if no_periodo(r, mes, ano)]
    conc = [r for r in filtradas if r.get("status_tag") != "cinza"]
    return {
        "vendas": len(conc),
        "fora": len(filtradas) - len(conc),
        "total": sum(r.get("valor_venda", 0) for r in conc),
        "divergencias": sum(1 for r in conc if r.get("status_tag") != "verde"),
    }


def contagem_status(rows: list) -> dict:
    """Quantidade de linhas por status_tag (verde, amarelo, vermelho, cinza, roxo)."""
    cont = {t: 0 for t in _STATUS_TXT}
    for r in rows:
        t = r.get("status_tag")
        if t in cont:
            cont[t] += 1
    return cont
