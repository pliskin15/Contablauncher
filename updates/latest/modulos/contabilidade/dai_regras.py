"""
dai_regras.py — Consulta de Documentos de Importação na SEFAZ-AM (GDDI), sem interface.

    relatorio(cert, senha, ie, periodo)  GET  .../relatorio/detalhado/{inscricaoEstadual}/{periodoReferencia}
                                         → lista das DAIs do contribuinte no período (AAAAMM)
    selagem(cert, senha, nr_dai)         POST .../selagem?nrDaiFormatado=...
                                         → dados de selagem de uma DAI

Autenticação com o certificado digital A1 (.pfx) do contribuinte (requests-pkcs12). Usado pela tela nova
(ui_qt/dai.py) e pela antiga (DPI.py) — mesmos endereços e o mesmo tratamento da resposta.
"""
import json

BASE = "https://sistemas.sefaz.am.gov.br/dfe-api/gddi/v1/documento-importacao"
URL_RELATORIO = BASE + "/relatorio/detalhado/{inscricaoEstadual}/{periodoReferencia}"
URL_SELAGEM = BASE + "/selagem"
TIMEOUT = 30

COLUNAS_RELATORIO = [
    "txNrDaiFormatado", "dtDocumento", "cdTributo", "codTributacao",
    "vlDai", "vlFob", "vlIcmsCalculado", "vlIcmsDeclarado",
    "pctAliquota", "pctReducao", "vlTaxaDolar", "csComplementar",
    "csRetificacao", "dtNotificacao", "txCanalVistoria", "cdSubGrupoTributo",
]
# Nomes legíveis para a tela (o nome técnico do campo continua na dica da coluna)
ROTULOS = {
    "txNrDaiFormatado": "Nº DAI", "dtDocumento": "Data", "cdTributo": "Tributo", "codTributacao": "Tributação",
    "vlDai": "Valor DAI", "vlFob": "Valor FOB", "vlIcmsCalculado": "ICMS calculado",
    "vlIcmsDeclarado": "ICMS declarado", "pctAliquota": "Alíquota %", "pctReducao": "Redução %",
    "vlTaxaDolar": "Taxa dólar", "csComplementar": "Complementar", "csRetificacao": "Retificação",
    "dtNotificacao": "Notificação", "txCanalVistoria": "Canal", "cdSubGrupoTributo": "Subgrupo",
}


class RespostaInvalida(ValueError):
    """A SEFAZ respondeu algo que não é JSON."""


def lista_da_resposta(dados):
    """A API pode devolver a lista direto ou embrulhada numa chave (itens, content, resultado, lista);
    um objeto solto vira lista de um item."""
    if isinstance(dados, dict):
        for chave in ("itens", "content", "resultado", "lista"):
            if chave in dados and isinstance(dados[chave], list):
                return dados[chave]
        return [dados]
    return dados or []


def periodo_valido(periodo: str) -> bool:
    p = (periodo or "").strip()
    return len(p) == 6 and p.isdigit() and 1 <= int(p[4:]) <= 12


def relatorio(cert_path, cert_senha, ie, periodo, _get=None):
    """Retorna (status_http, lista_de_dais). Levanta RespostaInvalida se a resposta não for JSON."""
    if _get is None:
        from requests_pkcs12 import get as _get
    url = URL_RELATORIO.format(inscricaoEstadual=ie.strip(), periodoReferencia=periodo.strip())
    r = _get(url, pkcs12_filename=cert_path, pkcs12_password=cert_senha, verify=True, timeout=TIMEOUT)
    try:
        dados = r.json()
    except ValueError as e:
        raise RespostaInvalida(f"Status HTTP {r.status_code}. Resposta não é JSON:\n{r.text[:500]}") from e
    return r.status_code, lista_da_resposta(dados)


def selagem(cert_path, cert_senha, nr_dai, _post=None):
    """Retorna (status_http, corpo): corpo é o JSON (dict/list) ou o texto, se não for JSON."""
    if _post is None:
        from requests_pkcs12 import post as _post
    r = _post(URL_SELAGEM, params={"nrDaiFormatado": nr_dai.strip()}, pkcs12_filename=cert_path,
              pkcs12_password=cert_senha, verify=True, timeout=TIMEOUT)
    try:
        return r.status_code, r.json()
    except ValueError:
        return r.status_code, r.text


def achatar(obj, prefixo=""):
    """{"a": {"b": 1}, "c": [2]} → [("a.b", 1), ("c[0]", 2)] — para mostrar o JSON como tabela."""
    if isinstance(obj, dict):
        out = []
        for k, v in obj.items():
            out += achatar(v, f"{prefixo}.{k}" if prefixo else str(k))
        return out or [(prefixo, "")]
    if isinstance(obj, list):
        out = []
        for i, v in enumerate(obj):
            out += achatar(v, f"{prefixo}[{i}]")
        return out or [(prefixo, "")]
    return [(prefixo, obj)]


def como_json(obj) -> str:
    return json.dumps(obj, indent=2, ensure_ascii=False) if not isinstance(obj, str) else obj


def exportar_excel(dais: list, path: str) -> None:
    """Lista de DAIs em Excel, com todos os campos (as colunas do relatório primeiro)."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    extras = sorted({k for d in dais for k in d} - set(COLUNAS_RELATORIO))
    cols = COLUNAS_RELATORIO + extras
    wb = Workbook()
    ws = wb.active
    ws.title = "DAIs"
    ws.append([ROTULOS.get(c, c) for c in cols])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3864")
    for d in dais:
        ws.append([d.get(c, "") if not isinstance(d.get(c), (dict, list)) else como_json(d.get(c)) for c in cols])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(path)
