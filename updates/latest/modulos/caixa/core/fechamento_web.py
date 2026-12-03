"""
core/fechamento_web.py — ligação do Prisma (auditor) com a Plataforma Web do fechamento de caixa.

A loja envia o memorando e as justificativas pela web; o auditor analisa aqui no Prisma
(Controle de Lojas → aba "Fechamento das lojas" do perfil, e o aviso de notificações no Início).
As regras ficam na web (Plataforma-Web/app/auditoria.py e app/fluxo.py); este arquivo só
conversa com a API dela (/api/prisma) e prepara os dados para as telas. Sem tela aqui.

Configuração (.env do Prisma ou variável de ambiente):
  WEB_FECHAMENTO_URL     endereço da web (padrão: http://127.0.0.1:8100 — o servidor de testes)
  WEB_FECHAMENTO_TOKEN   o mesmo valor de PRISMA_TOKEN do servidor (opcional no teste local)
Quando o banco real entrar, só esta camada muda.
"""
from __future__ import annotations

import calendar
import os
import tempfile
from pathlib import Path
from urllib.parse import urlparse

import requests

from config import MESES_PTBR

URL_PADRAO = "http://127.0.0.1:8100"
TEMPO_LIMITE = 10

# Situações do dia (mesmos nomes e cores da web: app/painel.py e app/static/estilo.css)
FINALIZADO = "Finalizado"
JUSTIFICATIVA_PENDENTE = "Justificativa pendente"
EM_ANALISE = "Em análise"
COBRANCA_TERMO = "Cobrança de termo"
EM_RECONFERENCIA = "Em reconferência"
TERMO_PENDENTE = "Termo pendente"
AGUARDANDO_ENVIO = "Aguardando envio"
EM_ATRASO = "Em atraso"
DOMINGO = "Domingo"
FUTURO = "—"

LEGENDA = (FINALIZADO, JUSTIFICATIVA_PENDENTE, EM_ANALISE, COBRANCA_TERMO, EM_RECONFERENCIA,
           TERMO_PENDENTE, AGUARDANDO_ENVIO, EM_ATRASO, DOMINGO)
COM_AUDITOR = (EM_ANALISE, EM_RECONFERENCIA)
CORES = {
    FINALIZADO: "#1ca61c", JUSTIFICATIVA_PENDENTE: "#ff8c00", EM_ANALISE: "#2f6fdb",
    COBRANCA_TERMO: "#c2185b", EM_RECONFERENCIA: "#0e9aa7", TERMO_PENDENTE: "#6a0dad",
    AGUARDANDO_ENVIO: "#f4b6c2", EM_ATRASO: "#e02424", DOMINGO: "#2b2f38",
}
TEXTO_ESCURO = {AGUARDANDO_ENVIO}   # fundo claro: texto escuro


class ErroWeb(Exception):
    """Mensagem pronta para a tela."""


# ─────────────────────────────────────────────────────────────────────────────
# conversas com a web
# ─────────────────────────────────────────────────────────────────────────────

def url_base() -> str:
    return (os.getenv("WEB_FECHAMENTO_URL") or URL_PADRAO).rstrip("/")


def _sessao() -> requests.Session:
    s = requests.Session()
    if urlparse(url_base()).hostname in ("127.0.0.1", "localhost", "::1"):
        s.trust_env = False          # servidor local: não passa por proxy
    token = os.getenv("WEB_FECHAMENTO_TOKEN")
    if token:
        s.headers["X-Prisma-Token"] = token
    return s


def _pedir(metodo: str, caminho: str, **kw):
    try:
        r = _sessao().request(metodo, f"{url_base()}/api/prisma{caminho}", timeout=TEMPO_LIMITE, **kw)
    except requests.RequestException:
        raise ErroWeb(f"Não foi possível falar com a Plataforma Web ({url_base()}). "
                      "Confira se o servidor está ligado.") from None
    if r.status_code == 400:
        raise ErroWeb(r.json().get("erro", "Pedido recusado pela web."))
    if r.status_code == 401:
        raise ErroWeb("A web recusou o acesso do Prisma (WEB_FECHAMENTO_TOKEN diferente do PRISMA_TOKEN).")
    if r.status_code == 404 and caminho.startswith(("/situacao", "/notificacoes")):
        raise ErroWeb("A web não liberou o acesso do Prisma (fora do modo de teste é preciso o token).")
    if r.status_code >= 400:
        raise ErroWeb(f"A web respondeu com erro {r.status_code}.")
    return r


def situacao(lojas: list[str], ano: int, mes: int) -> dict:
    """{'mes', 'hoje', 'lojas': {loja: [ {dia, data, situacao, letra, atraso, fechamento_id, ...} ]}}"""
    return _pedir("GET", "/situacao", params={"lojas": ",".join(lojas), "mes": f"{ano:04d}-{mes:02d}"}).json()


def controle_termos(lojas: list[str], ano: int, mes: int, regional: str = "", auditor: str = "",
                    limite: str = "", meses: list[str] | None = None) -> dict:
    """Painel do Controle de termos (a web calcula: Plataforma-Web/app/termos.py).
    `meses` ('aaaa-mm', vários) tem prioridade sobre `ano`/`mes` (um só)."""
    return _pedir("GET", "/termos", params={"lojas": ",".join(lojas), "mes": f"{ano:04d}-{mes:02d}",
                                            "meses": ",".join(meses or []),
                                            "regional": regional, "auditor": auditor, "limite": limite}).json()


def notificacoes(lojas: list[str]) -> list[dict]:
    if not lojas:
        return []
    return _pedir("GET", "/notificacoes", params={"lojas": ",".join(lojas)}).json()["mensagens"]


def fechamento(id_: int) -> dict:
    return _pedir("GET", f"/fechamento/{id_}").json()


def marcar_lido(id_: int) -> None:
    _pedir("POST", f"/fechamento/{id_}/lido")


def concluir(id_: int, auditor: str, parecer: str, valores: dict[str, str], retirar: bool = False) -> dict:
    """Análise ou reconferência (a web decide pela etapa). Devolve o dia atualizado."""
    corpo = {"auditor": auditor, "parecer": parecer, "valores": valores, "acao": "retirar" if retirar else ""}
    return _pedir("POST", f"/fechamento/{id_}/auditoria", json=corpo).json()


def baixar_pdf(id_: int, tipo: str, termo_id: str | None = None) -> Path:
    """Salva o PDF (memorando, termo antigo ou um termo por colaborador) numa pasta temporária."""
    if termo_id:
        r = _pedir("GET", f"/fechamento/{id_}/termo/{termo_id}")
        tipo = f"termo_{termo_id}"
    else:
        r = _pedir("GET", f"/fechamento/{id_}/arquivo/{tipo}")
    destino = Path(tempfile.gettempdir()) / "Prisma_fechamento" / f"{tipo}_{id_}.pdf"
    destino.parent.mkdir(parents=True, exist_ok=True)
    destino.write_bytes(r.content)
    return destino


# ─────────────────────────────────────────────────────────────────────────────
# ajudantes das telas (puros)
# ─────────────────────────────────────────────────────────────────────────────

def mes_do_perfil(mes_full: str) -> tuple[int, int, int]:
    """'Dezembro/2026' → (2026, 12, 31)."""
    nome, ano = mes_full.split("/")
    m, a = MESES_PTBR.index(nome) + 1, int(ano)
    return a, m, calendar.monthrange(a, m)[1]


def lojas_dos_perfis(perfis: list[dict], meses: list[str] | None = None) -> list[str]:
    """Códigos das lojas dos perfis (só dos meses pedidos, se vier `meses`), sem repetir."""
    out: list[str] = []
    for p in perfis:
        if meses is not None and p.get("mes") not in meses:
            continue
        for l in p.get("lojas") or []:
            cod = str(l.get("loja", "")).strip()
            if cod.endswith(".0"):
                cod = cod[:-2]
            if cod and cod not in out:
                out.append(cod)
    return out


def meses_recentes(hoje) -> list[str]:
    """Mês atual e o anterior, como nos perfis ('Dezembro/2026', 'Novembro/2026')."""
    ant = (hoje.year - 1, 12) if hoje.month == 1 else (hoje.year, hoje.month - 1)
    return [f"{MESES_PTBR[hoje.month - 1]}/{hoje.year}", f"{MESES_PTBR[ant[1] - 1]}/{ant[0]}"]


def brl(valor) -> str:
    """'1234.5' → 'R$ 1.234,50' (igual à web)."""
    texto = f"{float(valor or 0):,.2f}"
    if texto == "-0.00":
        texto = "0.00"
    return "R$ " + texto.replace(",", "_").replace(".", ",").replace("_", ".")


def data_br(iso: str | None) -> str:
    return f"{iso[8:10]}/{iso[5:7]}/{iso[0:4]}" if iso else ""


def data_hora_br(iso: str | None) -> str:
    return f"{iso[8:10]}/{iso[5:7]}/{iso[0:4]} {iso[11:16]}" if iso else ""
