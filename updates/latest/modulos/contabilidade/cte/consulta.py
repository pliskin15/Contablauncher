"""
cte/consulta.py — regras da tela Consulta CT-e que ficavam dentro da tela Tk (cte/painel.py).

    analisar_chave        — valida a chave (44 dígitos, DV) e diz se é de CT-e ou de NF-e (modelo 55/65)
    certificados_das_notas — certificados a usar nas NF-e de um CT-e (começa pela raiz de CNPJ das partes)
    transportadora_da_nota — texto da transportadora declarada na NF-e e se diverge do fornecedor do CT-e

O resto (certificados, sincronização, cache, extração do XML) está em cte/dados.py.
"""
from __future__ import annotations

from cte import dados

MODELOS_NFE = ("55", "65")
LIMITE = "— (limite da SEFAZ, tente em 1h)"


def analisar_chave(texto: str, esperado: str | None = None) -> tuple[str, str]:
    """Retorna (chave, tipo) com tipo 'cte' ou 'nfe'. Levanta ValueError com a mensagem para o usuário.
    esperado='nfe' recusa chave que não seja de NF-e (consulta própria da NF-e)."""
    chave = dados.normalizar_chave(texto)
    if len(chave) != 44:
        raise ValueError(f"A chave deve ter 44 dígitos (você digitou {len(chave)}).")
    nfe = chave[20:22] in MODELOS_NFE
    if not dados.dv_chave_ok(chave):
        raise ValueError("Dígito verificador da chave inválido — confira se ela foi copiada inteira.")
    if esperado == "nfe" and not nfe:
        raise ValueError("Esta chave não é de NF-e (modelo 55). Para CT-e use a busca do CT-e.")
    return chave, ("nfe" if nfe else "cte")


def ativos(certificados: list[dict]) -> list[dict]:
    return [c for c in certificados if not c.get("vencido")]


def certificados_das_notas(d: dict, certificados: list[dict]) -> list[dict]:
    """A empresa que recebeu o CT-e é parte das NF-e dele: começa pelos certificados da mesma raiz de
    CNPJ das partes do CT-e (evita pedir senha de todos); sem nenhum, usa todos os ativos."""
    todos = ativos(certificados)
    raizes = {d[p]["doc"][:8] for p in ("remetente", "destinatario", "tomador", "emitente") if d[p]["doc"]}
    return [c for c in todos if c["cnpj"][:8] in raizes] or todos


def transportadora_da_nota(chave_nfe: str, certs: list[tuple[dict, str]], cache, emitente_cte: str,
                           limite: bool = False) -> tuple[str, bool, bool]:
    """Retorna (texto, diverge, limite_atingido). Depois do limite da SEFAZ, não consulta mais."""
    if limite:
        return LIMITE, False, True
    try:
        r = dados.consultar_nfe(chave_nfe, certs, cache)
    except dados.NfeNaoEncontrada as e:
        msg = str(e)
        if "resumo" in msg:
            return "— só resumo (exige Ciência da Operação)", False, False
        if "limite" in msg:
            return LIMITE, False, True
        return "— NF-e não localizada", False, False
    except Exception as e:                          # noqa: BLE001 — vira texto na tabela
        return f"— erro: {e}"[:80], False, False
    t = r["transportadora"]
    if not t["nome"]:
        return "Não informada na nota", False, False
    texto = t["nome"] + (f" — {dados.formatar_cnpj(t['doc'])}" if t["doc"] else "")
    return texto, not dados.mesma_empresa(t["doc"], emitente_cte), False


def rotulo_tomador(tipo: str) -> str:
    return {"rem": "Remetente", "dest": "Destinatário", "exped": "Expedidor", "receb": "Recebedor"}.get(tipo, "Outro")


def validade_br(v: str) -> str:
    return f"{v[8:10]}/{v[5:7]}/{v[:4]}" if v and len(v) >= 10 else (v or "")
