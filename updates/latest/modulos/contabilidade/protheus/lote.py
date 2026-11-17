"""
protheus/lote.py — a lista de lançamentos do Gerador TXT Protheus (sem interface).

    rascunho   — a lista e parte do formulário ficam salvos em %APPDATA%\\Cofre\\protheus entre aberturas
                 (um rascunho antigo, sem campos novos, continua abrindo: os campos faltantes ficam vazios
                 e o LP vira 101, como era antes do campo existir)
    ler_txt    — carrega um TXT já gerado (linhas inválidas são listadas e ignoradas)
    gravar_txt — grava o TXT no encoding do Protheus (cp1252), uma linha por lançamento, CRLF
O layout do TXT (validar, montar_linha, ler_linha...) está em protheus/txt_layout.py.

Usado pela tela nova (ui_qt/protheus.py) e pela antiga (protheus/painel.py).
"""
from __future__ import annotations

import json
import os
import shutil
from decimal import Decimal
from pathlib import Path

from protheus.txt_layout import ENCODING, TAM, ler_linha, montar_linha, validar

NOME_RASCUNHO = "lancamentos_rascunho.json"
CAMPOS_FORM_SALVOS = ("lp", "data", "conta_cred", "filial_deb", "filial_cred", "cc_cred", "item_cred")


def pasta_dados() -> Path:
    """Pasta de dados do app (rascunho do gerador): %APPDATA%\\Cofre\\protheus."""
    base = os.environ.get("APPDATA")
    raiz = Path(base) / "Cofre" if base else Path.home() / ".cofre"
    pasta = raiz / "protheus"
    pasta.mkdir(parents=True, exist_ok=True)
    return pasta


def caminho_rascunho() -> Path:
    """Caminho do rascunho; traz para a pasta de dados o arquivo antigo (ao lado do app), se existir."""
    novo = pasta_dados() / NOME_RASCUNHO
    antigo = Path(__file__).resolve().parent.parent / NOME_RASCUNHO
    if not novo.exists() and antigo.exists():
        try:
            shutil.move(str(antigo), str(novo))
        except OSError:
            pass
    return novo


def carregar_rascunho(caminho: Path) -> tuple[list[dict], dict]:
    """(lançamentos, campos do formulário). Arquivo ausente ou corrompido = lista vazia."""
    if not caminho.exists():
        return [], {}
    try:
        dados = json.loads(caminho.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return [], {}
    lanc = dados.get("lancamentos", [])
    for d in lanc:
        d.setdefault("lp", "101")          # gravado antes do campo existir: todos eram 101
        for k in TAM:                      # campos criados depois (ex.: item contábil) ficam vazios
            d.setdefault(k, "")
    return lanc, {k: v for k, v in dados.get("form", {}).items() if k in TAM}


def salvar_rascunho(caminho: Path, lancamentos: list[dict], form: dict) -> None:
    try:
        caminho.write_text(json.dumps({"lancamentos": lancamentos,
                                       "form": {k: form.get(k, "") for k in CAMPOS_FORM_SALVOS}},
                                      ensure_ascii=False, indent=1), encoding="utf-8")
    except OSError:
        pass


def ler_txt(caminho: str) -> tuple[list[dict], list[str]]:
    """Lança OSError se o arquivo não puder ser lido."""
    novos, erros = [], []
    with open(caminho, encoding=ENCODING, errors="replace") as f:
        for n, linha in enumerate(f, 1):
            if not linha.strip():
                continue
            try:
                novos.append(validar(ler_linha(linha)))
            except Exception as e:                   # noqa: BLE001 — a linha é listada como ignorada
                erros.append(f"Linha {n}: {e}")
    return novos, erros


def caractere_invalido(lancamentos: list[dict]) -> str | None:
    """Procura caractere que o cp1252 não aceita (o arquivo sairia incompleto ao gravar)."""
    for i, d in enumerate(lancamentos, 1):
        try:
            montar_linha(d).encode(ENCODING)
        except UnicodeEncodeError as e:
            return (f"Lançamento {i}: o caractere “{e.object[e.start]}” não existe no "
                    f"encoding {ENCODING} usado pelo Protheus. Corrija o histórico/campos.")
    return None


def gravar_txt(lancamentos: list[dict], caminho: str) -> int:
    linhas = [montar_linha(d) for d in lancamentos]
    with open(caminho, "w", encoding=ENCODING, newline="\r\n") as f:
        f.write("\n".join(linhas) + "\n")
    return len(linhas)


def total(lancamentos: list[dict]) -> Decimal:
    return sum((Decimal(d["valor"]) for d in lancamentos), Decimal("0"))
