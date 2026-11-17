"""
fiscal/corrigir_0200.py — Corrigir 0200 (sem interface).

Remove hífens do campo 4 (código do item) dos registros |0200|, preservando o restante do TXT
(demais linhas, terminações de linha e codificação). Usado pela Central Fiscal (ui_qt/fiscal.py).
"""

from pathlib import Path


def ler_txt(caminho):
    """Lê o TXT e identifica a codificação sem alterar o conteúdo."""
    bruto = Path(caminho).read_bytes()

    for codificacao in ("utf-8-sig", "cp1252", "latin1"):
        try:
            return bruto.decode(codificacao), codificacao
        except UnicodeDecodeError:
            continue

    raise ValueError("Não foi possível identificar a codificação do arquivo.")


def analisar(caminho):
    """
    Analisa o arquivo e prepara as linhas corrigidas.

    Altera somente o campo 4 dos registros iniciados por |0200|.
    Retorna as linhas processadas e a quantidade de registros alterados.
    """
    conteudo, codificacao = ler_txt(caminho)

    # Mantém as terminações originais de cada linha (CRLF, LF ou CR).
    linhas = conteudo.splitlines(keepends=True)
    resultado = []
    registros_0200 = 0
    registros_corrigidos = 0

    for numero, linha in enumerate(linhas, start=1):
        # Separa o conteúdo da linha de sua terminação, sem descartá-la.
        if linha.endswith("\r\n"):
            corpo, terminacao = linha[:-2], "\r\n"
        elif linha.endswith("\n") or linha.endswith("\r"):
            corpo, terminacao = linha[:-1], linha[-1]
        else:
            corpo, terminacao = linha, ""

        if corpo.startswith("|0200|"):
            registros_0200 += 1
            campos = corpo.split("|")

            # Após split("|"), o campo 4 do registro fica no índice 4:
            # ['', '0200', campo 2, campo 3, campo 4, ...]
            if len(campos) <= 4:
                raise ValueError(
                    f"Linha {numero}: registro 0200 sem o campo 4."
                )

            valor_original = campos[4]
            valor_corrigido = valor_original.replace("-", "")

            if valor_corrigido != valor_original:
                campos[4] = valor_corrigido
                registros_corrigidos += 1

            corpo = "|".join(campos)

        resultado.append(corpo + terminacao)

    return {
        "conteudo": "".join(resultado),
        "codificacao": codificacao,
        "registros_0200": registros_0200,
        "registros_corrigidos": registros_corrigidos,
    }


def gerar(arquivo_origem, arquivo_destino):
    """Gera um novo TXT corrigido, sem sobrescrever o arquivo original."""
    origem = Path(arquivo_origem).resolve()
    destino = Path(arquivo_destino).resolve()

    if origem == destino:
        raise ValueError("O arquivo de destino deve ser diferente do original.")

    if destino.exists():
        raise FileExistsError(
            "Já existe um arquivo nesse destino. Escolha outro nome."
        )

    dados = analisar(origem)

    destino.write_bytes(
        dados["conteudo"].encode(dados["codificacao"])
    )

    return dados


def alteracoes(caminho):
    """(dados de analisar, [(nº da linha, campo 4 antes, depois, linha corrigida)]) — para conferir antes de gerar."""
    original, _ = ler_txt(caminho)
    dados = analisar(caminho)
    mudancas = []
    for n, (a, b) in enumerate(zip(original.splitlines(), dados["conteudo"].splitlines()), start=1):
        if a != b:
            mudancas.append((n, a.split("|")[4], b.split("|")[4], b))
    return dados, mudancas
