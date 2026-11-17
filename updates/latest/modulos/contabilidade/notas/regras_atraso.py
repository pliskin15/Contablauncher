# -*- coding: utf-8 -*-
"""
notas/regras_atraso.py — Notas fiscais em atraso (sem interface).

Filtra a base (Excel) nas notas com STATUS = AUTORIZADA e atraso (hoje − EMISSAO) entre DIAS_ATRASO_MIN e
DIAS_ATRASO_MAX dias, gera a planilha reduzida (Notas_Em_Atraso_AAAAMMDD.xlsx na pasta da origem) e a envia
por e-mail (Office365/SMTP, com a senha digitada pelo usuário).

Usado pela tela nova (ui_qt/notas.py) e pela antiga (notas/em_atraso.py).
"""
import os
import smtplib
import ssl
from datetime import date, datetime
from email.message import EmailMessage

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------- #
# CONFIGURAÇÕES FIXAS - ajuste aqui se algo mudar no futuro
# --------------------------------------------------------------------------- #

# Intervalo de dias em atraso que deve entrar na planilha reduzida
DIAS_ATRASO_MIN = 60
DIAS_ATRASO_MAX = 90

# Status que deve ser considerado
STATUS_VALIDO = "AUTORIZADA"

# Colunas da planilha de ORIGEM que serão usadas (nomes devem bater com o
# cabeçalho real do arquivo .xlsx exportado)
COL_FILIAL = "FILIAL"
COL_DESC_FORNECEDOR = "DESC FORNECEDOR"
COL_NOTA = "NOTA"
COL_SERIE = "SERIE"
COL_VALOR_LIQUIDO = "VALOR LIQUIDO"
COL_EMISSAO = "EMISSAO"
COL_CHAVE = "CHAVE"
COL_CFOP = "CFOP"
COL_DESC_CFOP = "DESC CFOP"
COL_NATUREZA_OPERACAO = "NATUREZA OPERAÇÃO"
COL_STATUS = "STATUS"

# Ordem e nomes finais das colunas na planilha REDUZIDA
COLUNAS_SAIDA = [
    "FILIAL",
    "DESC FORNECEDOR",
    "NOTA",
    "SERIE",
    "VALOR LIQUIDO",
    "EMISSAO",
    "DIAS EM ATRASO",
    "CHAVE",
    "CFOP",
    "DESC CFOP",
    "NATUREZA OPERAÇÃO",
    "STATUS",
]

# Configurações de email (Office365 / Outlook)
SMTP_SERVIDOR = "smtp.office365.com"
SMTP_PORTA = 587
EMAIL_REMETENTE = "joao.teles@grupopmz.com.br"
EMAIL_DESTINATARIO = "fiscal@grupopmz.com.br"
EMAIL_ASSUNTO = "Notas Fiscais em Atraso ({}-{} dias) - {}".format(
    DIAS_ATRASO_MIN, DIAS_ATRASO_MAX, date.today().strftime("%d/%m/%Y")
)


# --------------------------------------------------------------------------- #
# LÓGICA DE PROCESSAMENTO
# --------------------------------------------------------------------------- #

def normalizar_texto(valor):
    """Remove espaços extras e deixa em maiúsculo para comparação segura."""
    if valor is None:
        return ""
    return str(valor).strip().upper()


def obter_data_emissao(valor):
    """Converte o valor da célula EMISSAO em um objeto date, se possível."""
    if valor is None:
        return None
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    # Tenta interpretar strings em formatos comuns
    texto = str(valor).strip()
    formatos = ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y")
    for fmt in formatos:
        try:
            return datetime.strptime(texto, fmt).date()
        except ValueError:
            continue
    return None


def processar_planilha(caminho_origem, log_callback=None):
    """
    Lê o arquivo de origem, filtra e retorna:
        (lista_de_linhas_filtradas, caminho_arquivo_gerado)
    lista_de_linhas_filtradas é usada apenas para exibir contagem/preview.
    """
    def log(msg):
        if log_callback:
            log_callback(msg)

    log("Abrindo arquivo de origem...")
    wb_origem = openpyxl.load_workbook(caminho_origem, data_only=True)
    ws_origem = wb_origem.active

    linhas = list(ws_origem.iter_rows(values_only=True))
    if not linhas:
        raise ValueError("A planilha de origem está vazia.")

    cabecalho = [normalizar_texto(c) if c else "" for c in linhas[0]]

    # Mapear nome da coluna -> índice, comparando de forma normalizada
    mapa_colunas = {}
    colunas_necessarias = {
        COL_FILIAL, COL_DESC_FORNECEDOR, COL_NOTA, COL_SERIE,
        COL_VALOR_LIQUIDO, COL_EMISSAO, COL_CHAVE, COL_CFOP,
        COL_DESC_CFOP, COL_NATUREZA_OPERACAO, COL_STATUS,
    }
    for idx, nome in enumerate(cabecalho):
        mapa_colunas[nome] = idx

    faltando = [c for c in colunas_necessarias if normalizar_texto(c) not in mapa_colunas]
    if faltando:
        raise ValueError(
            "As seguintes colunas não foram encontradas na planilha de origem: "
            + ", ".join(faltando)
        )

    def idx(nome_coluna):
        return mapa_colunas[normalizar_texto(nome_coluna)]

    hoje = date.today()
    resultado = []

    log("Filtrando linhas (status AUTORIZADA e atraso entre {} e {} dias)...".format(
        DIAS_ATRASO_MIN, DIAS_ATRASO_MAX
    ))

    for linha in linhas[1:]:
        if linha is None or all(v is None for v in linha):
            continue

        status = normalizar_texto(linha[idx(COL_STATUS)])
        if status != STATUS_VALIDO:
            continue

        data_emissao = obter_data_emissao(linha[idx(COL_EMISSAO)])
        if data_emissao is None:
            continue

        dias_atraso = (hoje - data_emissao).days
        if not (DIAS_ATRASO_MIN <= dias_atraso <= DIAS_ATRASO_MAX):
            continue

        linha_saida = {
            "FILIAL": linha[idx(COL_FILIAL)],
            "DESC FORNECEDOR": linha[idx(COL_DESC_FORNECEDOR)],
            "NOTA": linha[idx(COL_NOTA)],
            "SERIE": linha[idx(COL_SERIE)],
            "VALOR LIQUIDO": linha[idx(COL_VALOR_LIQUIDO)],
            "EMISSAO": data_emissao,
            "DIAS EM ATRASO": dias_atraso,
            "CHAVE": linha[idx(COL_CHAVE)],
            "CFOP": linha[idx(COL_CFOP)],
            "DESC CFOP": linha[idx(COL_DESC_CFOP)],
            "NATUREZA OPERAÇÃO": linha[idx(COL_NATUREZA_OPERACAO)],
            "STATUS": linha[idx(COL_STATUS)],
        }
        resultado.append(linha_saida)

    log("{} linha(s) encontrada(s) dentro dos critérios.".format(len(resultado)))

    caminho_saida = gerar_arquivo_saida(resultado, caminho_origem)
    return resultado, caminho_saida


def gerar_arquivo_saida(linhas, caminho_origem):
    """Gera o arquivo .xlsx reduzido formatado e retorna o caminho salvo."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Notas em Atraso"

    fonte_padrao = "Arial"

    # Cabeçalho
    fill_cabecalho = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fonte_cabecalho = Font(name=fonte_padrao, bold=True, color="FFFFFF", size=11)

    for col_num, nome_coluna in enumerate(COLUNAS_SAIDA, start=1):
        celula = ws.cell(row=1, column=col_num, value=nome_coluna)
        celula.font = fonte_cabecalho
        celula.fill = fill_cabecalho
        celula.alignment = Alignment(horizontal="center", vertical="center")

    # Dados
    fonte_dados = Font(name=fonte_padrao, size=10)
    for row_num, linha in enumerate(linhas, start=2):
        for col_num, nome_coluna in enumerate(COLUNAS_SAIDA, start=1):
            valor = linha.get(nome_coluna)
            celula = ws.cell(row=row_num, column=col_num, value=valor)
            celula.font = fonte_dados
            if nome_coluna == "EMISSAO":
                celula.number_format = "DD/MM/YYYY"
            if nome_coluna == "VALOR LIQUIDO":
                celula.number_format = "#,##0.00"

    # Ajuste automático (aproximado) da largura das colunas
    for col_num, nome_coluna in enumerate(COLUNAS_SAIDA, start=1):
        letra = get_column_letter(col_num)
        maior = len(nome_coluna)
        for linha in linhas:
            valor = linha.get(nome_coluna)
            if valor is not None:
                maior = max(maior, len(str(valor)))
        ws.column_dimensions[letra].width = min(max(maior + 2, 10), 45)

    ws.freeze_panes = "A2"

    pasta_origem = os.path.dirname(os.path.abspath(caminho_origem))
    nome_arquivo = "Notas_Em_Atraso_{}.xlsx".format(date.today().strftime("%Y%m%d"))
    caminho_saida = os.path.join(pasta_origem, nome_arquivo)

    wb.save(caminho_saida)
    return caminho_saida


# --------------------------------------------------------------------------- #
# ENVIO DE EMAIL
# --------------------------------------------------------------------------- #

def enviar_email(caminho_anexo, senha, log_callback=None):
    def log(msg):
        if log_callback:
            log_callback(msg)

    log("Conectando ao servidor {}...".format(SMTP_SERVIDOR))

    msg = EmailMessage()
    msg["Subject"] = EMAIL_ASSUNTO
    msg["From"] = EMAIL_REMETENTE
    msg["To"] = EMAIL_DESTINATARIO
    msg.set_content(
        "Prezados,\n\n"
        "Segue em anexo a planilha com as notas fiscais autorizadas que estão "
        "com atraso entre {} e {} dias, referente a {}.\n\n"
        "Att,\nJoão Teles".format(
            DIAS_ATRASO_MIN, DIAS_ATRASO_MAX, date.today().strftime("%d/%m/%Y")
        )
    )

    with open(caminho_anexo, "rb") as f:
        conteudo = f.read()
    nome_anexo = os.path.basename(caminho_anexo)
    msg.add_attachment(
        conteudo,
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=nome_anexo,
    )

    contexto = ssl.create_default_context()
    with smtplib.SMTP(SMTP_SERVIDOR, SMTP_PORTA) as servidor:
        servidor.starttls(context=contexto)
        log("Autenticando...")
        servidor.login(EMAIL_REMETENTE, senha)
        log("Enviando email...")
        servidor.send_message(msg)

    log("Email enviado com sucesso para {}.".format(EMAIL_DESTINATARIO))
