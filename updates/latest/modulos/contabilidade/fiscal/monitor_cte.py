"""Conversão local do CSV do Monitor de CT-e, sem conversões numéricas.

Além de converter, confere o dígito verificador das chaves (reaproveitando o módulo Consulta CT-e)."""
import csv
import io
from pathlib import Path
import os
import tempfile
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


def conferir_chaves(cabecalho, linhas):
    """Conta chaves de 44 dígitos com DV válido/inválido nas colunas cujo nome contém 'chave'."""
    try:
        from cte.dados import dv_chave_ok
    except Exception:   # Consulta CT-e indisponível: a conversão segue sem a conferência
        return None
    colunas = [i for i, h in enumerate(cabecalho) if 'chave' in h.lower()]
    validas = invalidas = 0
    for row in linhas[1:]:
        for i in colunas:
            valor = row[i].strip()
            if not valor:
                continue
            if dv_chave_ok(valor):
                validas += 1
            else:
                invalidas += 1
    return validas, invalidas


def converter(origem, destino):
    origem, destino = Path(origem), Path(destino)
    if origem.resolve() == destino.resolve():
        raise ValueError('Escolha uma saída diferente do CSV original.')
    raw = origem.read_bytes()
    if raw.startswith((b'\xff\xfe', b'\xfe\xff')):
        texto = raw.decode('utf-16')
    else:
        try:
            texto = raw.decode('utf-8-sig')
        except UnicodeDecodeError:
            texto = raw.decode('cp1252')
    try:
        dialect = csv.Sniffer().sniff(texto[:65536], delimiters=',;\t|')
    except csv.Error:
        raise ValueError('Não foi possível identificar as colunas do CSV.')
    linhas = [r for r in csv.reader(io.StringIO(texto, newline=''), dialect, strict=True) if r and any(c != '' for c in r)]
    if len(linhas) < 2:
        raise ValueError('O CSV não contém registros para converter.')
    cabecalho = linhas[0]
    if not any('chave' in h.lower() for h in cabecalho):
        raise ValueError('Não foi encontrada uma coluna de chave de CT-e no cabeçalho.')
    if len(cabecalho) > 16384 or len(linhas) > 1048576:
        raise ValueError('O arquivo excede o limite de linhas ou colunas do Excel.')
    for i, row in enumerate(linhas, 1):
        if len(row) != len(cabecalho):
            raise ValueError(f'Registro {i}: quantidade de colunas diferente do cabeçalho. Nenhum dado foi descartado.')
        if any(len(v) > 32767 or any(ord(c) < 32 and c not in '\t\n\r' for c in v) for v in row):
            raise ValueError(f'Registro {i}: conteúdo incompatível com uma célula Excel.')
    wb = Workbook()
    ws = wb.active
    ws.title = 'Monitor de CTE'
    for ri, row in enumerate(linhas, 1):
        for ci, value in enumerate(row, 1):
            cell = ws.cell(ri, ci, value)
            cell.data_type = 's'
            cell.number_format = '@'
    for cell in ws[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='163B71')
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    for i, header in enumerate(cabecalho, 1):
        ws.column_dimensions[get_column_letter(i)].width = min(62, max(16, len(header) + 3, max(len(r[i-1]) for r in linhas[:201]) + 2))
    fd, temp = tempfile.mkstemp(suffix='.xlsx', dir=destino.parent)
    os.close(fd)
    try:
        wb.save(temp)
        check = load_workbook(temp, read_only=True)
        try:
            for expected, cells in zip(linhas, check.active.iter_rows()):
                actual = [c.value if c.value is not None else '' for c in cells]
                if actual != expected:
                    raise ValueError('A conferência identificou alteração de dados. Conversão interrompida.')
        finally:
            check.close()
        os.replace(temp, destino)
    finally:
        if os.path.exists(temp):
            os.unlink(temp)
    return len(linhas) - 1, len(cabecalho), conferir_chaves(cabecalho, linhas)
