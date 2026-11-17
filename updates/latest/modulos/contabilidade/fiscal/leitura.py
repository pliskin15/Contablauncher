"""Leitura e normalização compartilhadas pelos módulos fiscais (Excel, filial, CFOP, valores)."""
import re
import unicodedata
from decimal import Decimal
from pathlib import Path


def texto(v):
    """Chave de comparação: minúsculas, sem acento e sem pontuação."""
    return re.sub(r'[^a-z0-9]', '', unicodedata.normalize('NFKD', str(v or '')).encode('ascii', 'ignore').decode().lower())


def filial(v):
    s = str(v).strip()
    if re.fullmatch(r'\d+\.0+', s):
        s = s.split('.')[0]
    m = re.search(r'(\d+)$', s)
    if not m:
        raise ValueError(f'Filial inválida: {v!r}')
    return str(int(m.group(1)))


def cfop(v):
    s = str(v or '').strip()
    if re.fullmatch(r'\d{4}\.0+', s):
        s = s.split('.')[0]
    if re.fullmatch(r'[123567]\.\d{3}', s):
        s = s.replace('.', '')
    return s if re.fullmatch(r'[123567]\d{3}', s) else None


def valor(v):
    if v is None or str(v).strip() == '':
        raise ValueError('Valor monetário vazio')
    s = str(v).strip().replace('R$', '').replace(' ', '').replace('\xa0', '')
    if ',' in s:
        s = s.replace('.', '').replace(',', '.')
    d = Decimal(s)
    if not d.is_finite():
        raise ValueError('Valor não finito')
    return d


def abas(path):
    """Gera (nome da aba, linhas) para .xls e .xlsx sem carregar tudo na memória."""
    if Path(path).suffix.lower() == '.xls':
        import xlrd
        b = xlrd.open_workbook(path)
        for s in b.sheets():
            yield s.name, (s.row_values(i) for i in range(s.nrows))
    else:
        import openpyxl
        b = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            for s in b:
                yield s.title, s.iter_rows(values_only=True)
        finally:
            b.close()


def destino_seguro(destino, entradas):
    """Impede sobrescrever um dos arquivos de entrada."""
    d = Path(destino).resolve()
    if d in [Path(p).resolve() for p in entradas if p]:
        raise ValueError('Escolha um arquivo de saída diferente das entradas.')
