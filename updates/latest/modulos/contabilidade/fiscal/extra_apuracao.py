"""
fiscal/extra_apuracao.py — Extra Apuração C195/C197 (sem interface).

Inclusão por chave de NF-e, preservando registros fiscais não selecionados: para cada nota da tabela
(CHAVE DE ACESSO, VALOR TOTAL DA NOTA FISCAL, DIFERENÇA NÃO DECLARADA) gera 0460 ANTEC, C195 e C197 com o
código de ajuste, recalcula 0990, C990, 9900, 9990 e 9999 e retira a assinatura antiga (SBRCAA).
Não recalcula o bloco E. Usado pela Central Fiscal (ui_qt/fiscal.py).
"""
import csv
import io
import re
import unicodedata
from collections import Counter, defaultdict
from decimal import Decimal, InvalidOperation
from pathlib import Path

OBS = 'ANTECIPAÇÃO / SUBSTITUIÇÃO TRIBUTARIA'

def texto(path):
    raw = Path(path).read_bytes()
    for enc in ('utf-8-sig', 'cp1252', 'latin1'):
        try:
            return raw.decode(enc), enc, '\r\n' if b'\r\n' in raw else '\n'
        except UnicodeDecodeError:
            pass

def normal(s):
    return ''.join(c for c in unicodedata.normalize('NFKD', str(s or '')) if not unicodedata.combining(c)).upper().strip()

def dinheiro(v):
    s = str(v or '').strip().replace('R$', '').replace(' ', '')
    if ',' in s:
        s = s.replace('.', '').replace(',', '.')
    try:
        n = Decimal(s)
        if not n.is_finite() or n < 0 or n != n.quantize(Decimal('.01')):
            raise ValueError()
        return n
    except (InvalidOperation, ValueError):
        raise ValueError('Valor monetário inválido: ' + str(v))

def fmt(n):
    return format(n, '.2f').replace('.', ',')

def ler_tabela(path):
    if Path(path).suffix.lower() == '.xlsx':
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        rows = list(wb.active.values)
        wb.close()
    else:
        t, _, _ = texto(path)
        try:
            dialect = csv.Sniffer().sniff(t[:16000], delimiters=';,\t')
        except csv.Error:
            raise ValueError('CSV sem separador reconhecido. Use ponto e vírgula, vírgula ou tabulação.')
        rows = list(csv.reader(io.StringIO(t), dialect))
    rows = [r for r in rows if any(v is not None and str(v).strip() for v in r)]
    if len(rows) < 2:
        raise ValueError('A tabela precisa de cabeçalho e notas.')
    headers = [normal(x) for x in rows[0]]
    def col(prefix):
        matches = [i for i, h in enumerate(headers) if h.startswith(prefix)]
        if len(matches) != 1:
            raise ValueError('Coluna obrigatória ausente ou ambígua: ' + prefix)
        return matches[0]
    kc, vc, tc = col('CHAVE DE ACESSO'), col('DIFERENCA NAO DECLARADA'), col('VALOR TOTAL DA NOTA')
    result, seen = [], set()
    for no, row in enumerate(rows[1:], 2):
        row = list(row) + [None] * len(headers)
        key = str(row[kc] or '').strip().lstrip("'")
        if not re.fullmatch(r'\d{44}', key):
            raise ValueError(f'Linha {no}: chave inválida; mantenha os 44 dígitos como texto.')
        if key in seen:
            raise ValueError(f'Linha {no}: chave repetida na tabela: {key}')
        seen.add(key)
        result.append((key, dinheiro(row[vc]), dinheiro(row[tc])))
    return result

def registro(line):
    return line.split('|')[1] if line.startswith('|') else ''

def recontar(lines):
    # Os 9900 são recriados a partir dos tipos efetivamente presentes.
    pos = next(i for i, l in enumerate(lines) if registro(l) == '9990')
    lines = [l for l in lines[:pos] if registro(l) != '9900'] + lines[pos:]
    pos = next(i for i, l in enumerate(lines) if registro(l) == '9990')
    types = set(map(registro, lines)) | {'9900'}
    counts = Counter(map(registro, lines)); counts['9900'] = len(types)
    lines[pos:pos] = [f'|9900|{r}|{counts[r]}|' for r in sorted(types)]
    for end, start in [('0990', '0000'), ('C990', 'C001'), ('9990', '9001')]:
        a = next(i for i, l in enumerate(lines) if registro(l) == start)
        b = next(i for i, l in enumerate(lines) if registro(l) == end)
        lines[b] = f'|{end}|{b-a+1}|'
    i = next(i for i, l in enumerate(lines) if registro(l) == '9999')
    lines[i] = f'|9999|{len(lines)}|'
    return lines

def analisar(efd, tabela, codigo='AP70000200'):
    if not re.fullmatch(r'[A-Z]{2}\d{8}', codigo):
        raise ValueError('Código de ajuste deve conter UF e oito dígitos.')
    raw = Path(efd).read_bytes()
    end = re.search(rb'(?m)^\|9999\|[0-9]+\|(?:\r?\n|$)', raw)
    if not end:
        raise ValueError('Registro 9999 não encontrado.')
    fiscal, signature = raw[:end.end()], raw[end.end():]
    if signature and not signature.startswith(b'SBRCAA'):
        raise ValueError('Conteúdo desconhecido após o 9999; revise o TXT.')
    enc = 'utf-8-sig' if fiscal.startswith(b'\xef\xbb\xbf') else 'utf-8'
    try:
        t = fiscal.decode(enc)
    except UnicodeDecodeError:
        # Leiaute do SPED: ISO-8859-1 (latin1). Lê qualquer byte e grava de volta idêntico; o cp1252 não tem
        # 0x81, 0x8D, 0x8F, 0x90 e 0x9D e falhava ("'charmap' codec can't decode byte 0x8d").
        enc = 'latin1'; t = fiscal.decode(enc)
    nl = '\r\n' if b'\r\n' in fiscal else '\n'
    lines = t.splitlines()
    if any(not l.startswith('|') or not l.endswith('|') for l in lines):
        raise ValueError('EFD contém linhas vazias ou fora do leiaute; revise o TXT.')
    header = lines[0].split('|')
    if registro(lines[0]) != '0000' or header[9] != codigo[:2]:
        raise ValueError('UF da EFD incompatível com o código de ajuste.')
    for required in ('0990', 'C001', 'C990', '9001', '9990', '9999'):
        if sum(registro(l) == required for l in lines) != 1:
            raise ValueError('Encerramento ausente ou duplicado: ' + required)
    index = defaultdict(list)
    for i, l in enumerate(lines):
        if registro(l) == 'C100':
            index[l.split('|')[9]].append(i)
    for l in lines:
        if l.startswith('|0460|ANTEC|') and l != f'|0460|ANTEC|{OBS}|':
            raise ValueError('Código ANTEC já cadastrado no 0460 com outra descrição.')
    additions, report = {}, []
    for key, value, total in ler_tabela(tabela):
        hits = index[key]
        row = {'chave': key, 'nota': key[25:34].lstrip('0'), 'ajuste': fmt(value), 'total_tabela': fmt(total), 'total_efd': '', 'status': '', 'alerta': ''}
        if len(hits) != 1:
            row['status'] = 'NÃO LOCALIZADA' if not hits else 'CHAVE DUPLICADA NA EFD'
        else:
            i = hits[0]; f = lines[i].split('|'); row['nota'] = f[8]; row['total_efd'] = fmt(dinheiro(f[12]))
            if dinheiro(f[12]) != total:
                row['alerta'] = 'Total da tabela difere do C100; total original preservado.'
            j = i+1
            while j < len(lines) and registro(lines[j]) not in ('C100', 'C990'):
                j += 1
            existing = [l.split('|') for l in lines[i+1:j] if l.startswith('|C197|' + codigo + '|')]
            if f[6] not in ('00','01','06','07','08'):
                row['status'] = 'SITUAÇÃO DO DOCUMENTO INCOMPATÍVEL'
            elif value == 0:
                row['status'] = 'SEM VALOR DE AJUSTE'
            elif existing:
                matching = len(existing) == 1 and existing[0][4] == '' and dinheiro(existing[0][7]) == value
                row['status'] = 'JÁ EXISTENTE' if matching else 'CONFLITO COM C197 EXISTENTE'
            else:
                row['status'] = 'INCLUIR'
                additions[j] = [f'|C195|ANTEC|{OBS}|', f'|C197|{codigo}|{OBS}||||{fmt(value)}||']
        report.append(row)
    blocked = any(r['status'] not in ('INCLUIR','JÁ EXISTENTE','SEM VALOR DE AJUSTE','NÃO LOCALIZADA') for r in report)
    out = []
    for i, l in enumerate(lines):
        if i in additions:
            out.extend(additions[i])
        out.append(l)
    if additions and not any(l.startswith('|0460|ANTEC|') for l in out):
        pos = next(i for i, l in enumerate(out) if registro(l) == '0990' or registro(l) > '0460' and registro(l).startswith('0'))
        out.insert(pos, f'|0460|ANTEC|{OBS}|')
    return {'lines': recontar(out), 'encoding': enc, 'newline': nl, 'relatorio': report, 'bloqueado': blocked, 'incluidas': len(additions), 'total': sum((dinheiro(r['ajuste']) for r in report if r['status']=='INCLUIR'), Decimal(0))}

def gerar(efd, tabela, destino, codigo='AP70000200'):
    target = Path(destino)
    report_path = target.with_name(target.stem + '_conferencia.csv')
    sources = {Path(efd).resolve(), Path(tabela).resolve()}
    if target.resolve() in sources or report_path.resolve() in sources:
        raise ValueError('Destino não pode substituir os arquivos de entrada.')
    data = analisar(efd, tabela, codigo)
    if data['bloqueado']:
        raise ValueError('Há duplicidades ou conflitos que impedem a geração. Consulte Conferir antes de gerar.')
    if not data['incluidas']:
        raise ValueError('Nenhum novo ajuste para incluir. Notas já ajustadas não serão duplicadas.')
    if report_path.exists():
        raise ValueError('Já existe relatório nesse destino. Escolha outro nome para o TXT.')
    with report_path.open('x', encoding='utf-8-sig', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=list(data['relatorio'][0]), delimiter=';')
        writer.writeheader(); writer.writerows(data['relatorio'])
    target.write_bytes((data['newline'].join(data['lines']) + data['newline']).encode(data['encoding']))
    return data
