import csv
import re
import unicodedata
from decimal import Decimal, InvalidOperation
from pathlib import Path

MODELO = '|C170|1|1|DESCRICAO|1|UN|1|0|1|010|2652|001|0|0|0|0|0|0||||0|0|0|70|0|0|0|0|0|70|0|0|0|0|0|0|0|'

def nome(s):
    return ''.join(c for c in unicodedata.normalize('NFKD', s.strip().upper()) if not unicodedata.combining(c))

def numero(s, campo):
    s = s.strip().replace(' ', '').replace('\u00a0', '')
    if campo == 'Valor':
        s = re.sub(r'^R\$?', '', s, flags=re.IGNORECASE)
    if not re.fullmatch(r'(?:\d{1,3}(?:\.\d{3})+|\d+)(?:,\d+)?', s):
        raise ValueError(f'{campo}: número inválido: {s!r}')
    try: return Decimal(s.replace('.', '').replace(',', '.'))
    except InvalidOperation: raise ValueError(f'{campo}: número inválido: {s!r}')

def codigos(cst, cfop):
    if not re.fullmatch(r'\d{3}', cst): raise ValueError('CST deve ter exatamente 3 dígitos, incluindo a origem (ex.: 010).')
    if not re.fullmatch(r'\d{4}', cfop): raise ValueError('CFOP deve ter exatamente 4 dígitos (ex.: 2652).')
    return cst, cfop

def excecoes(txt):
    out = {}
    for pedaco in re.split(r'[;\n]+', txt):
        if not pedaco.strip(): continue
        m = re.fullmatch(r'\s*(\d+)\s*=\s*(\d{3})\s*/\s*(\d{4})\s*', pedaco)
        if not m: raise ValueError('Exceções: use sequência=CST/CFOP, separadas por ponto e vírgula. Ex.: 5=210/2652')
        seq = int(m[1])
        if seq in out: raise ValueError(f'Sequência {seq} repetida nas exceções.')
        out[seq] = codigos(m[2], m[3])
    return out

def ler_csv(path):
    data = Path(path).read_bytes()
    try: text = data.decode('utf-8-sig')
    except UnicodeDecodeError: text = data.decode('cp1252')
    linhas = list(csv.reader(text.splitlines(), delimiter=',' if text.count(',') and text.splitlines()[0].count(',') > text.splitlines()[0].count(';') else ';'))
    esperadas = {'SEQ', 'CODIGO', 'DESCRICAO', 'UNID', 'QTD', 'VALOR'}
    for n, linha in enumerate(linhas):
        cab = [nome(c) for c in linha]
        if esperadas.issubset(set(cab)):
            indexes = {key: cab.index(key) for key in esperadas}
            break
    else: raise ValueError('Cabeçalho não encontrado. São necessárias as colunas SEQ, CODIGO, DESCRIÇÃO, UNID, QTD e VALOR.')
    out=[]; seqs=set()
    for linha in linhas[n+1:]:
        if not any(c.strip() for c in linha): continue
        if len(linha) <= max(indexes.values()): raise ValueError('Linha incompleta no CSV.')
        row={k:linha[v].strip() for k,v in indexes.items()}
        if not row['SEQ'].isdigit() or int(row['SEQ']) < 1: raise ValueError(f'Sequência inválida: {row["SEQ"]!r}')
        seq=int(row['SEQ'])
        if seq in seqs: raise ValueError(f'Sequência duplicada: {seq}. Use um CSV por nota.')
        seqs.add(seq)
        for key in ('CODIGO','DESCRICAO','UNID'):
            if not row[key] or any(c in row[key] for c in '|\r\n'): raise ValueError(f'Item {seq}: {key} vazio ou contém caractere inválido.')
        qtd=numero(row['QTD'],'Quantidade'); valor=numero(row['VALOR'],'Valor')
        if qtd <= 0 or valor < 0: raise ValueError(f'Item {seq}: quantidade deve ser positiva e valor não negativo.')
        row.update(SEQ=str(seq), QTD=format(qtd,'f').replace('.',','), VALOR=format(valor,'.2f').replace('.',','))
        if valor != valor.quantize(Decimal('.01')): raise ValueError(f'Item {seq}: valor possui mais de duas casas decimais.')
        out.append(row)
    if not out: raise ValueError('Nenhum item encontrado no CSV.')
    return out

def preparar(origem, cst, cfop, ajustes=''):
    codigos(cst, cfop); regras=excecoes(ajustes); rows=ler_csv(origem)
    inexistentes=set(regras)-{int(r['SEQ']) for r in rows}
    if inexistentes: raise ValueError('Exceções para sequências inexistentes: '+', '.join(map(str,sorted(inexistentes))))
    lines=[]
    for row in rows:
        fields=MODELO.split('|')
        for i,k in enumerate(('SEQ','CODIGO','DESCRICAO','QTD','UNID','VALOR'),2): fields[i]=row[k]
        fields[10],fields[11]=regras.get(int(row['SEQ']),(cst,cfop))
        lines.append('|'.join(fields))
    return lines

def validar_linhas(texto):
    linhas=texto.splitlines()
    if not linhas: raise ValueError('A visualização está vazia. Gere os registros primeiro.')
    seqs=set()
    for i, linha in enumerate(linhas, 1):
        f=linha.split('|')
        if len(f)!=len(MODELO.split('|')) or f[0] or f[-1] or f[1]!='C170':
            raise ValueError(f'Linha {i}: verifique o início |C170|, os campos separados por | e a barra final. A linha deve ter a mesma quantidade de campos do modelo.')
        if not f[2].isdigit() or int(f[2])<1 or int(f[2]) in seqs: raise ValueError(f'Linha {i}: sequência inválida ou duplicada.')
        seqs.add(int(f[2]))
        if not f[3] or not f[4] or not f[6]: raise ValueError(f'Linha {i}: código, descrição e unidade são obrigatórios.')
        if not re.fullmatch(r'\d+(?:,\d+)?', f[5]) or not re.fullmatch(r'\d+(?:,\d{1,2})?', f[7]): raise ValueError(f'Linha {i}: use números sem R$ ou ponto de milhar, com vírgula decimal.')
        if numero(f[5], 'Quantidade') <= 0: raise ValueError(f'Linha {i}: quantidade deve ser positiva.')
        valor=numero(f[7], 'Valor')
        if valor != valor.quantize(Decimal('.01')): raise ValueError(f'Linha {i}: valor possui mais de duas casas decimais.')
        codigos(f[10], f[11])
    try: ('\r\n'.join(linhas)+'\r\n').encode('cp1252')
    except UnicodeEncodeError as e: raise ValueError('Há caractere incompatível com a codificação do TXT: '+str(e))
    return linhas

def salvar_texto(texto, destino):
    linhas=validar_linhas(texto)
    Path(destino).write_bytes(('\r\n'.join(linhas)+'\r\n').encode('cp1252'))
    return len(linhas)

def gerar(origem, destino, cst, cfop, ajustes=''):
    linhas=preparar(origem,cst,cfop,ajustes)
    salvar_texto('\n'.join(linhas), destino)
    return len(linhas), sum(numero(l.split('|')[7], 'Valor') for l in linhas)
