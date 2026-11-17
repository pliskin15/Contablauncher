"""Comparação documental de NF-e de origem e devolução, sem parecer fiscal automático.

Devolução total: todos os campos do item devem coincidir com a origem.
Devolução parcial: os valores do item devem acompanhar a proporção das quantidades
(quantidade devolvida / quantidade original), com tolerância de arredondamento.
"""
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
import xml.etree.ElementTree as ET

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

D = Decimal
ZERO = D(0)
CENTAVO = D('0.01')
# Tolerância de arredondamento ao ratear valores pela proporção da quantidade.
TOLERANCIA = D('0.05')
FIELDS = ['qCom', 'vProd', 'vDesc', 'vFrete', 'vSeg', 'vOutro', 'vICMS', 'vST', 'vIPI', 'vPIS', 'vCOFINS']
VALORES = FIELDS[1:]
TOTAIS = ['vNF', 'vProd', 'vDesc', 'vICMS', 'vST', 'vIPI', 'vPIS', 'vCOFINS']


def dec(v):
    try:
        return D(v or '0')
    except Exception:
        return ZERO


def child(e, name):
    return e.find('{*}' + name) if e is not None else None


def val(e, name):
    x = child(e, name)
    return (x.text or '').strip() if x is not None else ''


def parse(path):
    root = ET.parse(path).getroot()
    inf = root.find('.//{*}infNFe')
    if inf is None:
        raise ValueError('Arquivo não contém infNFe de NF-e: ' + str(path))
    ide = child(inf, 'ide')
    total = inf.find('.//{*}ICMSTot')
    pag = child(inf, 'pag')
    refs = [x.text for x in inf.findall('.//{*}NFref/{*}refNFe') if x.text]
    itens = defaultdict(lambda: {f: ZERO for f in FIELDS})
    for det in inf.findall('{*}det'):
        prod = child(det, 'prod')
        imp = child(det, 'imposto')
        key = (val(prod, 'cProd'), val(prod, 'uCom'))
        for f in FIELDS:
            v = val(prod, f) if f in ('qCom', 'vProd', 'vDesc', 'vFrete', 'vSeg', 'vOutro') else ''
            if not v and imp is not None:
                node = imp.find('.//{*}' + f)
                v = node.text if node is not None else ''
            itens[key][f] += dec(v)
    pagamentos = [(val(p, 'tPag'), val(p, 'vPag')) for p in (pag.findall('{*}detPag') if pag is not None else [])]
    return {'chave': inf.attrib.get('Id', '').replace('NFe', ''), 'numero': val(ide, 'nNF'), 'fin': val(ide, 'finNFe'),
            'refs': refs, 'itens': dict(itens), 'total': {f: dec(val(total, f)) for f in TOTAIS}, 'pagamentos': pagamentos}


def _proporcao(orig, dev):
    """Fração devolvida do item (1 = total). None quando a origem não tem quantidade."""
    return dev['qCom'] / orig['qCom'] if orig['qCom'] > 0 else None


def parcial(a, b):
    """Há devolução parcial se algum item voltou em quantidade menor ou deixou de voltar."""
    for k, v in a['itens'].items():
        if k not in b['itens'] or b['itens'][k]['qCom'] < v['qCom']:
            return True
    return False


def comparar(origem, devolucao):
    """Retorna (origem, devolução, linhas, alertas).

    Cada linha: (código, unidade, campo, origem, devolução, esperado, situação), com situação
    'Divergente' (exige correção/esclarecimento) ou 'Informativo' (parcialidade, sem erro).
    """
    a, b = parse(origem), parse(devolucao)
    linhas = []
    for key in sorted(set(a['itens']) | set(b['itens'])):
        cod, un = key
        if key not in b['itens']:
            linhas.append((cod, un, 'Item', 'presente', 'ausente', '', 'Informativo'))
            continue
        if key not in a['itens']:
            linhas.append((cod, un, 'Item', 'ausente', 'presente', '', 'Divergente'))
            continue
        va, vb = a['itens'][key], b['itens'][key]
        r = _proporcao(va, vb)
        if r is None or r > 1:
            linhas.append((cod, un, 'qCom', str(va['qCom']), str(vb['qCom']), str(va['qCom']), 'Divergente'))
            continue
        if r < 1:
            linhas.append((cod, un, 'qCom', str(va['qCom']), str(vb['qCom']), f'{r:.2%} da origem', 'Informativo'))
        for f in VALORES:
            esperado = (va[f] * r).quantize(CENTAVO, rounding=ROUND_HALF_UP)
            if abs(vb[f] - esperado) > TOLERANCIA:
                linhas.append((cod, un, f, str(va[f]), str(vb[f]), str(esperado), 'Divergente'))

    alertas = []
    if a['chave'] not in b['refs']:
        alertas.append('A devolução não referencia a chave da NF-e original.')
    if b['fin'] != '4':
        alertas.append('Finalidade da NF-e de devolução diferente de 4.')
    p = parcial(a, b)
    if p:
        alertas.append('Devolução parcial: valores conferidos pela proporção das quantidades de cada item.')
    elif any(a['total'][f] != b['total'][f] for f in TOTAIS):
        alertas.append('Devolução total com totais diferentes da origem; verificar natureza da devolução e composição dos valores.')
    if a['pagamentos'] != b['pagamentos']:
        alertas.append('Meios/valores de pagamento diferem; a devolução não precisa replicar o financeiro da origem.')
    return a, b, linhas, alertas


def _divergentes(linhas):
    return [x for x in linhas if x[6] == 'Divergente']


def exportar(origem, devolucao, saida):
    a, b, linhas, alertas = comparar(origem, devolucao)
    div = _divergentes(linhas)
    wb = Workbook()
    res = wb.active
    res.title = 'Resumo'
    for r in [('Indicador', 'Resultado'), ('NF-e origem', a['numero']), ('Chave origem', a['chave']),
              ('NF-e devolução', b['numero']), ('Chave devolução', b['chave']),
              ('Referência à origem', 'SIM' if a['chave'] in b['refs'] else 'NÃO'), ('Finalidade devolução', b['fin']),
              ('Tipo', 'PARCIAL' if parcial(a, b) else 'TOTAL'),
              ('Divergências de itens', len(div)), ('Alertas', len(alertas)),
              ('Conclusão', 'SEM DIFERENÇAS DOCUMENTAIS IDENTIFICADAS' if not div and not alertas else 'REQUER ANÁLISE')]:
        res.append(r)
    s = wb.create_sheet('Itens e diferenças')
    s.append(['Código', 'Unidade', 'Campo', 'Origem', 'Devolução', 'Esperado (proporção)', 'Situação'])
    for row in linhas:
        s.append(row)
    s = wb.create_sheet('Totais')
    s.append(['Campo', 'Origem', 'Devolução', 'Diferença'])
    for f in a['total']:
        s.append([f, float(a['total'][f]), float(b['total'][f]), float(a['total'][f] - b['total'][f])])
    s = wb.create_sheet('Referências')
    s.append(['Tipo', 'Chave'])
    s.append(['Origem', a['chave']])
    for r in b['refs']:
        s.append(['Referenciada na devolução', r])
    s = wb.create_sheet('Pagamentos')
    s.append(['Documento', 'tPag', 'vPag'])
    for name, doc in [('Origem', a), ('Devolução', b)]:
        for t, v in doc['pagamentos']:
            s.append([name, t, v])
    s = wb.create_sheet('Alertas')
    s.append(['Alerta / observação'])
    for t in alertas:
        s.append([t])
    for sheet in wb:
        sheet.freeze_panes = 'A2'
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.font = Font(color='FFFFFF', bold=True)
            cell.fill = PatternFill('solid', fgColor='14496C')
        for col in sheet.columns:
            sheet.column_dimensions[col[0].column_letter].width = min(75, max(16, max(len(str(c.value or '')) for c in col) + 2))
    wb.save(saida)
    itens = len(set(a['itens']) | set(b['itens']))
    com_erro = len({(x[0], x[1]) for x in div})
    return {'total': max(1, itens), 'conformes': max(0, itens - com_erro), 'divergencias': len(div), 'revisao': len(alertas),
            'pendencias': [f'{x[0]} ({x[1]}) - {x[2]}: origem {x[3]}, devolução {x[4]}, esperado {x[5]}' for x in div] + alertas}


def gerar_texto_fornecedor(origem, devolucao):
    """Produz minuta documental; não certifica conformidade tributária."""
    a, b, linhas, alertas = comparar(origem, devolucao)
    problemas = []
    if a['chave'] not in b['refs']:
        problemas.append('A chave de acesso da NF-e original não consta nas referências da devolução.')
    if b['fin'] != '4':
        problemas.append('A finalidade da NF-e de devolução não está indicada como 4.')
    for cod, un, campo, orig, dev, esperado, _ in _divergentes(linhas):
        if campo == 'Item':
            problemas.append(f'Produto {cod} (unidade {un}): {"consta na devolução e não na nota original" if orig == "ausente" else "não consta na devolução"}.')
        elif campo == 'qCom':
            problemas.append(f'Produto {cod} (unidade {un}): quantidade devolvida ({dev}) superior à da nota original ({orig}).')
        else:
            problemas.append(f'Produto {cod} (unidade {un}): {campo} na devolução = {dev}; pela proporção da quantidade devolvida o esperado seria {esperado} (nota original = {orig}).')
    p = parcial(a, b)
    if not p and any(a['total'][f] != b['total'][f] for f in TOTAIS):
        for campo, v in a['total'].items():
            if v != b['total'][campo]:
                problemas.append(f'Total {campo}: original {v}; devolução {b["total"][campo]}. Verificar natureza da operação.')
    cab = (f'Assunto: Conferência da NF-e de devolução nº {b["numero"]} — referência à NF-e nº {a["numero"]}\n\nPrezados,\n\n'
           f'Após conferência documental dos XMLs da NF-e original nº {a["numero"]} (chave {a["chave"]}) e da devolução nº {b["numero"]} (chave {b["chave"]}), informamos:\n\n')
    if problemas:
        texto = cab + 'Foram identificados pontos que necessitam de esclarecimento ou correção, conforme aplicável:\n\n'
        texto += '\n'.join(f'{i}. {x}' for i, x in enumerate(problemas, 1))
        texto += '\n\nSolicitamos avaliar os pontos indicados e nos encaminhar os esclarecimentos e, se necessário e legalmente cabível, o documento fiscal corrigido ou o procedimento adequado.\n'
    else:
        texto = cab + 'Não identificamos divergências nos campos documentais confrontados nesta análise. Confirmamos o recebimento dos XMLs e consideramos a conferência documental procedente, sujeita às validações fiscais e operacionais aplicáveis.\n'
    if p:
        texto += '\nObservação: trata-se de devolução parcial; os valores foram conferidos pela proporção das quantidades devolvidas.\n'
    if a['pagamentos'] != b['pagamentos']:
        texto += '\nObservação: as informações de pagamento diferem entre os documentos. Essa diferença, isoladamente, não comprova irregularidade na devolução; avaliar o tratamento financeiro.\n'
    texto += '\nAtenciosamente,\nEquipe Fiscal\n'
    return texto


def exportar_texto(origem, devolucao, saida):
    destino = Path(saida)
    destino.write_text(gerar_texto_fornecedor(origem, devolucao), encoding='utf-8-sig')
    return str(destino)
