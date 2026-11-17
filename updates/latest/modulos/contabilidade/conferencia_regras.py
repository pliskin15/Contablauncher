"""conferencia_regras.py — Conferência Legado x Protheus por filial e CFOP (sem interface).

Protheus = sistema novo (relatório Validação); Legado = sistema anterior (abas por filial).
Diferença = Legado − Protheus. Usado pela tela nova (ui_qt/conferencia.py) e pela antiga
(conferencia_legado_protheus.py) — mesmas regras.
"""
import json
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

from fiscal.leitura import abas, cfop, destino_seguro, filial, texto, valor  # noqa: F401

SEM_CFOP = 'SEM CFOP'


def ler(path):
    totais, nomes, auditoria, pendencias = defaultdict(Decimal), {}, [], []
    aliases = {'f': {'filial'}, 'c': {'codfiscal', 'cfop'}, 'v': {'vlrtotal', 'total'}}
    for aba, iterator in abas(path):
        cab, fixo, qtd = None, None, 0
        for n, row in enumerate(iterator, 1):
            row = list(row)
            if cab is None:
                norm = [texto(x) for x in row]
                for i, x in enumerate(norm[:-1]):
                    if x == 'filial' and row[i+1] not in (None, ''):
                        try: fixo = filial(row[i+1])
                        except ValueError: pass
                found = {k: next((i for i,x in enumerate(norm) if x in a), None) for k,a in aliases.items()}
                if found['c'] is not None and found['v'] is not None and (found['f'] is not None or fixo):
                    cab = found
                elif n > 80: break
                continue
            if not any(x not in (None, '') for x in row): continue
            c = cfop(row[cab['c']])
            if c is None:
                # Ignora apenas cabeçalhos repetidos e totais claramente identificados.
                if texto(row[cab['c']]) in aliases['c'] or any(texto(x).startswith(('total', 'subtotal')) for x in row): continue
                if str(row[cab['c']] or '').strip() == '':
                    c = SEM_CFOP   # mantém o valor no total e registra a linha na aba Pendências
                else:
                    raise ValueError(f'{Path(path).name} / {aba} / linha {n}: CFOP inválido {row[cab["c"]]!r}')
            try:
                original = str(row[cab['f']]).strip() if cab['f'] is not None else fixo
                f = filial(original)
                if f in nomes and nomes[f] != original:
                    raise ValueError(f'Filiais distintas com o mesmo sufixo {f}: {nomes[f]} e {original}')
                nomes[f] = original
                montante = valor(row[cab['v']])
                totais[f,c] += montante
                if c == SEM_CFOP:
                    pendencias.append([Path(path).name, aba, n, original, float(montante), 'CFOP em branco',
                                       json.dumps(row, ensure_ascii=False, default=str)])
                qtd += 1
            except Exception as e: raise ValueError(f'{Path(path).name} / {aba} / linha {n}: {e}') from e
        if cab is not None: auditoria.append([Path(path).name, aba, qtd])
    if not totais: raise ValueError(f'Não encontrei dados com Filial, CFOP/Cod. Fiscal e Total/Vlr.Total em {Path(path).name}')
    # Soma os valores originais e arredonda somente o total do grupo.
    return {k: v.quantize(Decimal('.01'), rounding=ROUND_HALF_UP) for k,v in totais.items()}, nomes, auditoria, pendencias


def comparar(novo, antigo):
    a, nomes, loga, pa = ler(novo)
    b, _, logb, pb = ler(antigo)
    rows = []
    chave = lambda k: (int(k[0]), int(k[1]) if k[1].isdigit() else 9999)
    for f,c in sorted(a.keys() | b.keys(), key=chave):
        x,y = a.get((f,c), Decimal(0)), b.get((f,c), Decimal(0))
        status = 'Ausente no Protheus' if (f,c) not in a else 'Ausente no Legado' if (f,c) not in b else 'OK' if x == y else 'Divergente'
        if c == SEM_CFOP: status = 'Pendente: sem CFOP'
        rows.append([f,c,float(y),float(x),float(y-x),status,nomes.get(f,f)])
    return {'rows':rows,'log':loga+logb,'pendencias':pa+pb,'novo':str(novo),'anterior':str(antigo)}


def resumo(dados):
    """Contagens reais para o histórico do módulo fiscal."""
    rows = dados['rows']
    ok = sum(r[5] == 'OK' for r in rows)
    pend = sum(r[5].startswith('Pendente') for r in rows)
    return {'total': len(rows), 'conformes': ok, 'divergencias': len(rows) - ok - pend, 'revisao': pend,
            'pendencias': [f'Filial {r[0]} / CFOP {r[1]}: {r[5]} (Legado {r[2]:,.2f} x Protheus {r[3]:,.2f})' for r in rows if r[5] != 'OK']}


def excel(dados, destino):
    import xlsxwriter
    with xlsxwriter.Workbook(destino) as w:
        s=w.add_worksheet('Resultado'); s.hide_gridlines(2)
        h=w.add_format({'bold':True,'bg_color':'#002060','font_color':'white','border':1,'align':'center'})
        normal=w.add_format({'border':1,'align':'center'})
        money=w.add_format({'border':1,'num_format':'#,##0.00;[Red]-#,##0.00'})
        red=w.add_format({'border':1,'num_format':'#,##0.00;[Red]-#,##0.00','bg_color':'#FCE4D6'})
        s.set_column('A:A',12);s.set_column('B:B',20);s.set_column('C:C',13);s.set_column('D:E',20);s.set_column('F:F',24)
        s.write_row(0,0,['LEGADO','Soma de TOTAL','PROTHEUS','Soma de Vlr.Total','Diferença','Situação'],h)
        r=1;atual=None
        for f,c,b,a,d,status,nome in dados['rows']:
            if f!=atual:
                s.write_row(r,0,[f,'Soma de TOTAL',nome,'Soma de Vlr.Total','Diferença','Situação'],h);r+=1;atual=f
            s.write(r,0,c if status!='Ausente no Legado' else '',normal)
            s.write_number(r,1,b,money)
            s.write(r,2,c if status!='Ausente no Protheus' else '',normal)
            s.write_number(r,3,a,money)
            s.write_formula(r,4,f'=ROUND(B{r+1}-D{r+1},2)',red if d else money,d)
            s.write(r,5,status,normal);r+=1
        s.write_row(r,0,['TOTAL',sum(x[2] for x in dados['rows']),'TOTAL',sum(x[3] for x in dados['rows'])],h)
        s.write_formula(r,4,f'=ROUND(B{r+1}-D{r+1},2)',money)
        s.freeze_panes(1,0);s.set_landscape();s.fit_to_pages(1,0);s.repeat_rows(0)
        t=w.add_worksheet('Dados agrupados')
        t.write_row(0,0,['Filial','CFOP','Legado','Protheus','Diferença','Situação','Filial Protheus'],h)
        for i,row in enumerate(dados['rows'],1): t.write_row(i,0,row)
        t.autofilter(0,0,len(dados['rows']),6);t.freeze_panes(1,0);t.set_column('A:B',12);t.set_column('C:E',20,money);t.set_column('F:G',24)
        l=w.add_worksheet('Leitura');l.write_row(0,0,['Arquivo','Aba utilizada','Registros somados'],h)
        for i,row in enumerate(dados['log'],1): l.write_row(i,0,row)
        l.set_column('A:A',65);l.set_column('B:C',25)
        l.write(len(dados['log'])+3,0,'Diferença = Legado - Protheus. Ausência é sinalizada mesmo quando o total é zero.')
        l.write(len(dados['log'])+4,0,'Compara totais por filial/CFOP; não valida cada NF-e. Não deduplica nem filtra situação de notas.')
        l.write(len(dados['log'])+5,0,'Linhas com CFOP em branco ficam no grupo SEM CFOP e são listadas na aba Pendências.')
        p=w.add_worksheet('Pendências')
        p.write_row(0,0,['Arquivo','Aba','Linha original','Filial original','Valor','Motivo','Linha original completa (JSON)'],h)
        for i,row in enumerate(dados.get('pendencias',[]),1): p.write_row(i,0,row)
        p.set_column('A:A',60);p.set_column('B:D',18);p.set_column('E:E',20,money);p.set_column('F:F',24);p.set_column('G:G',80)
        p.freeze_panes(1,0)


SITUACOES = ("OK", "Divergente", "Ausente no Protheus", "Ausente no Legado", "Pendente: sem CFOP")


def gerar(protheus, legado, destino):
    """Compara, grava o Excel e registra no histórico do módulo fiscal (auxiliar: nunca impede a conferência)."""
    destino_seguro(destino, [protheus, legado])
    dados = comparar(protheus, legado)
    excel(dados, destino)
    qtd = sum(r[5] != "OK" for r in dados["rows"])
    try:
        from fiscal import historico
        historico.registrar("Legado x Protheus", destino, f"{qtd} grupos com divergência ou pendência", **resumo(dados))
    except Exception:
        pass
    return dados
