"""Triagem por relação textual explicável, sem alterar o cadastro SB1."""
import json
import re
import unicodedata
from pathlib import Path
from fiscal.leitura import abas, texto

def norm(v):
    return re.sub(r'[^a-z0-9]+',' ',unicodedata.normalize('NFKD',str(v or '')).encode('ascii','ignore').decode().lower()).strip()

def conta(v):
    s=str(v if v is not None else '').strip()
    if re.fullmatch(r'\d+\.0+',s):s=s.split('.')[0]
    return re.sub(r'\D','',s)

def formatar(c):
    return f'{c[:3]}.{c[3:5]}.{c[5:]}' if len(c)==8 else c

def controle(path):
    dados={}
    for aba,rs in abas(path):
        grupo='';cab=None
        for n,row in enumerate(rs,1):
            row=list(row);h=[texto(x) for x in row]
            if 'conta' in h and ('descricao' in h or 'descricaoconta' in h):
                cab=(h.index('conta'),h.index('descricao') if 'descricao' in h else h.index('descricaoconta'));continue
            if cab and row[cab[0]] not in (None,''):
                c=conta(row[cab[0]]);desc=str(row[cab[1]] or '').strip()
                if not c or not desc:raise ValueError(f'{aba}, linha {n}: conta/descrição vazia')
            else:
                itens=[str(v).strip() for v in row if v is not None and str(v).strip()]
                if len(itens)!=1:continue
                s=itens[0];m=re.match(r'^(\d{3}\.\d{2}\.\d{3}|\d{8})\s*[—–-]\s*(.+)$',s)
                if not m:
                    if texto(s) not in ('conta','contasporgrupo'):grupo=s
                    continue
                c=conta(m[1]);desc=m[2].strip()
            if c in dados and norm(dados[c]['descricao'])!=norm(desc):raise ValueError(f'Conta {c} repetida com descrições diferentes no controle')
            dados[c]={'descricao':desc,'grupo':grupo,'aba':aba,'linha':n}
    if not dados:raise ValueError('Não encontrei contas no controle. Use Conta + Descricao ou linhas código — descrição.')
    return dados

def produtos(path):
    out=[]
    for aba,rs in abas(path):
        cab=None
        for n,row in enumerate(rs,1):
            row=list(row)
            if cab is None:
                h=[texto(x) for x in row]
                req=['codprodfor','descricao','ctadespesa']
                if all(k in h for k in req):cab={k:h.index(k) for k in req+['codigo','filial'] if k in h}
                elif n>=80:break
                continue
            if not any(v not in (None,'') for v in row):continue
            if texto(row[cab['descricao']])=='descricao':continue
            get=lambda k: row[cab[k]] if k in cab else None
            out.append({'aba':aba,'linha':n,'filial':str(get('filial') or ''),'codigo':str(get('codigo') or ''),'fornecedor':str(get('codprodfor') or ''),'descricao':str(get('descricao') or '').strip(),'conta_original':str(get('ctadespesa') or ''),'conta':conta(get('ctadespesa'))})
    if not out:raise ValueError('SB1 sem dados. Cabeçalhos exigidos: Cod Prod For, Descricao e Cta Despesa.')
    return out

def regras():
    path=Path(__file__).with_name('regras_despesas.json')
    return json.loads(path.read_text(encoding='utf-8'))

GENERICOS=set('despesa despesas gastos gasto servico servicos prestacao prestacoes outros outras geral gerais qualquer natureza consumo material materiais manutencao conservacao conta contas grupo pessoal equipamentos equipamento valor valores tecnico tecnicos tecnica tecnicas administrativo administrativos pagas pago'.split())

def relacao(prod,desc,rs):
    p,c=norm(prod),norm(desc)
    if not p:return False,'Descrição do produto vazia'
    if 'nao dedutive' in c or c in ('outras','bap'):return False,'Conta genérica ou depende de informação não presente na descrição'
    # Não aprova material pela simples menção de informática em um serviço.
    material=any(x in c for x in ('materia','mat de','mat escr','mat escrit'))
    servico=any(x in p for x in ('servico','consultoria','assessoria','suporte','licenciamento','cessao'))
    if material and servico and not any(x in p for x in ('fornecimento de materia','material de','materiais de')):
        return False,'Conta de material/consumo; descrição indica serviço'
    if any(x in c for x in ('pesada','leve')) and not any(x in p for x in ('pesada','leve')):
        return False,'Descrição não identifica linha leve/pesada exigida pela conta'
    if c in ('midia on','midia off'):
        if c=='midia on' and not any(x in p for x in ('online','digital','internet','rede social')):return False,'Descrição não comprova mídia online'
        if c=='midia off' and not any(x in p for x in ('impresso','radio','televis','outdoor')):return False,'Descrição não comprova mídia offline'
    for r in rs:
        if r['tema']=='Assistência e manutenção' and c!='manutencao':continue
        if any(norm(x) in c for x in r['conta']) and any(norm(x) in p for x in r['produto']):
            return True,'Relação por regra: '+r['tema']
    tokens={x for x in c.split() if len(x)>=5 and x not in GENERICOS}
    matches=sorted(x for x in tokens if re.search(r'\b'+re.escape(x)+r'\b',p))
    if matches:return True,'Termos específicos em comum: '+', '.join(matches)
    return False,'Não identificada relação suficiente entre descrição e conta'

def validar(sb1,arquivo_contas):
    cc=controle(arquivo_contas);pp=produtos(sb1);rs=regras();resultado=[]
    for p in pp:
        c=cc.get(p['conta']);ok=False
        if not p['conta']:motivo='Cta Despesa não preenchida'
        elif not c:motivo='Conta não consta no controle fornecido'
        else:ok,motivo=relacao(p['descricao'],c['descricao'],rs)
        resultado.append([p['filial'],p['codigo'],p['fornecedor'],p['descricao'],p['conta_original'],formatar(p['conta']),c['descricao'] if c else '',c['grupo'] if c else '', 'CONTA CORRETA' if ok else 'REVER CONTA',motivo,p['aba'],p['linha']])
    return {'resultado':resultado,'controle':[[formatar(k),v['descricao'],v['grupo'],v['aba'],v['linha']] for k,v in cc.items()], 'sb1':str(sb1),'arquivo_contas':str(arquivo_contas),'regras':rs}

CAB=['Filial','Código interno','Cod Prod For','Descricao','Cta Despesa original','Conta normalizada','Descrição da conta','Grupo da conta','Classificação','Motivo','Aba SB1','Linha SB1']
CRITERIOS=['Relaciona a conta atual do produto com o código do controle; não recomenda nem altera contas automaticamente.',
          'CONTA CORRETA indica relação textual reconhecida por termos específicos ou regras de sinônimos; é triagem cadastral, não validação contábil definitiva.',
          'REVER CONTA indica ausência no controle, conta vazia, descrição insuficiente ou relação não reconhecida.',
          'Regras estão no arquivo regras_despesas.json. Podem ser ampliadas para outros modelos de produto.',
          'Não aprova por palavras genéricas isoladas, como serviço, manutenção ou material. Grupos amplos do controle não são prova de relação.',
          'Conta de material versus descrição de serviço, mídia online/offline e linha leve/pesada exigem informação compatível.',
          'Conta fora do controle é pendência de conferência, não prova de que a conta inexiste no plano contábil.',
          'Todos os registros são preservados, inclusive códigos repetidos e Cod Prod For vazio. Código interno, filial e linha permitem rastrear a origem.']

def exportar(d,path):
    import xlsxwriter
    with xlsxwriter.Workbook(path,{'strings_to_formulas':False,'strings_to_urls':False}) as w:
        h=w.add_format({'bold':True,'bg_color':'#14496C','font_color':'white','text_wrap':True})
        def tab(nome,cab,rows):
            s=w.add_worksheet(nome);s.write_row(0,0,cab,h);s.set_row(0,35);s.set_column(0,len(cab)-1,22);s.freeze_panes(1,0)
            for i,r in enumerate(rows,1):s.write_row(i,0,r)
            if rows:s.autofilter(0,0,len(rows),len(cab)-1)
            return s
        corretas=sum(r[8]=='CONTA CORRETA' for r in d['resultado'])
        tab('Resumo',['Indicador','Quantidade'],[['Produtos',len(d['resultado'])],['CONTA CORRETA',corretas],['REVER CONTA',len(d['resultado'])-corretas]])
        for nome,rows in [('Resultado',d['resultado']),('Rever conta',[r for r in d['resultado'] if r[8]=='REVER CONTA'])]:
            s=tab(nome,CAB,rows);s.set_column('D:D',65);s.set_column('G:H',45);s.set_column('J:J',65)
        tab('Controle',['Conta','Descrição','Grupo','Aba','Linha'],d['controle']).set_column('B:C',55)
        tab('Critérios',['Critério'],[[x] for x in CRITERIOS]).set_column('A:A',115)
        tab('Regras',['Tema','Termos da conta','Termos do produto'],[[r['tema'],'; '.join(r['conta']),'; '.join(r['produto'])] for r in d['regras']]).set_column('B:C',80)
