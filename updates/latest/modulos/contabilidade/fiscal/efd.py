import re
from decimal import Decimal, InvalidOperation
from datetime import datetime
import xml.etree.ElementTree as ET
from pathlib import Path
from fiscal import c170

NS={'n':'http://www.portalfiscal.inf.br/nfe'}
ZERO=Decimal('0')

def val(el,path,default=''):
    text=el.findtext(path,default=default,namespaces=NS)
    return (text or '').strip()

def num(el,path):
    t=val(el,path,'0')
    try:return Decimal(t)
    except InvalidOperation:raise ValueError('Número inválido no XML: '+path)

def fmt(v):return format(v,'.2f').replace('.',',')
def record(fields):
    f=[str(x) for x in fields]
    if any(any(c in x for c in '|\r\n') for x in f):raise ValueError('Um campo contém barra vertical ou quebra de linha; corrija os dados de origem.')
    return '|'+'|'.join(f)+'|'

def gerar(xml_path, data, part, tipo, cst, cfop, aliquota, movimento, excecoes='', pagamento='1', frete='9'):
    try:datetime.strptime(data,'%d%m%Y')
    except ValueError:raise ValueError('Informe a data de entrada válida no formato DDMMAAAA.')
    if not part or len(part)>60:raise ValueError('Informe o código do participante, que deverá existir no 0150.')
    if not re.fullmatch(r'\d{2}',tipo):raise ValueError('Informe tipo de item com dois dígitos, por exemplo 00.')
    c170.codigos(cst,cfop);regras=c170.excecoes(excecoes)
    if cfop[0] not in '123' or any(v[1][0] not in '123' for v in regras.values()):raise ValueError('Para escrituração de entrada o CFOP deve começar com 1, 2 ou 3.')
    if pagamento not in ('0','1','2','9') or frete not in ('0','1','2','3','4','9'):raise ValueError('Selecione indicadores válidos de pagamento e frete.')
    if movimento not in ('0','1'):raise ValueError('Selecione o indicador de movimentação física.')
    try: aliq=Decimal(aliquota.replace(',','.'))
    except InvalidOperation:raise ValueError('Informe a alíquota de ICMS com vírgula decimal; use 0 se aplicável.')
    if aliq<0 or aliq>100:raise ValueError('Alíquota de ICMS inválida.')
    root=ET.parse(xml_path).getroot();inf=root.find('.//n:infNFe',NS)
    if inf is None:raise ValueError('XML não contém infNFe de uma NF-e.')
    chave=inf.get('Id','').removeprefix('NFe')
    if not re.fullmatch(r'\d{44}',chave):raise ValueError('Chave da NF-e inválida no XML.')
    ide=inf.find('n:ide',NS);emit=inf.find('n:emit',NS);total=inf.find('n:total/n:ICMSTot',NS)
    if ide is None or emit is None or total is None:raise ValueError('XML incompleto: faltam identificação, emitente ou totalização.')
    if val(ide,'n:mod')!='55':raise ValueError('Esta versão trabalha apenas com NF-e modelo 55.')
    dets=inf.findall('n:det',NS)
    if not dets:raise ValueError('Nenhum item encontrado no XML.')
    if set(regras)-{int(x.get('nItem') or val(x,'n:nItem','0')) for x in dets}:raise ValueError('Há uma exceção para uma sequência não encontrada no XML.')
    # Este modelo utiliza parcelas informadas nos itens; não inventa rateios de valores globais.
    parcels=['vProd','vDesc','vFrete','vSeg','vOutro','vIPI','vST','vFCPST','vICMSDeson']
    items=[];cad={};grupos={}
    for d in dets:
        prod=d.find('n:prod',NS);imp=d.find('n:imposto',NS)
        if prod is None or imp is None:raise ValueError('Item sem produto ou informações tributárias.')
        seq=d.get('nItem') or val(d,'n:nItem');codigo=val(prod,'n:cProd');desc=val(prod,'n:xProd');un=val(prod,'n:uCom')
        if not seq.isdigit() or not codigo or not desc or not un:raise ValueError('Item sem sequência, código, descrição ou unidade.')
        icms=imp.find('n:ICMS',NS)
        if icms is None or len(icms)!=1:raise ValueError(f'Item {seq}: ICMS ausente ou incompatível.')
        trib=icms[0];ipi=imp.find('n:IPI',NS)
        def subvalue(parent,name):
            if parent is None:return ZERO
            es=parent.findall('.//n:'+name,NS)
            return sum((Decimal((e.text or '0').strip()) for e in es),ZERO)
        p={k:num(prod,'n:'+k) for k in ['vProd','vDesc','vFrete','vSeg','vOutro']}
        p.update(vIPI=subvalue(ipi,'vIPI'),vST=subvalue(trib,'vICMSST'),vFCPST=subvalue(trib,'vFCPST'),vICMSDeson=subvalue(trib,'vICMSDeson'))
        if subvalue(imp,'vII') or subvalue(imp,'vIPIDevol') or subvalue(trib,'vICMSSTRet') or subvalue(trib,'vICMSMono'):
            raise ValueError(f'Item {seq}: há imposto não suportado neste modelo; revise manualmente.')
        codbar=val(prod,'n:cEAN');codbar='' if codbar.upper() in ('SEM GTIN','') else codbar
        cadas=(codigo,desc,codbar,'',un,tipo,val(prod,'n:NCM'),'','','','',val(prod,'n:CEST'))
        if codigo in cad and cad[codigo]!=cadas:raise ValueError(f'Produto {codigo} aparece com dados cadastrais diferentes. Revise o XML.')
        cad[codigo]=cadas
        ic,cf=regras.get(int(seq),(cst,cfop));q=num(prod,'n:qCom')
        if q<=0:raise ValueError(f'Item {seq}: quantidade inválida.')
        # Valores tributários para crédito zerados por critério selecionado pelo usuário.
        f=c170.MODELO.split('|');f[2:12]=[seq,codigo,desc,format(q,'f').replace('.',','),un,fmt(p['vProd']),fmt(p['vDesc']),movimento,ic,cf];f[12]=''
        items.append(('|'.join(f),p)); key=(ic,cf,fmt(aliq))
        opr=p['vProd']-p['vDesc']+p['vFrete']+p['vSeg']+p['vOutro']+p['vIPI']+p['vST']+p['vFCPST']-p['vICMSDeson']
        grupos[key]=grupos.get(key,ZERO)+opr
    for k in parcels:
        if sum((p[k] for _,p in items),ZERO)!=num(total,'n:'+k):raise ValueError(f'Não foi possível conciliar {k} do total com os itens. Esta versão não faz rateios automáticos; revise o XML.')
    vn=num(total,'n:vNF');soma=sum(grupos.values(),ZERO)
    if soma!=vn:raise ValueError(f'O total dos grupos ({fmt(soma)}) não coincide com vNF ({fmt(vn)}); analise a nota antes de gerar.')
    dt=val(ide,'n:dhEmi')[:10]
    try:dt=datetime.strptime(dt,'%Y-%m-%d').strftime('%d%m%Y')
    except ValueError:raise ValueError('Data de emissão inválida no XML.')
    if not val(ide,'n:nNF').isdigit() or not val(ide,'n:serie').isdigit():raise ValueError('Número ou série ausentes.')
    c100=record(['C100','0','1',part,'55','00',val(ide,'n:serie').zfill(3),val(ide,'n:nNF'),chave,dt,data,fmt(vn),pagamento,fmt(num(total,'n:vDesc')),'0',fmt(num(total,'n:vProd')),frete,fmt(num(total,'n:vFrete')),fmt(num(total,'n:vSeg')),fmt(num(total,'n:vOutro')),'0','0','0','0','0','0','0','0'])
    registros=[record(['0200',*v]) for v in cad.values()]+[c100]+[x for x,p in items]+[record(['C190',ic,cf,al,fmt(v),'0','0','0','0','0','0','']) for (ic,cf,al),v in grupos.items()]
    return registros, {'itens':len(items),'cadastros':len(cad),'documento':fmt(vn),'icms_deson':fmt(num(total,'n:vICMSDeson')),'cnpj':val(emit,'n:CNPJ'),'chave':chave}

def salvar(texto, destino):
    lines=texto.splitlines()
    if not lines:raise ValueError('Não há registros para salvar.')
    lens={'0200':15,'C100':30,'C170':40,'C190':14}
    cont={}
    for i,l in enumerate(lines,1):
        f=l.split('|');reg=f[1] if len(f)>1 else ''
        if reg not in lens or len(f)!=lens[reg] or f[0] or f[-1]:raise ValueError(f'Linha {i}: estrutura inválida para {reg}. Confira as barras e os campos.')
        cont[reg]=cont.get(reg,0)+1
    if any(not cont.get(k) for k in lens):raise ValueError('A visualização deve conter 0200, C100, C170 e C190.')
    Path(destino).write_bytes(('\r\n'.join(lines)+'\r\n').encode('cp1252'))
    return len(lines)
