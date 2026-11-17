"""Comparação cadastral de TES por código, preservando filial completa."""
import re
from collections import Counter
from pathlib import Path
from fiscal.leitura import abas, texto

CAMPOS = ['Tipo do TES', 'Calcula ICMS', 'Calcula IPI', 'Cod. Fiscal',
          'Atu.Estoque', 'Gera Dupl.', 'L.Fisc. ICMS', 'Agrega Valor',
          'L.Fiscal IPI', 'Agrega Solid', 'Sit.Trib.ICM', 'Cred.PIS/COF', 'PIS/COFINS']

def codigo(v):
    s=str(v if v is not None else '').strip()
    if re.fullmatch(r'\d+\.0+',s):s=s.split('.')[0]
    if not re.fullmatch(r'\d{1,3}',s):raise ValueError(f'Código de TES inválido: {v!r}')
    return s.zfill(3)

def exibir(v):
    if v is None:return ''
    if isinstance(v,float) and v.is_integer():return str(int(v))
    return str(v).strip()

def normalizar(v,campo):
    s=exibir(v)
    if campo=='Sit.Trib.ICM' and s.isdigit():return s.zfill(2)
    return texto(s)

def carregar(path):
    dados={};fontes=[]
    exigidos=['Filial','Cod. do Tipo',*CAMPOS]
    for aba,linhas in abas(path):
        cab=None;nreg=0
        for n,row in enumerate(linhas,1):
            row=list(row)
            if cab is None:
                h=[texto(v) for v in row]
                if texto('Filial') in h and texto('Cod. do Tipo') in h:
                    ausentes=[k for k in exigidos if texto(k) not in h]
                    if ausentes:raise ValueError(f'{aba}: faltam colunas: '+', '.join(ausentes))
                    cab={k:h.index(texto(k)) for k in exigidos}
                elif n>=80:break
                continue
            if not any(v not in (None,'') for v in row):continue
            if texto(row[cab['Filial']])==texto('Filial'):continue
            try:
                filial=exibir(row[cab['Filial']]).upper()
                if not filial:raise ValueError('Filial em branco')
                tes=codigo(row[cab['Cod. do Tipo']])
                filial_dados=dados.setdefault(filial,{})
                if tes in filial_dados:raise ValueError(f'TES {tes} repetida na filial {filial}; não é possível escolher um cadastro automaticamente')
                filial_dados[tes]={k:exibir(row[cab[k]]) for k in CAMPOS}
                nreg+=1
            except Exception as e:raise ValueError(f'{Path(path).name} / {aba} / linha {n}: {e}') from e
        if cab:fontes.append([Path(path).name,aba,nreg])
    if not dados:raise ValueError('Não encontrei uma tabela com Filial, Cod. do Tipo e os campos de TES.')
    return {'filiais':dados,'fontes':fontes,'arquivo':str(path)}

def comparar_tes(base,referencia,alvos):
    filiais=base['filiais']
    if referencia not in filiais:raise ValueError('Filial de referência não encontrada')
    alvos=list(dict.fromkeys(a for a in alvos if a!=referencia))
    if not alvos:raise ValueError('Selecione pelo menos uma filial para comparar')
    if any(a not in filiais for a in alvos):raise ValueError('Uma filial selecionada não existe no arquivo')
    resumos=[];comparacoes=[];diferencas=[];ausencias=[]
    for alvo in alvos:
        a,b=filiais[referencia],filiais[alvo]
        grupo='Mesmo prefixo '+referencia[:2] if alvo[:2]==referencia[:2] else 'Outros prefixos'
        contador=Counter()
        for tes in sorted(a.keys()|b.keys()):
            if tes not in a:status='Ausente na referência';campos=[]
            elif tes not in b:status='Ausente na comparada';campos=[]
            else:
                campos=[k for k in CAMPOS if normalizar(a[tes][k],k)!=normalizar(b[tes][k],k)]
                status='Divergente' if campos else 'Igual'
            contador[status]+=1
            comparacoes.append([grupo,referencia,alvo,tes,status,len(campos),'; '.join(campos)])
            for k in campos:diferencas.append([grupo,referencia,alvo,tes,k,a[tes][k],b[tes][k]])
            if status.startswith('Ausente'):
                origem=alvo if tes not in a else referencia
                ausencias.append([grupo,referencia,alvo,tes,status,origem,*[filiais[origem][tes][k] for k in CAMPOS]])
        resumos.append([grupo,referencia,alvo,len(a),len(b),contador['Igual'],contador['Divergente'],contador['Ausente na comparada'],contador['Ausente na referência'],sum(r[1]==referencia and r[2]==alvo for r in diferencas)])
    escolhidas=[referencia,*alvos]
    codigos=sorted(set().union(*(filiais[f].keys() for f in escolhidas)))
    matriz=[[tes,*['Presente' if tes in filiais[f] else 'Ausente' for f in escolhidas]] for tes in codigos]
    return {'resumo':resumos,'comparacoes':comparacoes,'diferencas':diferencas,'ausencias':ausencias,'matriz':matriz,'selecionadas':escolhidas,'base':base}

def exportar(dados,path):
    import xlsxwriter
    with xlsxwriter.Workbook(path,{'strings_to_formulas':False,'strings_to_urls':False}) as w:
        header=w.add_format({'bold':True,'bg_color':'#14496C','font_color':'white','text_wrap':True,'valign':'vcenter'})
        def tabela(nome,cab,rows,width=22):
            s=w.add_worksheet(nome);s.freeze_panes(1,0);s.hide_gridlines(2);s.set_column(0,len(cab)-1,width)
            s.write_row(0,0,cab,header);s.set_row(0,32)
            for n,r in enumerate(rows,1):s.write_row(n,0,r)
            if rows:s.autofilter(0,0,len(rows),len(cab)-1)
            return s
        tabela('Resumo',['Grupo','Referência','Comparada','TES referência','TES comparada','Iguais','Divergentes','Faltam na comparada','Só na comparada','Campos diferentes'],dados['resumo'])
        tabela('Comparação',['Grupo','Referência','Comparada','TES','Situação','Campos diferentes','Quais campos'],dados['comparacoes']).set_column('G:G',65)
        tabela('Diferenças',['Grupo','Referência','Comparada','TES','Campo','Valor referência','Valor comparada'],dados['diferencas'])
        tabela('Ausências',['Grupo','Referência','Comparada','TES','Situação','Filial com cadastro',*CAMPOS],dados['ausencias'])
        tabela('Presença',['TES',*dados['selecionadas']],dados['matriz'],18)
        originais=[[f,tes,*[v[k] for k in CAMPOS]] for f in dados['selecionadas'] for tes,v in sorted(dados['base']['filiais'][f].items())]
        tabela('Cadastros',['Filial','TES',*CAMPOS],originais)
        tabela('Leitura',['Arquivo','Aba','Registros'],dados['base']['fontes']).set_column('A:A',65)
        s=w.add_worksheet('Critérios');s.set_column('A:A',115)
        notas=['Comparação por código de TES (Cod. do Tipo), preservando a identificação completa da filial.',
               'Referência: '+dados['selecionadas'][0],
               'Mesmo prefixo: dois caracteres iniciais iguais aos da referência. Outros prefixos: demais filiais selecionadas.',
               'Ausente na comparada: TES existe na referência e falta na outra filial. Ausente na referência: situação inversa.',
               'Diferenças comparam somente os 13 campos solicitados; nenhuma configuração é alterada.',
               'Acentos, maiúsculas e espaços de apresentação são normalizados; Sim/Nao/Näo são comparados pelo texto normalizado.',
               'Sit.Trib.ICM 0 e 00 são equivalentes. Valores vazios continuam distintos de Não/zero.',
               'Diferenças cadastrais entre estados e empresas são apontadas para análise; não indicam automaticamente erro tributário.']
        for i,n in enumerate(notas):s.write(i,0,n)
