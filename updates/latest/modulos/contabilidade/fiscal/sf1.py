"""Importação SF1 para SQLite; preserva identificadores e histórico de importações."""
import csv
import hashlib
import re
import sqlite3
from collections import Counter
from datetime import datetime
from pathlib import Path
from fiscal.historico import sessao

RESPONSAVEIS = {
    '01MT026':'RAFAELA', '01MA091':'RAFAELA',
    '01PA027':'GUILHERME', '01PA064':'GUILHERME', '01PA062':'RODRIGO',
    '02AM023':'RODRIGO', '05AM074':'GUILHERME', '01AM028':'RAFAELA',
    '07AP076':'GUILHERME', '01AP075':'GUILHERME', '03AP092':'RAFAELA',
    '04RR054':'RODRIGO', '06RR096':'RODRIGO', '01RR029':'RODRIGO', '01RR093':'RODRIGO',
}

def cadastro_responsaveis():
    init_db()
    with sessao() as db:
        return db.execute('SELECT filial,responsavel FROM sf1_responsaveis ORDER BY responsavel,filial').fetchall()

def _cabecalho_normalizado(texto):
    import unicodedata
    return re.sub(r'[^a-z0-9]', '', ''.join(c for c in unicodedata.normalize('NFKD', texto.lower()) if not unicodedata.combining(c)))

# Apenas campos que identificam explicitamente o autor da classificação.
COLUNAS_CLASSIFICADOR = ('Classificado por', 'Classificador', 'Usuario classificacao',
                         'Usuario de classificacao', 'Responsavel classificacao')

REQUIRED = ['Filial','Numero','Serie','Espec.Docum.','Dt. Receb.','Hora','Chave NFe']

def init_db():
    with sessao() as db:
        db.execute('''CREATE TABLE IF NOT EXISTS sf1_importacoes(id INTEGER PRIMARY KEY AUTOINCREMENT, nome TEXT NOT NULL, caminho TEXT NOT NULL, hash_sha256 TEXT NOT NULL, importado_em TEXT NOT NULL DEFAULT (datetime('now','localtime')), total INTEGER NOT NULL DEFAULT 0, invalidos INTEGER NOT NULL DEFAULT 0)''')
        db.execute('''CREATE TABLE IF NOT EXISTS sf1_notas(id INTEGER PRIMARY KEY, importacao_id INTEGER NOT NULL, linha INTEGER NOT NULL, filial TEXT, numero TEXT, serie TEXT, especie TEXT, dt_receb TEXT, hora TEXT, chave_nfe TEXT, chave_valida INTEGER NOT NULL DEFAULT 0, FOREIGN KEY(importacao_id) REFERENCES sf1_importacoes(id))''')
        db.execute('CREATE TABLE IF NOT EXISTS sf1_responsaveis(filial TEXT PRIMARY KEY, responsavel TEXT NOT NULL)')
        db.executemany('INSERT OR IGNORE INTO sf1_responsaveis(filial,responsavel) VALUES(?,?)', RESPONSAVEIS.items())
        colunas={r[1] for r in db.execute('PRAGMA table_info(sf1_notas)')}
        if 'classificador' not in colunas:
            db.execute("ALTER TABLE sf1_notas ADD COLUMN classificador TEXT NOT NULL DEFAULT ''")
        colunas_importacao={r[1] for r in db.execute('PRAGMA table_info(sf1_importacoes)')}
        if 'ignoradas' not in colunas_importacao:
            db.execute('ALTER TABLE sf1_importacoes ADD COLUMN ignoradas INTEGER NOT NULL DEFAULT 0')
        db.execute('CREATE INDEX IF NOT EXISTS idx_sf1_filtros ON sf1_notas(importacao_id,dt_receb,filial,especie)')
        db.execute('CREATE INDEX IF NOT EXISTS idx_sf1_hora ON sf1_notas(importacao_id,hora)')

def normalizar_data(valor):
    valor=valor.strip()
    for formato in ('%d/%m/%Y','%Y-%m-%d','%d/%m/%y'):
        try:return datetime.strptime(valor,formato).date().isoformat()
        except ValueError:pass
    return ''

def normalizar_hora(valor):
    valor=valor.strip()
    for formato in ('%H:%M:%S','%H:%M'):
        try:return datetime.strptime(valor,formato).strftime('%H:%M:%S')
        except ValueError:pass
    return ''

def detectar_encoding(caminho):
    with open(caminho,'rb') as f:amostra=f.read(300000)
    for encoding in ('utf-8-sig','cp1252'):
        try:amostra.decode(encoding);return encoding
        except UnicodeDecodeError:pass
    return 'latin1'

def importar(caminho):
    init_db()
    caminho=Path(caminho)
    digest=hashlib.sha256()
    with caminho.open('rb') as f:
        for bloco in iter(lambda:f.read(1024*1024),b''):digest.update(bloco)
    with sessao() as db:
        db.execute('BEGIN IMMEDIATE')
        cur=db.execute('INSERT INTO sf1_importacoes(nome,caminho,hash_sha256) VALUES(?,?,?)',(caminho.name,str(caminho),digest.hexdigest()))
        imp_id=cur.lastrowid
        count=invalidos=ignoradas=0;batch=[]
        permitidas={r[0] for r in db.execute('SELECT filial FROM sf1_responsaveis')}
        with caminho.open('r',encoding=detectar_encoding(caminho),newline='',errors='replace') as f:
            leitor=csv.reader(f,delimiter=';')
            cabecalho=None
            for linha,row in enumerate(leitor,1):
                nomes=[v.strip().lstrip('\ufeff').lower() for v in row]
                if 'filial' in nomes and 'numero' in nomes and 'dt. receb.' in nomes and 'espec.docum.' in nomes:
                    cabecalho={v.strip().lstrip('\ufeff').lower():i for i,v in enumerate(row)};break
                if linha>=100:break
            if cabecalho is None:raise ValueError('Cabeçalho SF1 não encontrado nas primeiras 100 linhas.')
            ausentes=[x for x in REQUIRED if x.lower() not in cabecalho]
            if ausentes:raise ValueError('Colunas SF1 ausentes: '+', '.join(ausentes))
            indices_classificador={_cabecalho_normalizado(n):i for n,i in cabecalho.items()}
            indice_classificador=next((indices_classificador[n] for n in map(_cabecalho_normalizado,COLUNAS_CLASSIFICADOR) if n in indices_classificador),None)
            def campo(row,nome):
                i=cabecalho[nome.lower()]
                return row[i].strip() if i<len(row) else ''
            for linha,row in enumerate(leitor,linha+1):
                if not any(x.strip() for x in row):continue
                filial=campo(row,'Filial').upper();numero=campo(row,'Numero')
                if not filial or not numero:continue
                if filial not in permitidas:
                    ignoradas+=1
                    continue
                classificador=row[indice_classificador].strip() if indice_classificador is not None and indice_classificador<len(row) else ''
                data=normalizar_data(campo(row,'Dt. Receb.'))
                hora=normalizar_hora(campo(row,'Hora'))
                chave=campo(row,'Chave NFe')
                chave_ok=int(bool(re.fullmatch(r'\d{44}',chave)))
                if not data or not hora:invalidos+=1
                batch.append((imp_id,linha,filial,numero,campo(row,'Serie'),campo(row,'Espec.Docum.'),data,hora,chave,chave_ok,classificador))
                count+=1
                if len(batch)>=2000:
                    db.executemany('INSERT INTO sf1_notas(importacao_id,linha,filial,numero,serie,especie,dt_receb,hora,chave_nfe,chave_valida,classificador) VALUES(?,?,?,?,?,?,?,?,?,?,?)',batch);batch=[]
            if batch:db.executemany('INSERT INTO sf1_notas(importacao_id,linha,filial,numero,serie,especie,dt_receb,hora,chave_nfe,chave_valida,classificador) VALUES(?,?,?,?,?,?,?,?,?,?,?)',batch)
        db.execute('UPDATE sf1_importacoes SET total=?,invalidos=?,ignoradas=? WHERE id=?',(count,invalidos,ignoradas,imp_id))
    return imp_id,count,invalidos

def importacoes():
    init_db()
    with sessao() as db:return db.execute("SELECT id,nome,importado_em,(SELECT count(*) FROM sf1_notas n WHERE n.importacao_id=sf1_importacoes.id AND n.filial IN (SELECT filial FROM sf1_responsaveis)),(SELECT count(*) FROM sf1_notas n WHERE n.importacao_id=sf1_importacoes.id AND n.filial IN (SELECT filial FROM sf1_responsaveis) AND (n.dt_receb='' OR n.hora='')) FROM sf1_importacoes ORDER BY id DESC").fetchall()

def filtros(importacao_id,responsavel='Todos'):
    where,args=where_filtros(importacao_id,responsavel=responsavel)
    with sessao() as db:
        filiais=[r[0] for r in db.execute('SELECT DISTINCT filial FROM sf1_notas'+where+' ORDER BY filial',args)]
        especies=[r[0] for r in db.execute('SELECT DISTINCT especie FROM sf1_notas'+where+' ORDER BY especie',args)]
        meses=[r[0] for r in db.execute("SELECT DISTINCT substr(dt_receb,1,7) FROM sf1_notas"+where+" AND dt_receb!='' ORDER BY 1 DESC",args)]
    return filiais,especies,meses

def where_filtros(importacao_id,filial='Todas',especie='Todas',mes='Todos',responsavel='Todos'):
    where=['importacao_id=?','filial IN (SELECT filial FROM sf1_responsaveis)'];args=[importacao_id]
    if responsavel!='Todos':
        where.append('filial IN (SELECT filial FROM sf1_responsaveis WHERE responsavel=?)');args.append(responsavel)
    if filial!='Todas':where.append('filial=?');args.append(filial)
    if especie!='Todas':where.append('especie=?');args.append(especie)
    if mes!='Todos':where.append('dt_receb LIKE ?');args.append(mes+'%')
    return ' WHERE '+' AND '.join(where),args

def resumo(importacao_id,filial='Todas',especie='Todas',mes='Todos',responsavel='Todos'):
    where,args=where_filtros(importacao_id,filial,especie,mes,responsavel)
    with sessao() as db:
        total=db.execute('SELECT count(*) FROM sf1_notas'+where,args).fetchone()[0]
        sem_data=db.execute("SELECT count(*) FROM sf1_notas"+where+" AND (dt_receb='' OR hora='')",args).fetchone()[0]
        por_dia=db.execute('SELECT dt_receb,count(*) FROM sf1_notas'+where+" AND dt_receb!='' GROUP BY dt_receb ORDER BY dt_receb",args).fetchall()
        por_hora=db.execute('SELECT dt_receb,substr(hora,1,2),count(*) FROM sf1_notas'+where+" AND dt_receb!='' AND hora!='' GROUP BY dt_receb,substr(hora,1,2) ORDER BY dt_receb,substr(hora,1,2)",args).fetchall()
        por_filial=db.execute('SELECT filial,count(*) FROM sf1_notas'+where+' GROUP BY filial ORDER BY count(*) DESC',args).fetchall()
        por_especie=db.execute('SELECT especie,count(*) FROM sf1_notas'+where+' GROUP BY especie ORDER BY count(*) DESC',args).fetchall()
    return dict(total=total,sem_data_hora=sem_data,por_dia=por_dia,por_hora=por_hora,por_filial=por_filial,por_especie=por_especie)

def notas(importacao_id,filial='Todas',especie='Todas',mes='Todos',limite=500,offset=0,dia=None,responsavel='Todos'):
    where,args=where_filtros(importacao_id,filial,especie,mes,responsavel)
    if dia:
        where+=' AND dt_receb=?';args.append(dia)
    with sessao() as db:return db.execute('SELECT filial,numero,serie,dt_receb,hora,especie,chave_nfe,(SELECT responsavel FROM sf1_responsaveis r WHERE r.filial=sf1_notas.filial),COALESCE(NULLIF(classificador,\'\'),\'Não informado no CSV\'),chave_valida FROM sf1_notas'+where+' ORDER BY dt_receb DESC,hora DESC,filial,numero LIMIT ? OFFSET ?',args+[limite,offset]).fetchall()

def exportar_csv(destino,importacao_id,filial='Todas',especie='Todas',mes='Todos',responsavel='Todos'):
    where,args=where_filtros(importacao_id,filial,especie,mes,responsavel)
    with sessao() as db,open(destino,'w',encoding='utf-8-sig',newline='') as f:
        w=csv.writer(f,delimiter=';');w.writerow(['Filial','Numero','Serie','Dt. Receb.','Hora','Espec.Docum.','Chave NFe','Responsavel pela filial','Classificado por (CSV)','Chave com 44 dígitos'])
        cur=db.execute('SELECT filial,numero,serie,dt_receb,hora,especie,chave_nfe,(SELECT responsavel FROM sf1_responsaveis r WHERE r.filial=sf1_notas.filial),COALESCE(NULLIF(classificador,\'\'),\'Não informado no CSV\'),chave_valida FROM sf1_notas'+where+' ORDER BY dt_receb,hora,filial,numero',args)
        for row in cur:w.writerow(row)


def estatisticas_importacao(importacao_id):
    with sessao() as db:
        return db.execute('SELECT total,invalidos,ignoradas FROM sf1_importacoes WHERE id=?',(importacao_id,)).fetchone()
