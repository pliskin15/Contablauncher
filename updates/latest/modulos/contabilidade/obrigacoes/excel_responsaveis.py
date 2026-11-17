"""Importação transacional dos responsáveis (Excel). Só a coluna Responsavel é editável.

O cadastro e a fotografia da exportação ficam no Supabase (obrigacoes/repo.py); a gravação é uma
única função do banco: se algum cadastro mudou desde a prévia, nada é salvo."""
import os
import uuid
import zipfile
from pathlib import Path

COLUMNS=(('ID_Cadastro','id'),('CNPJ','cnpj'),('Filial','branch'),('Empresa','company'),
 ('UF','uf'),('Obrigacao','obligation'),('Etapa','stage'),('Responsavel','owner'),
 ('Prazo_dia','day'),('Meses_apos_competencia','offset'),('Ativa','active'))

EDITAVEIS=('owner','day','offset')     # as demais colunas só identificam o cadastro

def _inteiro(valor,minimo,maximo,erro):
    try:
        numero=float(valor)
        if isinstance(valor,bool) or numero!=int(numero) or not minimo<=int(numero)<=maximo:raise ValueError()
    except (TypeError,ValueError,OverflowError):raise ValueError(erro)
    return int(numero)

def dependency():
    try:
        import openpyxl
        return openpyxl
    except ImportError as e:
        raise ValueError('Recurso Excel requer openpyxl. Execute: py -3 -m pip install openpyxl') from e

def export_catalog(repo,path):
    xl=dependency()
    from openpyxl.styles import Font, PatternFill, Protection, Alignment
    from openpyxl.worksheet.table import Table, TableStyleInfo
    rows=sorted(repo.regras(),key=lambda r:(r['obligation'],r['uf'],r['branch'],r['stage']))
    if not rows:raise ValueError('Nenhum cadastro para exportar.')
    wb=xl.Workbook();ws=wb.active;ws.title='Cadastros'
    ws.append([c for c,k in COLUMNS])
    for row in rows:
        ws.append([row[k] for c,k in COLUMNS])
        for cell in ws[ws.max_row]:
            # Force textual identifiers/names to text even if they begin with =.
            if isinstance(cell.value,str):cell.data_type='s'
        for col in (8,9,10):                      # Responsavel, Prazo_dia, Meses_apos_competencia
            ws.cell(ws.max_row,col).fill=PatternFill('solid',fgColor='E3F3E7')
            ws.cell(ws.max_row,col).font=Font(color='16713B')
            ws.cell(ws.max_row,col).protection=Protection(locked=False)
    for cell in ws[1]:cell.fill=PatternFill('solid',fgColor='184E6E');cell.font=Font(color='FFFFFF',bold=True)
    for letter,width in zip('ABCDEFGHIJK',(14,21,14,57,8,36,28,31,14,26,12)):ws.column_dimensions[letter].width=width
    ws.freeze_panes='H2';ws.auto_filter.ref=ws.dimensions
    tab=Table(displayName='CadastrosFiscais',ref=ws.dimensions);tab.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=True);ws.add_table(tab)
    instructions=wb.create_sheet('Como usar')
    for text in ['Atualização do cadastro','Edite somente as colunas verdes da aba Cadastros: Responsavel, Prazo_dia (1 a 31) e Meses_apos_competencia (0 a 12).',
                 'Pode ordenar e filtrar a tabela. Não altere IDs, CNPJ, obrigação, etapa ou as demais colunas.',
                 'Importe de volta no mesmo banco de onde exportou. É permitido importar somente parte das linhas.',
                 'Linhas ausentes não excluem cadastros. Responsável vazio e linhas duplicadas são recusados.',
                 'A importação altera o cadastro para competências futuras; tarefas já geradas permanecem iguais.',
                 'O sistema mostra uma prévia e só aplica após Salvar alterações.',
                 'Exporte novamente se o cadastro tiver mudado desde esta exportação.']:
        instructions.append([text])
    instructions.column_dimensions['A'].width=115
    token=uuid.uuid4().hex
    meta=wb.create_sheet('_Controle');meta.append(['versao',1]);meta.append(['exportacao',token]);meta.sheet_state='veryHidden'
    path=Path(path);temp=path.with_name(path.stem+'.'+uuid.uuid4().hex+'.tmp.xlsx')
    try:
        wb.save(temp)
        repo.catalogo_salvar(token,rows)
        os.replace(temp,path)
    finally:
        temp.unlink(missing_ok=True);wb.close()
    return len(rows)

def preview_import(repo,path):
    xl=dependency()
    path=Path(path)
    if path.suffix.lower()!='.xlsx':raise ValueError('Selecione um arquivo .xlsx exportado por este programa.')
    if path.stat().st_size>20*1024*1024:raise ValueError('Planilha maior que o limite de 20 MB.')
    with zipfile.ZipFile(path) as z:
        if sum(i.file_size for i in z.infolist())>100*1024*1024:raise ValueError('Conteúdo da planilha excede o limite de leitura.')
    wb=xl.load_workbook(path,read_only=True,data_only=False,keep_links=False)
    try:
        if 'Cadastros' not in wb.sheetnames or '_Controle' not in wb.sheetnames:raise ValueError('Use o Excel exportado em Ver cadastros.')
        token=wb['_Controle']['B2'].value
        snapshot=repo.catalogo_snapshot(token)
        if snapshot is None:raise ValueError('Exportação não reconhecida neste banco. Exporte os cadastros novamente.')
        exported={r['id']:r for r in snapshot}
        atuais={r['id']:r for r in repo.regras()}      # uma única leitura, em vez de uma por linha
        ws=wb['Cadastros'];iterator=ws.iter_rows()
        first=next(iterator,None)
        if first is None:raise ValueError('Planilha vazia.')
        headers=[c.value for c in first]
        expected=[c for c,k in COLUMNS]
        if headers!=expected:raise ValueError('Os cabeçalhos foram alterados. Exporte novamente e edite apenas as colunas verdes.')
        seen=set();changes=[];unchanged=0;read=0
        for line,cells in enumerate(iterator,2):
            if line>30001:raise ValueError('Limite de 30.000 linhas excedido.')
            vals=[c.value for c in cells]
            if all(v is None or v=='' for v in vals):continue
            read+=1
            if any(c.data_type=='f' for c in cells):raise ValueError(f'Linha {line}: não use fórmulas; informe o nome como texto.')
            try:
                ident=int(vals[0])
                if str(vals[0]) not in (str(ident),str(float(ident))):raise ValueError()
            except (ValueError,TypeError,OverflowError):raise ValueError(f'Linha {line}: ID inválido.')
            if ident in seen:raise ValueError(f'Linha {line}: ID {ident} duplicado.')
            seen.add(ident)
            old=exported.get(ident)
            if old is None:raise ValueError(f'Linha {line}: cadastro não pertence à exportação.')
            for index,(title,key) in enumerate(COLUMNS):
                if key in EDITAVEIS:continue
                value=vals[index]
                if key in ('id','day','offset','active'):
                    try:equal=float(value)==float(old[key])
                    except (TypeError,ValueError):equal=False
                elif key=='cnpj':equal=str(value or '').strip().zfill(14)==old[key]
                else:equal=str(value if value is not None else '').strip()==str(old[key]).strip()
                if not equal:raise ValueError(f'Linha {line}: a coluna {title} foi alterada. Edite somente Responsavel, Prazo_dia e Meses_apos_competencia.')
            owner=vals[7]
            if not isinstance(owner,str) or not owner.strip() or len(owner.strip())>150:raise ValueError(f'Linha {line}: informe um responsável de 1 a 150 caracteres.')
            owner=owner.strip()
            day=_inteiro(vals[8],1,31,f'Linha {line}: Prazo_dia deve ser um número inteiro de 1 a 31.')
            offset=_inteiro(vals[9],0,12,f'Linha {line}: Meses_apos_competencia deve ser um número inteiro de 0 a 12.')
            current=atuais.get(ident)
            if current is None or current!=old:raise ValueError(f'Linha {line}: cadastro mudou após a exportação. Exporte novamente para evitar substituir uma alteração recente.')
            if (owner,day,offset)!=(old['owner'],int(old['day']),int(old['offset'])):
                changes.append({'before':old,'owner':owner,'day':day,'offset':offset,'line':line})
            else:unchanged+=1
        if not read:raise ValueError('Nenhum cadastro encontrado.')
        return {'token':token,'changes':changes,'unchanged':unchanged,'read':read}
    finally:wb.close()

def apply_import(repo,preview,actor):
    if not actor.strip():raise ValueError('Usuário não identificado. Saia e entre no sistema novamente.')
    return repo.aplicar_responsaveis(preview['changes'],preview['token'],actor)
