"""Controle de Obrigações Fiscais — telas (Tkinter).

Interface do módulo "Central Fiscal — Controle de obrigações". Os dados ficam no Supabase
(obrigacoes/repo.py), compartilhados entre os PCs; quem alterou e a função (role) ficam na auditoria.
"""
import os
import tempfile
import tkinter as tk
from pathlib import Path
from tkinter import ttk, filedialog, messagebox

from obrigacoes.regras import (EDIT_STATES, codigos_filial, descricao, escolher_lote, exportar_csv, linhas_dashboard,
                               local_now, matches_filters, month, status_group, summary, today_local)
from obrigacoes.repo import RepoObrigacoes

DLG_BG='#0f1117'; DLG_PANEL='#181c27'   # core.theme BG_APP / CARD_BG


def _janela(dono, titulo, geometria=None, modal=False):
    """Janela auxiliar do módulo já no tema escuro do app, centralizada sobre a janela principal."""
    from core import theme as _tema
    win=tk.Toplevel(dono);win.withdraw();win.title(titulo)
    _tema.apply_theme(win)                       # fundo escuro + estilos ttk (vale também fora do app)
    win.configure(bg=DLG_BG)
    pai=dono.winfo_toplevel();win.transient(pai)
    if geometria:win.geometry(geometria)
    win.update_idletasks()
    w,h=win.winfo_reqwidth(),win.winfo_reqheight()
    if geometria:
        w,h=(int(x) for x in geometria.split('+')[0].split('x'))
    x=pai.winfo_rootx()+max((pai.winfo_width()-w)//2,0);y=pai.winfo_rooty()+max((pai.winfo_height()-h)//3,0)
    win.geometry(f'+{x}+{y}');win.deiconify()
    if modal:win.grab_set()
    return win


class LegacyControl:
    def catalog(self):
        win=_janela(self,'Obrigações cadastradas — rotinas por filial','1150x650')
        query=tk.StringVar()
        bar=ttk.Frame(win);bar.pack(fill='x',padx=10,pady=10)
        ttk.Label(bar,text='Buscar obrigação, filial ou responsável:').pack(side='left')
        ttk.Entry(bar,textvariable=query,width=45).pack(side='left',padx=8)
        cols=('cnpj','branch','uf','obligation','stage','owner','day','offset','active')
        tree=ttk.Treeview(win,columns=cols,show='headings')
        for k,label in zip(cols,('CNPJ','Filial','UF','Obrigação','Etapa','Responsável','Dia interno','Meses após','Ativa')):
            tree.heading(k,text=label);tree.column(k,width=120)
        tree.pack(fill='both',expand=True,padx=10)
        info=ttk.Label(win);info.pack(anchor='w',padx=10,pady=8)
        records={}
        def refresh():
            tree.delete(*tree.get_children());records.clear()
            for r in self.repo.regras():
                if query.get().casefold() not in ' '.join(str(v) for v in r.values()).casefold():continue
                records[str(r['id'])]=r
                tree.insert('','end',iid=str(r['id']),values=[r[k] if k!='active' else ('Sim' if r[k] else 'Não / prazo a conferir') for k in cols])
            info.config(text=f'{len(records)} rotinas. Duplo clique para editar. Alterações valem para competências futuras.')
        def edit(event=None):
            if not tree.selection():return
            r=records[tree.selection()[0]]
            self.form('Editar cadastro',[(k,l) for k,l in [('cnpj','CNPJ (chave)'),('branch','Filial'),('company','Empresa'),('uf','UF'),('obligation','Obrigação (chave)'),('stage','Etapa (chave)'),('owner','Responsável'),('day','Dia interno'),('offset','Meses após competência')]],lambda v:(self.repo.rule(v),refresh()),r)
        ttk.Button(bar,text='Buscar',command=refresh).pack(side='left')
        ttk.Button(bar,text='Editar selecionada',command=edit).pack(side='left',padx=5)
        tools=ttk.Frame(win);tools.pack(fill='x',padx=10,pady=8)
        ttk.Button(tools,text='Exportar cadastros para Excel',command=lambda:self.safe(self.export_owners)).pack(side='left',padx=5)
        ttk.Button(tools,text='Importar responsáveis do Excel',command=lambda:self.safe(lambda:self.import_owners(on_saved=refresh))).pack(side='left',padx=5)
        ttk.Label(tools,text='Edite apenas as colunas verdes (Responsavel, Prazo_dia, Meses_apos_competencia). Alterações valem para novas competências.').pack(side='left',padx=8)
        tree.bind('<Double-1>',edit);refresh()

    def safe(self,fn):
        try:fn()
        except Exception as e:messagebox.showerror('Controle de obrigações',str(e),parent=self)

    def form(self,title,fields,callback,defaults=None,states=False):
        win=_janela(self,title,modal=True)
        variables={};defaults=defaults or {}
        for i,(key,label) in enumerate(fields):
            ttk.Label(win,text=label).grid(row=i,column=0,sticky='w',padx=10,pady=5)
            v=tk.StringVar(value=status_group(str(defaults.get(key,''))) if key=='state' else str(defaults.get(key,'')));variables[key]=v
            if key=='attachment':
                # comprovante: escolhe o arquivo, que sobe para o Supabase (Storage) ao salvar
                widget=ttk.Frame(win)
                ttk.Entry(widget,textvariable=v,width=52,state='readonly').pack(side='left',fill='x',expand=True)
                def escolher(v=v):
                    caminho=filedialog.askopenfilename(parent=win,title='Escolher comprovante')
                    if caminho:v.set(caminho)
                ttk.Button(widget,text='Escolher arquivo…',command=escolher).pack(side='left',padx=(6,0))
                ttk.Button(widget,text='Limpar',command=lambda v=v:v.set('')).pack(side='left',padx=(4,0))
            else:
                widget=ttk.Combobox(win,textvariable=v,values=EDIT_STATES,state='readonly') if key=='state' else ttk.Entry(win,textvariable=v,width=65)
            widget.grid(row=i,column=1,padx=10,pady=5,sticky='ew')
        def save():
            try:callback({k:v.get().strip() for k,v in variables.items()});win.destroy();self.refresh()
            except Exception as e:messagebox.showerror(title,str(e),parent=win)
        ttk.Button(win,text='Salvar',command=save).grid(row=len(fields),column=1,pady=12)

    def new_rule(self):
        self.form('Cadastro de rotina mensal',[(k,l) for k,l in [('cnpj','CNPJ'),('branch','Código da filial'),('company','Empresa'),('uf','UF'),('obligation','Obrigação'),('stage','Etapa'),('owner','Responsável'),('day','Dia do prazo interno (1–31)'),('offset','Meses após a competência (0–12)')]],self.repo.rule,{'day':10,'offset':1})

    def edit(self):
        r=self.selected()
        fields=[('state','Situação'),('done','Conclusão AAAA-MM-DD'),('due','Prazo interno AAAA-MM-DD'),('legal_due','Prazo legal AAAA-MM-DD (opcional)'),('owner','Responsável'),('receipt','Recibo / protocolo'),('ticket','Ticket'),('note','Observação / justificativa'),('attachment','Novo comprovante (opcional — sem arquivo mantém o atual)')]
        def save(v):
            attachment=v.pop('attachment');self.repo.update(r['id'],r['revision'],self.actor.get(),v,attachment)
        self.form('Atualizar tarefa — datas em AAAA-MM-DD',fields,save,r)

    def rectify(self):
        r=self.selected()
        self.form('Registrar retificação', [('delivered','Entrega AAAA-MM-DD'),('receipt','Recibo'),('reason','Motivo')],lambda v:self.repo.rectify(r['id'],v['delivered'],v['receipt'],v['reason'],self.actor.get()))

    def history(self):
        r=self.selected();win=_janela(self,'Histórico e retificações');text=tk.Text(win,width=110,height=28,bg=DLG_PANEL,fg=TEXT,relief='flat',padx=12,pady=10,font=('Consolas',10));text.pack(fill='both',expand=True,padx=10,pady=10)
        for a in self.repo.auditoria(r['id']):
            text.insert('end',f'{a["at"]} | {a["actor"]} ({a["role"] or "função não registrada"}) | {a["action"]}\nAntes: {a["before_json"]}\nDepois: {a["after_json"]}\n\n')
        text.config(state='disabled')

    def export(self):
        path=filedialog.asksaveasfilename(defaultextension='.csv',filetypes=[('CSV','*.csv')])
        if not path:return
        exportar_csv(self.rows,path)

    def backup(self):
        path=filedialog.asksaveasfilename(defaultextension='.json',initialfile=f'backup_obrigacoes_{today_local():%Y%m%d}.json',filetypes=[('JSON','*.json')])
        if path:
            n=self.repo.backup_json(path);messagebox.showinfo('Backup',f'{sum(n.values())} registros gravados em {path}.\nOs comprovantes ficam no Supabase (bucket obrigacoes).')

BG='#0a1924'; PANEL='#142c3c'; HEADER='#184e6e'; EDGE='#537187'; TEXT='#edf5ff'; MUTED='#b7cee1'; ACCENT='#35b6e4'

class Control(tk.Frame):
    """Menu em cartões, páginas de obrigações e edição por seleção explícita."""
    form=LegacyControl.form
    new_rule=LegacyControl.new_rule
    catalog=LegacyControl.catalog
    edit=LegacyControl.edit
    rectify=LegacyControl.rectify
    history=LegacyControl.history
    export=LegacyControl.export
    backup=LegacyControl.backup
    safe=LegacyControl.safe

    def __init__(self,master,usuario=None,repo=None):
        super().__init__(master,bg=BG)
        self.repo=repo or RepoObrigacoes(usuario)
        usuario=self.repo.usuario
        # quem altera vem do login do app (core.auth) — não há mais campo "Usuário" na tela
        self.actor=tk.StringVar(value=usuario.get('username',''))
        self.period=tk.StringVar(value=self.repo.competencia_padrao())
        self.owner=tk.StringVar();self.query=tk.StringVar();self.state=tk.StringVar(value='Todas')
        self.uf=tk.StringVar(value='Todos');self.stage=tk.StringVar(value='Todas')
        self.page=tk.StringVar(value='Menu');self.rows=[];self.timer=None;self.busy=False
        self.obligations=self.repo.obrigacoes()
        style=ttk.Style(self)
        style.configure('Fiscal.Treeview',background=PANEL,fieldbackground=PANEL,foreground=TEXT,rowheight=29,borderwidth=0)
        style.configure('Fiscal.Treeview.Heading',font=('Segoe UI',10,'bold'))
        style.map('Fiscal.Treeview',background=[('selected',HEADER)],foreground=[('selected','white')])
        self.top=tk.Frame(self,bg=BG);self.top.pack(fill='x',padx=18,pady=10)
        self.btn_voltar=self.button(self.top,'‹  Obrigações',lambda:self.navigate('Menu'))
        self.title=tk.Label(self.top,text='Obrigações',bg=BG,fg=TEXT,font=('Segoe UI',15,'bold'));self.title.pack(side='left',padx=(0,24))
        self.label(self.top,'Competência').pack(side='left',padx=5)
        self.period_combo=ttk.Combobox(self.top,textvariable=self.period,width=10,font=('Segoe UI',11))
        self.period_combo.pack(side='left',padx=5);self.atualizar_competencias()
        self.period_combo.bind('<<ComboboxSelected>>',lambda e:self.safe(self.refresh))
        self.period_combo.bind('<Return>',lambda e:self.safe(self.refresh))
        self.button(self.top,'Atualizar',self.refresh).pack(side='left',padx=12)
        self.clock=tk.Label(self.top,bg=BG,fg=MUTED,font=('Segoe UI',9));self.clock.pack(side='right')
        self.content=tk.Frame(self,bg=BG);self.content.pack(fill='both',expand=True,padx=18,pady=(0,12))
        self.menu=tk.Frame(self.content,bg=BG)
        self.work=tk.Frame(self.content,bg=BG)
        self.dash=tk.Frame(self.content,bg=BG)
        self.build_menu();self.build_work();self.build_dashboard()
        self.navigate('Menu');self.timer=self.after(20000,self.poll)
        self.bind('<Destroy>',self.stop_poll,add='+')
    def open_evidence(self):
        r=self.selected()
        if not r['evidence']:raise ValueError('Esta etapa não tem comprovante anexado.')
        destino=Path(tempfile.gettempdir())/'comprovantes_obrigacoes'/r['evidence'];destino.parent.mkdir(exist_ok=True)
        destino.write_bytes(self.repo.baixar_anexo(r['evidence']))
        if os.name=='nt':os.startfile(str(destino))
        else:messagebox.showinfo('Comprovante',str(destino),parent=self)
    def label(self,parent,text,**kw):
        return tk.Label(parent,text=text,bg=kw.pop('bg',BG),fg=kw.pop('fg',TEXT),font=kw.pop('font',('Segoe UI',10)),**kw)
    def button(self,parent,text,command):
        return tk.Button(parent,text=text,command=lambda:self.safe(command),bg=HEADER,fg=TEXT,activebackground='#216487',activeforeground='white',relief='flat',padx=12,pady=7,font=('Segoe UI',10),cursor='hand2')
    def build_menu(self):
        self.label(self.menu,'Selecione uma obrigação para abrir:',fg=MUTED).pack(anchor='w',pady=(4,16))
        canvas=tk.Canvas(self.menu,bg=BG,highlightthickness=0)
        scroll=ttk.Scrollbar(self.menu,orient='vertical',command=canvas.yview)
        scroll.pack(side='right',fill='y');canvas.pack(fill='both',expand=True);canvas.configure(yscrollcommand=scroll.set)
        grid=tk.Frame(canvas,bg=BG);window=canvas.create_window(0,0,window=grid,anchor='nw')
        grid.bind('<Configure>',lambda e:canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.bind('<Configure>',lambda e:canvas.itemconfigure(window,width=e.width))
        for col in range(3):grid.columnconfigure(col,weight=1,uniform='cards')
        self.label(grid,'ACOMPANHAMENTO',fg=ACCENT,font=('Segoe UI',10,'bold')).grid(row=0,column=0,columnspan=3,sticky='w',pady=(4,10))
        items=[('Dashboard','Indicadores mensais, pendências e entregas. Atualização automática a cada 20 s.'),*[(n,self.description(n)) for n in self.obligations]]
        for i,(name,desc) in enumerate(items):
            row,col=divmod(i,3)
            card=tk.Frame(grid,bg=PANEL,highlightbackground=EDGE,highlightthickness=1,height=118,cursor='hand2')
            card.grid(row=row+1,column=col,sticky='nsew',padx=(0,12),pady=(0,12));card.grid_propagate(False)
            a=self.label(card,'▤' if name!='Dashboard' else '▥',bg=PANEL,font=('Segoe UI',17));a.pack(anchor='w',padx=20,pady=(10,0))
            b=self.label(card,name,bg=PANEL,font=('Segoe UI',12,'bold'));b.pack(anchor='w',padx=20,pady=(4,4))
            c=self.label(card,desc,bg=PANEL,fg=MUTED,anchor='w',justify='left',wraplength=350);c.pack(anchor='w',padx=20,pady=(0,8))
            for widget in (card,a,b,c):
                widget.bind('<Button-1>',lambda e,n=name:self.navigate(n))
                widget.bind('<MouseWheel>',lambda e:canvas.yview_scroll(int(-e.delta/120),'units'))
        bottom=tk.Frame(self.menu,bg=BG);bottom.pack(fill='x',pady=12)
        for title,command in [('Ver cadastros',self.catalog),('Cadastrar rotina',self.new_rule),('Gerar competência',self.generate),('Backup',self.backup)]:self.button(bottom,title,command).pack(side='left',padx=(0,8))
    def atualizar_competencias(self):
        """Lista do campo Competência: as competências já geradas no banco (a mais recente primeiro)."""
        self.period_combo.configure(values=self.repo.competencias())
    def description(self,name):
        return descricao(name)
    def build_work(self):
        filters=tk.Frame(self.work,bg=BG);filters.pack(fill='x',pady=(4,10))
        for col in range(4):filters.columnconfigure(col,weight=1)
        for col,(label,var,values,key) in enumerate([
            ('Situação',self.state,('Todas',*EDIT_STATES),'statuscombo'),
            ('Estado (UF)',self.uf,('Todos',),'ufcombo'),
            ('Etapa da obrigação',self.stage,('Todas',),'stagecombo')]):
            box=tk.Frame(filters,bg=BG);box.grid(row=0,column=col,sticky='ew',padx=(0,10),pady=4)
            self.label(box,label).pack(anchor='w')
            combo=ttk.Combobox(box,textvariable=var,values=values,state='readonly',width=24);combo.pack(fill='x',pady=4)
            combo.bind('<<ComboboxSelected>>',lambda e:self.safe(self.refresh));setattr(self,key,combo)
        self.button(filters,'Limpar filtros',self.clear_filters).grid(row=0,column=3,sticky='sew',pady=8)
        for col,(label,var) in enumerate([('Responsável',self.owner),('Buscar filial, CNPJ ou texto',self.query)]):
            box=tk.Frame(filters,bg=BG);box.grid(row=1,column=col,sticky='ew',padx=(0,10),pady=4)
            self.label(box,label).pack(anchor='w');entry=tk.Entry(box,textvariable=var,font=('Segoe UI',10));entry.pack(fill='x',pady=4)
            entry.bind('<Return>',lambda e:self.safe(self.refresh))
        self.button(filters,'Aplicar busca',self.refresh).grid(row=1,column=2,sticky='sew',pady=8,padx=(0,10))
        actions=tk.Frame(self.work,bg=BG);actions.pack(fill='x',pady=(0,8))
        for col in range(3):actions.columnconfigure(col,weight=1)
        for i,(title,command) in enumerate([('Selecionar filiais e atualizar',self.choose_branches),('Editar uma etapa',self.edit),('Histórico',self.history),('Retificação',self.rectify),('Abrir comprovante',self.open_evidence),('Exportar CSV',self.export)]):
            self.button(actions,title,command).grid(row=i//3,column=i%3,sticky='ew',padx=(0,6),pady=3)
        self.work_info=self.label(self.work,'');self.work_info.pack(anchor='w',pady=8)
        self.label(self.work,'Filtre por situação, estado e etapa; depois use Selecionar filiais e atualizar. Somente os registros da prévia serão alterados.',fg=MUTED).pack(anchor='w',pady=(0,8))
        columns=('mark','branch','cnpj','uf','stage','owner','due','state','done','receipt')
        self.tree=self.make_table(self.work,columns,('Selecionar','Filial','CNPJ','UF','Etapa','Responsável','Prazo interno','Situação','Conclusão','Recibo'),True)
        self.tree.column('cnpj',width=160);self.tree.column('stage',width=190);self.tree.column('mark',width=85);self.tree.column('branch',width=65);self.tree.column('uf',width=50)
        self.tree.bind('<Button-1>',self.toggle_row)
        self.tree.bind('<<TreeviewSelect>>',self.update_marks)
        self.tree.bind('<Double-1>',lambda e:self.safe(self.edit))
    def make_table(self,parent,columns,labels,multi=False):
        area=tk.Frame(parent,bg=BG);area.pack(fill='both',expand=True)
        area.rowconfigure(0,weight=1);area.columnconfigure(0,weight=1)
        tree=ttk.Treeview(area,columns=columns,show='headings',selectmode='extended' if multi else 'browse',style='Fiscal.Treeview')
        for k,label in zip(columns,labels):tree.heading(k,text=label);tree.column(k,width=130,minwidth=55)
        tree.grid(row=0,column=0,sticky='nsew')
        vs=ttk.Scrollbar(area,command=tree.yview);vs.grid(row=0,column=1,sticky='ns')
        hs=ttk.Scrollbar(area,orient='horizontal',command=tree.xview);hs.grid(row=1,column=0,sticky='ew')
        tree.configure(yscrollcommand=vs.set,xscrollcommand=hs.set)
        return tree
    def build_dashboard(self):
        self.dash_info=self.label(self.dash,'',font=('Segoe UI',15,'bold'));self.dash_info.pack(anchor='w',pady=12)
        self.label(self.dash,'Obrigações por CNPJ • TXT e entrega SPED são acompanhados separadamente.',fg=MUTED).pack(anchor='w')
        self.chart=tk.Canvas(self.dash,height=310,bg=PANEL,highlightthickness=0);self.chart.pack(fill='x',pady=12)
        cols=('obligation','total','done','open','late','review','pct')
        self.dashboard_tree=self.make_table(self.dash,cols,('Obrigação','Previstas','Concluídas','Abertas','Etapas vencidas','A conferir','Conclusão %'))
        self.dashboard_tree.column('obligation',width=310)
        self.dashboard_tree.bind('<Double-1>',self.open_dashboard)
    def clear_filters(self):
        self.owner.set('');self.query.set('');self.state.set('Todas');self.uf.set('Todos');self.stage.set('Todas');self.refresh()
    def navigate(self,name):
        self.page.set(name);self.query.set('');self.owner.set('');self.state.set('Todas');self.uf.set('Todos');self.stage.set('Todas')
        for panel in (self.menu,self.work,self.dash):panel.pack_forget()
        self.title.config(text='Obrigações' if name=='Menu' else name)
        if name=='Menu':self.btn_voltar.pack_forget()
        else:self.btn_voltar.pack(side='left',padx=(0,14),before=self.title)
        (self.menu if name=='Menu' else self.dash if name=='Dashboard' else self.work).pack(fill='both',expand=True)
        self.refresh()
    def refresh(self):
        if self.busy:return
        month(self.period.get())
        allrows=self.repo.tasks(self.period.get());self.rows=[]
        scoped=[r for r in allrows if r['obligation']==self.page.get()]
        self.ufcombo.configure(values=('Todos',*sorted({r['uf'].strip().upper() for r in scoped if len(r['uf'].strip())==2})))
        self.stagecombo.configure(values=('Todas',*sorted({r['stage'] for r in scoped})))
        for r in allrows:
            if self.page.get() not in ('Menu','Dashboard') and r['obligation']!=self.page.get():continue
            if not matches_filters(r,self.state.get(),self.uf.get(),self.stage.get(),self.owner.get(),self.query.get()):continue
            self.rows.append(r)
        if self.page.get() not in ('Menu','Dashboard'):
            selection=set(self.tree.selection());y=self.tree.yview()
            self.tree.delete(*self.tree.get_children())
            for r in self.rows:
                ident=str(r['id']);display={**r,'state':status_group(r['state'])};self.tree.insert('','end',iid=ident,values=('✓' if ident in selection else '□',*[display[k] for k in ('branch','cnpj','uf','stage','owner','due','state','done','receipt')]))
            kept=[i for i in selection if self.tree.exists(i)]
            if kept:self.tree.selection_set(kept)
            if y:self.tree.yview_moveto(y[0])
            self.tree.heading('done',text='Entrega SPED' if self.page.get().startswith('ENTREGA SPED') else 'Conclusão')
            self.work_info.config(text=f'{len(self.rows)} etapas na competência {self.period.get()} | {sum(r["state"]=="Concluída" for r in self.rows)} concluídas | {len(kept)} selecionadas')
        if self.page.get()=='Dashboard':self.draw_dashboard(allrows)
        self.clock.config(text='Atualizado '+local_now().strftime('%H:%M:%S')+' • Supabase')
    def draw_dashboard(self,rows):
        total,done=summary(rows);pct=100*done/total if total else 0
        self.dash_info.config(text=f'{done} de {total} obrigações concluídas  |  {pct:.1f}%  |  {sum(r["state"]=="Concluída" for r in rows)} etapas concluídas')
        self.dashboard_tree.delete(*self.dashboard_tree.get_children());self.chart.delete('all')
        for i,linha in enumerate(linhas_dashboard(rows)):
            name,n,d,percent=linha['obligation'],linha['total'],linha['done'],linha['pct']
            self.dashboard_tree.insert('','end',values=(name,n,d,linha['open'],linha['late'],linha['review'],f'{percent:.1f}%'))
            y=20+i*22
            self.chart.create_text(16,y,text=name,anchor='w',fill=TEXT,font=('Segoe UI',10))
            self.chart.create_rectangle(330,y-5,650,y+5,fill='#29485b',outline='')
            if percent:self.chart.create_rectangle(330,y-5,330+3.2*percent,y+5,fill='#38c9a1',outline='')
            self.chart.create_text(665,y,text=f'{d}/{n}  •  {percent:.1f}%',anchor='w',fill=TEXT)
    def open_dashboard(self,event=None):
        ids=self.dashboard_tree.selection()
        if ids:self.navigate(self.dashboard_tree.item(ids[0],'values')[0])
    def toggle_row(self,event):
        if self.tree.identify_column(event.x)=='#1':
            ident=self.tree.identify_row(event.y)
            if ident:
                if ident in self.tree.selection():self.tree.selection_remove(ident)
                else:self.tree.selection_add(ident)
            return 'break'
    def update_marks(self,event=None):
        selected=set(self.tree.selection())
        for ident in self.tree.get_children():self.tree.set(ident,'mark','✓' if ident in selected else '□')
    def selected(self):
        ids=self.tree.selection()
        if self.page.get() in ('Menu','Dashboard') or len(ids)!=1:raise ValueError('Selecione uma única etapa na página da obrigação para esta ação.')
        return next(r for r in self.rows if str(r['id'])==ids[0])
    def choose_branches(self):
        if self.page.get() in ('Menu','Dashboard'):raise ValueError('Abra a página de uma obrigação.')
        snapshot=[dict(r) for r in self.rows]
        if not snapshot:raise ValueError('Nenhuma etapa disponível com os filtros atuais.')
        win=_janela(self,'Selecionar filiais e atualizar','1100x720')
        self.label(win,'Seleção limitada aos filtros da página. Confira Estado, CNPJ e etapa antes de atualizar.',bg=DLG_BG).pack(fill='x',pady=10)
        quick=ttk.Frame(win);quick.pack(fill='x',padx=14,pady=6)
        ttk.Label(quick,text='Códigos de filial (ex.: 19, 7, 6):').pack(side='left')
        quickvalue=tk.StringVar()
        ttk.Entry(quick,textvariable=quickvalue,width=35).pack(side='left',padx=8)
        top=tk.Frame(win,bg=DLG_BG);top.pack(fill='x',padx=12)
        branches=sorted({(r['branch'],r['cnpj'],r['company'],r['uf']) for r in snapshot})
        stages=sorted({r['stage'] for r in snapshot})
        previous={str(r['id']) for r in snapshot if str(r['id']) in self.tree.selection()}
        boxes=[]
        for title,items,width in [('Filiais / CNPJ / Empresa / UF',[f'{b} | {c} | {n} | {u}' for b,c,n,u in branches],80),('Etapas',stages,30)]:
            holder=ttk.LabelFrame(top,text=title);holder.pack(side='left',fill='both',expand=True,padx=4)
            box=tk.Listbox(holder,selectmode='multiple',exportselection=False,width=width,height=10)
            for item in items:box.insert('end',item)
            box.pack(side='left',fill='both',expand=True)
            scroll=ttk.Scrollbar(holder,command=box.yview);scroll.pack(side='right',fill='y');box.configure(yscrollcommand=scroll.set);boxes.append(box)
        count=ttk.Label(win,text=f'Filtro: {self.uf.get()} • {self.stage.get()} • {self.state.get()}. Marque filiais e etapas.');count.pack(anchor='w',padx=14,pady=8)
        preview=self.make_table(win,('branch','cnpj','stage','state'),('Filial','CNPJ','Etapa selecionada','Situação atual'))
        chosen=[]
        def update(event=None):
            chosen.clear();selected_branches={(branches[i][0],branches[i][1]) for i in boxes[0].curselection()}
            selected_stages={stages[i] for i in boxes[1].curselection()}
            chosen.extend(escolher_lote(snapshot,selected_branches,selected_stages))
            preview.delete(*preview.get_children())
            for r in chosen:preview.insert('','end',values=(r['branch'],r['cnpj'],r['stage'],r['state']))
            count.config(text=f'{len(selected_branches)} filiais marcadas • {len(selected_stages)} tipos de etapa • {len(chosen)} registros serão editados')
        def mark_codes():
            codes=codigos_filial(quickvalue.get())
            boxes[0].selection_clear(0,'end')
            for i,b in enumerate(branches):
                if (b[0].lstrip('0') or '0') in codes:boxes[0].selection_set(i)
            update()
        ttk.Button(quick,text='Marcar filiais',command=mark_codes).pack(side='left')
        for box in boxes:box.bind('<<ListboxSelect>>',update)
        footer=tk.Frame(win,bg=DLG_BG);footer.pack(fill='x',padx=12,pady=10)
        def select_all():
            for box in boxes:box.selection_set(0,'end')
            update()
        if self.stage.get()!='Todas':
            for i,stage in enumerate(stages):
                if stage==self.stage.get():boxes[1].selection_set(i)
        if previous:
            for i,b in enumerate(branches):
                if any(str(r['id']) in previous and (r['branch'],r['cnpj'])==(b[0],b[1]) for r in snapshot):boxes[0].selection_set(i)
            for i,stage in enumerate(stages):
                if any(str(r['id']) in previous and r['stage']==stage for r in snapshot):boxes[1].selection_set(i)
        update()
        self.button(footer,'Selecionar todas as filiais e etapas',select_all).pack(side='left',padx=5)
        def proceed():
            if not chosen:raise ValueError('Marque filiais e etapas antes de continuar.')
            snapshots=[dict(r) for r in chosen];win.destroy();self.batch(snapshots)
        self.button(footer,'Editar as etapas selecionadas',proceed).pack(side='right',padx=5)
    def batch(self,snapshots=None):
        if snapshots is None:
            ids=set(self.tree.selection());snapshots=[dict(r) for r in self.rows if str(r['id']) in ids]
        if not snapshots:raise ValueError('Use Selecionar filiais e atualizar.')
        win=_janela(self,'Editar em lote — revisão antes de salvar','1000x650',modal=True)
        ttk.Label(win,text=f'{len(snapshots)} etapas de {len({(r["branch"],r["cnpj"]) for r in snapshots})} filiais / CNPJs',font=('Segoe UI',13,'bold')).pack(anchor='w',padx=14,pady=12)
        table=self.make_table(win,('branch','cnpj','stage','state'),('Filial','CNPJ','Etapa','Situação atual'))
        for r in snapshots:table.insert('','end',values=(r['branch'],r['cnpj'],r['stage'],r['state']))
        fields=ttk.Frame(win);fields.pack(fill='x',padx=14,pady=10)
        values={}
        for i,(k,label,default) in enumerate([('state','Nova situação','Concluída'),('done','Data de conclusão AAAA-MM-DD',today_local().isoformat()),('owner','Responsável (vazio = manter cada um)',''),('ticket','Ticket comum (opcional)',''),('note','Observação acrescentada a cada registro','')]):
            ttk.Label(fields,text=label).grid(row=i,column=0,sticky='w',pady=3)
            values[k]=tk.StringVar(value=default)
            widget=ttk.Combobox(fields,textvariable=values[k],values=EDIT_STATES,state='readonly',width=60) if k=='state' else ttk.Entry(fields,textvariable=values[k],width=63)
            widget.grid(row=i,column=1,sticky='ew',padx=8,pady=3)
        def state_changed(*args):
            if values['state'].get()!='Concluída':values['done'].set('')
            elif not values['done'].get():values['done'].set(today_local().isoformat())
        values['state'].trace_add('write',state_changed)
        ttk.Label(win,text='Recibos e comprovantes individuais são preservados. Nenhuma etapa fora desta lista será alterada.').pack(anchor='w',padx=14)
        def save():
            v={k:var.get().strip() for k,var in values.items()}
            n=self.repo.update_batch(snapshots,self.actor.get(),**v)
            win.destroy();self.refresh();messagebox.showinfo('Lote salvo',f'{n} etapas atualizadas em uma única operação.',parent=self)
        self.button(win,'Salvar todas as etapas da lista',save).pack(anchor='e',padx=14,pady=12)
    def export_owners(self):
        from obrigacoes.excel_responsaveis import export_catalog
        path=filedialog.asksaveasfilename(parent=self,defaultextension='.xlsx',initialfile='Cadastros_Responsaveis.xlsx',filetypes=[('Excel','*.xlsx')])
        if not path:return
        n=export_catalog(self.repo,path)
        messagebox.showinfo('Excel exportado',f'{n} cadastros exportados. Edite somente as colunas verdes (Responsavel, Prazo_dia e Meses_apos_competencia) e importe novamente.',parent=self)
    def import_owners(self,on_saved=None):
        from obrigacoes.excel_responsaveis import preview_import,apply_import
        if not self.actor.get().strip():raise ValueError('Usuário não identificado. Saia e entre no sistema novamente.')
        path=filedialog.askopenfilename(parent=self,filetypes=[('Excel exportado pelo programa','*.xlsx')])
        if not path:return
        preview=preview_import(self.repo,path)
        if not preview['changes']:
            messagebox.showinfo('Sem alterações',f'{preview["unchanged"]} cadastros conferidos; nenhuma alteração encontrada.',parent=self)
            if on_saved:on_saved()
            return
        win=_janela(self,'Revisar alterações do cadastro','1300x650',modal=True)
        ttk.Label(win,text=f'{len(preview["changes"])} cadastros serão alterados. {preview["unchanged"]} cadastros sem alteração.',font=('Segoe UI',12,'bold')).pack(anchor='w',padx=12,pady=12)
        ttk.Label(win,text='Somente o cadastro será atualizado. Competências já geradas, entregas, prazos e comprovantes serão preservados.').pack(anchor='w',padx=12,pady=6)
        table=self.make_table(win,('branch','cnpj','obligation','stage','old','new','day','offset'),('Filial','CNPJ','Obrigação','Etapa','Responsável atual','Novo responsável','Prazo (dia)','Meses após competência'))
        table.column('obligation',width=230);table.column('cnpj',width=150);table.column('day',width=130);table.column('offset',width=170)
        for item in preview['changes']:
            r=item['before']
            table.insert('','end',values=(r['branch'],r['cnpj'],r['obligation'],r['stage'],r['owner'],item['owner'],
                                          f"{int(r['day'])} → {item['day']}" if int(r['day'])!=item['day'] else item['day'],
                                          f"{int(r['offset'])} → {item['offset']}" if int(r['offset'])!=item['offset'] else item['offset']))
        def save():
            n=apply_import(self.repo,preview,self.actor.get());win.destroy();self.refresh()
            messagebox.showinfo('Importação concluída',f'{n} cadastros atualizados para as próximas competências.',parent=self)
            if on_saved:on_saved()
        bar=ttk.Frame(win);bar.pack(fill='x',padx=12,pady=12)
        ttk.Button(bar,text='Cancelar',command=win.destroy).pack(side='left')
        ttk.Button(bar,text='Salvar alterações do cadastro',command=lambda:self.safe(save)).pack(side='right')
    def generate(self):
        if not self.actor.get().strip():raise ValueError('Usuário não identificado. Saia e entre no sistema novamente.')
        period=self.period.get();month(period)
        win=_janela(self,'Gerar nova competência',modal=True)
        ttk.Label(win,text=f'Competência: {period}',font=('Segoe UI',13,'bold')).pack(padx=25,pady=15)
        ttk.Label(win,text='Use os responsáveis do cadastro ou importe um Excel atualizado antes de gerar.').pack(padx=25,pady=8)
        ttk.Label(win,text='Tarefas já existentes não terão seus responsáveis substituídos.').pack(padx=25,pady=8)
        def create():
            n=self.repo.generate(period,self.actor.get());self.atualizar_competencias();self.refresh()
            messagebox.showinfo('Competência',f'{n} etapas geradas com os responsáveis atuais. As existentes foram preservadas.',parent=self)
        def current():win.destroy();create()
        def imported():win.destroy();self.import_owners(on_saved=create)
        ttk.Button(win,text='Gerar com os responsáveis do cadastro',command=lambda:self.safe(current)).pack(fill='x',padx=25,pady=8)
        ttk.Button(win,text='Importar Excel de responsáveis e gerar',command=lambda:self.safe(imported)).pack(fill='x',padx=25,pady=8)
        ttk.Button(win,text='Cancelar',command=win.destroy).pack(pady=12)
    def poll(self):
        try:
            month(self.period.get())
            if self.page.get()!='Menu':self.refresh()
        except Exception:pass
        if self.winfo_exists():self.timer=self.after(20000,self.poll)
    def stop_poll(self,event):
        if event.widget is self and self.timer:self.after_cancel(self.timer);self.timer=None

def abrir_modulo(parent=None,usuario=None,on_close=None):
    """Abre o módulo. `usuario` é o dict da sessão (core.auth); `on_close(janela)` fecha pelo menu."""
    root=tk.Toplevel(parent) if parent is not None else tk.Tk()
    root.title('Controle de Obrigações Fiscais');root.geometry('1450x850');root.minsize(1050,650)
    try:frame=Control(root,usuario)
    except Exception as e:
        messagebox.showerror('Não foi possível abrir',str(e),parent=root);root.destroy();return None
    frame.pack(fill='both',expand=True)
    root.protocol('WM_DELETE_WINDOW',(lambda:on_close(root)) if on_close else root.destroy)
    if parent is None:root.mainloop()
    return frame

if __name__=='__main__':   # teste isolado, com login
    import sys
    sys.path.insert(0,str(Path(__file__).resolve().parent.parent))
    from core import login
    _raiz=tk.Tk();_raiz.withdraw()
    _usuario=login.exigir_login(_raiz)
    if _usuario:
        _raiz.destroy();abrir_modulo(None,_usuario)
