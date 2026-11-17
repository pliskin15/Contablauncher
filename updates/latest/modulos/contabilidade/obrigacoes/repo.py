"""Acesso aos dados do Controle de Obrigações — Supabase (compartilhado entre os PCs).

Tabelas e funções: tools/supabase_obrigacoes.sql. Tudo que altera várias linhas, ou confere a
"revisão" para evitar edição simultânea, roda numa função (RPC) do banco, numa única transação.
A função (role) do usuário logado vai junto de cada alteração e fica na auditoria.
"""
import json
import mimetypes
import uuid
from pathlib import Path

from core import auth
from obrigacoes.regras import STATES, iso, month, today_local

BUCKET = 'obrigacoes'
_PAGINA = 1000          # limite de linhas por requisição do PostgREST


def _msg_erro(e):
    """Texto do erro vindo do Postgres (RAISE EXCEPTION) ou do PostgREST."""
    m = getattr(e, 'message', None)
    if not m and e.args and isinstance(e.args[0], dict):
        m = e.args[0].get('message')
    return str(m or e)


def para_ui(regra):
    """Linha de obrig_regras como a tela espera ('offset', e não 'offset_months')."""
    r = dict(regra)
    r['offset'] = r.pop('offset_months')
    return r


def para_banco(regra):
    r = dict(regra)
    if 'offset' in r:
        r['offset_months'] = r.pop('offset')
    return r


class RepoObrigacoes:
    def __init__(self, usuario=None, cliente=None):
        self.usuario = auth.usuario_publico(usuario)
        self.role = self.usuario.get('role') or None
        if cliente is None:
            from core.supabase_config import supabase as cliente
        self.sb = cliente

    # ---------- infraestrutura
    def _rpc(self, nome, **args):
        try:
            return self.sb.rpc(nome, args).execute().data
        except Exception as e:
            if e.__class__.__name__ == 'APIError':
                raise ValueError(_msg_erro(e)) from e
            raise

    def _todas(self, consulta):
        """Todas as linhas de uma consulta, em páginas (o PostgREST devolve no máximo 1000 por vez)."""
        linhas, ini = [], 0
        while True:
            lote = consulta().range(ini, ini + _PAGINA - 1).execute().data or []
            linhas += lote
            if len(lote) < _PAGINA:
                return linhas
            ini += _PAGINA

    # ---------- cadastro (regras)
    def rule(self, values):
        cnpj = ''.join(c for c in values['cnpj'] if c.isdigit())
        if len(cnpj) != 14:
            raise ValueError('Informe o CNPJ com 14 dígitos.')
        values = {**values, 'cnpj': cnpj, 'day': int(values['day']), 'offset': int(values['offset'])}
        if any(not str(v).strip() for v in values.values()):
            raise ValueError('Preencha todos os campos.')
        if not 1 <= values['day'] <= 31:
            raise ValueError('O dia do prazo deve estar entre 1 e 31.')
        if not 0 <= values['offset'] <= 12:
            raise ValueError('Os meses após a competência devem estar entre 0 e 12.')
        campos = ('cnpj', 'branch', 'company', 'uf', 'obligation', 'stage', 'owner', 'day')
        linha = {k: values[k] for k in campos}
        linha.update(offset_months=values['offset'], active=1)
        self.sb.table('obrig_regras').upsert(linha, on_conflict='cnpj,obligation,stage').execute()

    def regras(self):
        linhas = self._todas(lambda: self.sb.table('obrig_regras').select('*').order('id'))
        return sorted((para_ui(r) for r in linhas), key=lambda r: (r['obligation'], r['branch'], r['stage']))

    def regra(self, ident):
        r = self.sb.table('obrig_regras').select('*').eq('id', ident).limit(1).execute().data
        return para_ui(r[0]) if r else None

    def obrigacoes(self):
        return sorted(self._rpc('obrig_lista_obrigacoes') or [])

    # ---------- tarefas
    def generate(self, period, actor):
        month(period)
        return self._rpc('obrig_gerar_competencia', p_period=period, p_actor=actor, p_role=self.role)

    def _competencia_extrema(self, desc):
        r = self.sb.table('obrig_tarefas').select('period').order('period', desc=desc).limit(1).execute().data
        return r[0]['period'] if r else None

    def competencias(self):
        """Competências (AAAA-MM) já geradas, da mais recente para a mais antiga (meses sem tarefas inclusos)."""
        ultima, primeira = self._competencia_extrema(True), self._competencia_extrema(False)
        if not ultima:
            return []
        (a, m), (a0, m0) = month(ultima), month(primeira)
        lista = []
        while (a, m) >= (a0, m0):
            lista.append(f'{a:04d}-{m:02d}')
            a, m = (a - 1, 12) if m == 1 else (a, m - 1)
        return lista

    def competencia_padrao(self):
        """Abre na competência mais recente já gerada; sem nenhuma, no mês anterior ao de hoje."""
        ultima = self._competencia_extrema(True)
        if ultima:
            return ultima
        hoje = today_local()
        a, m = (hoje.year - 1, 12) if hoje.month == 1 else (hoje.year, hoje.month - 1)
        return f'{a:04d}-{m:02d}'

    def tasks(self, period):
        month(period)
        linhas = self._todas(lambda: self.sb.table('obrig_tarefas').select('*').eq('period', period).order('id'))
        return sorted(linhas, key=lambda r: (r['due'], r['obligation'], r['branch'], r['stage']))

    def update(self, task_id, revision, actor, values, attachment=''):
        if not actor.strip():
            raise ValueError('Usuário não identificado. Saia e entre no sistema novamente.')
        values = dict(values)
        if values['state'] not in STATES:
            raise ValueError('Situação inválida.')
        for k in ('due', 'legal_due', 'done'):
            values[k] = iso(values.get(k, ''))
        if values['state'] == 'Concluída' and not values['done']:
            raise ValueError('Informe a data de conclusão.')
        if values['state'] != 'Concluída' and values['done']:
            raise ValueError('Data de conclusão exige situação Concluída.')
        if values['done'] and values['done'] > today_local().isoformat():
            raise ValueError('Conclusão não pode ser futura.')
        if values['state'] in ('Bloqueada', 'Não aplicável') and not values['note'].strip():
            raise ValueError('Informe a justificativa.')
        if not values['owner'].strip():
            raise ValueError('Informe o responsável.')
        if 'branch' in values:
            values['branch'] = str(values['branch']).strip()
            if not values['branch']:
                raise ValueError('Informe a filial.')
        values['evidence'] = self.enviar_anexo(attachment) if attachment else ''
        campos = ('branch', 'state', 'done', 'due', 'legal_due', 'owner', 'receipt', 'ticket', 'note', 'evidence')
        depois = self._rpc('obrig_atualizar_tarefa', p_id=task_id, p_revision=revision, p_actor=actor, p_role=self.role,
                           p_values={k: values.get(k, '') for k in campos})
        # banco com a função antiga ignora 'branch': avisa em vez de dar a filial como salva
        if values.get('branch') and isinstance(depois, dict) and str(depois.get('branch', '')) != values['branch']:
            raise ValueError('Os demais campos foram salvos, mas a filial não: o banco ainda não aceita editar a filial. '
                             'Execute no SQL Editor do Supabase o trecho "obrig_atualizar_tarefa" de '
                             'tools/supabase_obrigacoes.sql (ou tools/supabase_obrigacoes_filial.sql).')

    def update_batch(self, snapshots, actor, state, done, note='', owner='', ticket=''):
        if not actor.strip():
            raise ValueError('Usuário não identificado. Saia e entre no sistema novamente.')
        if not snapshots:
            raise ValueError('Selecione pelo menos uma etapa.')
        if state not in STATES:
            raise ValueError('Situação inválida.')
        done = iso(done)
        if state == 'Concluída' and not done:
            raise ValueError('Informe a data de conclusão.')
        if state != 'Concluída' and done:
            raise ValueError('Data de conclusão exige situação Concluída.')
        if done and done > today_local().isoformat():
            raise ValueError('Conclusão não pode ser futura.')
        if state in ('Bloqueada', 'Não aplicável') and not note.strip():
            raise ValueError('Informe a justificativa.')
        unico = {r['id']: {'id': r['id'], 'revision': r['revision']} for r in snapshots}
        return self._rpc('obrig_atualizar_lote', p_snapshots=list(unico.values()), p_actor=actor, p_role=self.role,
                         p_state=state, p_done=done, p_note=note, p_owner=owner.strip(), p_ticket=ticket.strip())

    def rectify(self, task, delivered, receipt, reason, actor):
        iso(delivered)
        if not delivered or delivered > today_local().isoformat() or not all(s.strip() for s in (receipt, reason, actor)):
            raise ValueError('Informe data válida, recibo e motivo.')
        self._rpc('obrig_retificar', p_task=task, p_delivered=delivered, p_receipt=receipt, p_reason=reason,
                  p_actor=actor, p_role=self.role)

    # ---------- auditoria
    def auditoria(self, task_id):
        linhas = self._todas(lambda: self.sb.table('obrig_auditoria').select('*').eq('task_id', task_id).order('id'))
        return [{'at': a['quando'], 'actor': a['actor'], 'role': a.get('actor_role') or '', 'action': a['action'],
                 'before_json': json.dumps(a['before_json'], ensure_ascii=False),
                 'after_json': json.dumps(a['after_json'], ensure_ascii=False)} for a in linhas]

    # ---------- exportação de responsáveis (Excel)
    def catalogo_salvar(self, token, regras_ui):
        self.sb.table('obrig_exportacoes').insert(
            {'token': token, 'snapshot': [para_banco(r) for r in regras_ui]}).execute()

    def catalogo_snapshot(self, token):
        r = self.sb.table('obrig_exportacoes').select('snapshot').eq('token', token).limit(1).execute().data
        return [para_ui(x) for x in r[0]['snapshot']] if r else None

    def aplicar_responsaveis(self, mudancas, token, actor):
        itens = [{'id': m['before']['id'], 'owner': m['owner'], 'day': m['day'], 'offset_months': m['offset'],
                  'before': para_banco(m['before'])} for m in mudancas]
        try:
            return self._rpc('obrig_aplicar_cadastro', p_items=itens, p_token=token, p_actor=actor, p_role=self.role)
        except ValueError as e:
            if 'obrig_aplicar_cadastro' in str(e):
                raise ValueError('O banco ainda não tem a função obrig_aplicar_cadastro. Execute o trecho '
                                 '"obrig_aplicar_cadastro" de tools/supabase_obrigacoes.sql no SQL Editor do Supabase.') from e
            raise

    # ---------- comprovantes (Storage)
    def enviar_anexo(self, caminho):
        caminho = Path(caminho)
        nome = uuid.uuid4().hex + caminho.suffix.lower()
        tipo = mimetypes.guess_type(caminho.name)[0] or 'application/octet-stream'
        self.sb.storage.from_(BUCKET).upload(nome, caminho.read_bytes(), {'content-type': tipo})
        return nome

    def baixar_anexo(self, nome):
        return self.sb.storage.from_(BUCKET).download(nome)

    # ---------- cópia de segurança
    def backup_json(self, destino):
        """Grava todas as tabelas do módulo num JSON. Os comprovantes ficam no Storage do Supabase."""
        tabelas = ('obrig_regras', 'obrig_tarefas', 'obrig_auditoria', 'obrig_historico', 'obrig_retificacoes')
        dados = {t: self._todas(lambda t=t: self.sb.table(t).select('*').order('id')) for t in tabelas}
        Path(destino).write_text(json.dumps(dados, ensure_ascii=False, default=str), encoding='utf-8')
        return {t: len(v) for t, v in dados.items()}
