"""Regras puras do Controle de Obrigações (sem tela e sem banco): situações, filtros, prazos e resumo."""
from datetime import date, datetime, timedelta, timezone


def local_now():
    return datetime.now(timezone(timedelta(hours=-4)))


def today_local():
    return local_now().date()


STATES = ('A conferir', 'Pendente', 'Em andamento', 'Concluída', 'Bloqueada', 'Não aplicável')

EDIT_STATES = ('Pendente', 'Em andamento', 'Concluída', 'Não aplicável')


def status_group(state):
    # Preserve historical states in storage; expose four operational situations.
    return 'Pendente' if state in ('A conferir', 'Bloqueada') else state


def matches_filters(row, situation='Todas', uf='Todos', stage='Todas', owner='', query=''):
    return ((situation == 'Todas' or status_group(row['state']) == situation)
            and (uf == 'Todos' or row['uf'].strip().upper() == uf)
            and (stage == 'Todas' or row['stage'] == stage)
            and owner.casefold() in row['owner'].casefold()
            and query.casefold() in ' '.join(str(v) for v in row.values()).casefold())


def iso(value):
    return date.fromisoformat(value).isoformat() if value else ''


def month(value):
    d = datetime.strptime(value, '%Y-%m')
    if d.strftime('%Y-%m') != value:
        raise ValueError('Competência deve ser AAAA-MM.')
    return d.year, d.month


def punctual(task, today=None):
    if task['state'] == 'A conferir':
        return 'Histórico a conferir'
    if task['state'] == 'Não aplicável':
        return 'Não aplicável'
    if task['state'] == 'Concluída':
        if not task['due']:
            return 'Concluída / prazo não definido'
        return 'Entregue no prazo' if task['done'] <= task['due'] else 'Entregue com atraso'
    if not task['due']:
        return 'Prazo não definido'
    return 'Pendente em atraso' if task['due'] < (today or today_local()).isoformat() else 'Pendente no prazo'


def summary(rows):
    groups = {}
    for r in rows:
        groups.setdefault((r['cnpj'], r['obligation']), []).append(r)
    applicable = [g for g in groups.values() if any(r['state'] != 'Não aplicável' for r in g)]
    completed = [g for g in applicable if all(r['state'] in ('Concluída', 'Não aplicável') for r in g)]
    return len(applicable), len(completed)


# ── usados pelas telas (antes dentro da tela Tk) ────────────────────────────

def descricao(nome):
    """Texto do cartão de cada obrigação no menu."""
    if nome == 'GERAÇÃO TXT':
        return 'Geração do arquivo fiscal. Controle separado da transmissão.'
    if nome.startswith('ENTREGA SPED'):
        return 'Validação e entrega do SPED, com data, recibo e retificações.'
    return 'Filiais, responsáveis, etapas e prazos. Atualização individual ou em lote.'


def linhas_dashboard(rows):
    """Por obrigação: previstas, concluídas, abertas, etapas vencidas, a conferir e % (como o dashboard antigo)."""
    out = []
    for name in sorted({r['obligation'] for r in rows}):
        group = [r for r in rows if r['obligation'] == name]
        n, d = summary(group)
        out.append({'obligation': name, 'total': n, 'done': d, 'open': n - d,
                    'late': sum(punctual(r) == 'Pendente em atraso' for r in group),
                    'review': sum(r['state'] == 'A conferir' for r in group),
                    'pct': 100 * d / n if n else 0.0})
    return out


CSV_CAMPOS = ['period', 'cnpj', 'branch', 'company', 'uf', 'obligation', 'stage', 'owner', 'due', 'legal_due', 'state',
              'done', 'receipt', 'ticket', 'note', 'pontualidade']


def exportar_csv(rows, path):
    """CSV (;) com a pontualidade; texto começando com = + - @ ganha apóstrofo (não vira fórmula no Excel)."""
    import csv
    with open(path, 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.DictWriter(f, fieldnames=CSV_CAMPOS, delimiter=';')
        w.writeheader()
        for r in rows:
            row = {k: r.get(k, '') for k in CSV_CAMPOS}
            row['pontualidade'] = punctual(r)
            w.writerow({k: ("'" + v if isinstance(v, str) and v.startswith(('=', '+', '-', '@')) else v)
                        for k, v in row.items()})


def codigos_filial(texto):
    """'19, 7; 06' → {'19', '7', '6'} (sem zeros à esquerda)."""
    import re
    return {x.strip().lstrip('0') or '0' for x in re.split(r'[,;\s]+', texto or '') if x.strip()}


def escolher_lote(snapshot, filiais, etapas):
    """Etapas do lote: as linhas cujas (filial, CNPJ) e etapa foram marcadas."""
    return [r for r in snapshot if (r['branch'], r['cnpj']) in filiais and r['stage'] in etapas]
