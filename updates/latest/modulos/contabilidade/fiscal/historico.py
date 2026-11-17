"""Histórico local (SQLite) das conferências fiscais; nunca modifica os arquivos de origem.

O banco fica em %APPDATA%\\Cofre\\fiscal (mesma pasta de dados do gerador TXT), e não ao lado
do executável, para sobreviver às atualizações automáticas do aplicativo.
"""
import os
import sqlite3
from contextlib import contextmanager
from pathlib import Path

STATUS = ('Aberta', 'Em análise', 'Corrigida', 'Descartada')


def _pasta_padrao() -> Path:
    base = os.environ.get('APPDATA')
    raiz = Path(base) / 'Cofre' if base else Path.home() / '.cofre'
    return raiz / 'fiscal'


DB = _pasta_padrao() / 'historico.sqlite3'


def conexao():
    DB.parent.mkdir(parents=True, exist_ok=True)
    c = sqlite3.connect(DB)
    c.execute('''CREATE TABLE IF NOT EXISTS execucoes(id INTEGER PRIMARY KEY, data TEXT DEFAULT (datetime('now','localtime')), modulo TEXT NOT NULL, arquivo TEXT, descricao TEXT, filial TEXT DEFAULT 'Não informada', total INTEGER DEFAULT 1, conformes INTEGER DEFAULT 0, divergencias INTEGER DEFAULT 0, revisao INTEGER DEFAULT 0)''')
    c.execute('''CREATE TABLE IF NOT EXISTS pendencias(id INTEGER PRIMARY KEY, execucao_id INTEGER, modulo TEXT, descricao TEXT, filial TEXT DEFAULT 'Não informada', status TEXT DEFAULT 'Aberta', observacao TEXT DEFAULT '', criado_em TEXT DEFAULT (datetime('now','localtime')), atualizado_em TEXT, FOREIGN KEY(execucao_id) REFERENCES execucoes(id))''')
    c.commit()
    return c


@contextmanager
def sessao():
    """Conexão com commit/rollback e fechamento garantidos (o `with` do sqlite3 não fecha)."""
    c = conexao()
    try:
        with c:
            yield c
    finally:
        c.close()


def registrar(modulo, arquivo, descricao, total=1, conformes=0, divergencias=0, revisao=0,
              filial='Não informada', pendencias=None):
    c = conexao()
    try:
        with c:
            cur = c.execute('INSERT INTO execucoes(modulo,arquivo,descricao,total,conformes,divergencias,revisao,filial) VALUES(?,?,?,?,?,?,?,?)',
                            (modulo, str(arquivo), descricao, total, conformes, divergencias, revisao, filial))
            c.executemany('INSERT INTO pendencias(execucao_id,modulo,descricao,filial) VALUES(?,?,?,?)',
                          [(cur.lastrowid, modulo, p, filial) for p in pendencias or []])
    finally:
        c.close()


def _where(coluna_data, periodo, filial):
    where, args = [], []
    dias = {'30 dias': 30, '90 dias': 90}.get(periodo)
    if dias:
        where.append(f"{coluna_data} >= datetime('now','localtime','-{dias} days')")
    if filial != 'Todas':
        where.append('filial=?')
        args.append(filial)
    return (' WHERE ' + ' AND '.join(where)) if where else '', args


def _consulta(sql, args=()):
    c = conexao()
    try:
        return c.execute(sql, args).fetchall()
    finally:
        c.close()


def listar(periodo='Todos', filial='Todas'):
    w, a = _where('data', periodo, filial)
    return _consulta('SELECT id,data,modulo,arquivo,descricao,filial,total,conformes,divergencias,revisao FROM execucoes' + w + ' ORDER BY id DESC', a)


def filiais():
    return [x[0] for x in _consulta('SELECT DISTINCT filial FROM execucoes ORDER BY filial')]


def pendencias(periodo='Todos', filial='Todas'):
    w, a = _where('criado_em', periodo, filial)
    return _consulta('SELECT id,modulo,descricao,filial,status,observacao,criado_em FROM pendencias' + w + ' ORDER BY id DESC', a)


def atualizar(id, status, observacao):
    if status not in STATUS:
        raise ValueError('Status inválido: ' + status)
    c = conexao()
    try:
        with c:
            c.execute("UPDATE pendencias SET status=?,observacao=?,atualizado_em=datetime('now','localtime') WHERE id=?", (status, observacao, id))
    finally:
        c.close()
