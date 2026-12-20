"""
core/auth.py — ponte para o controle de usuários ÚNICO do Prisma (plataforma/usuarios.py).

Login, sessão e cadastro de usuários são os mesmos nos dois módulos e passam pelo banco (funções prisma_*);
este arquivo só mantém os nomes que as telas do Contabilidade já usavam. As funções do app (quais telas
cada usuário vê) continuam aqui embaixo.
"""

from __future__ import annotations

import logging

from core.supabase_config import supabase
from plataforma import usuarios as _u
from plataforma.usuarios import LoginBloqueado, SessaoExpirada, normalizar_role  # noqa: F401  (usados pelas telas)

log = logging.getLogger(__name__)

ROLES_VALIDOS = _u.ROLES_VALIDOS


def _com_cliente(fn):
    """O controle único usa o mesmo cliente Supabase deste módulo (os testes trocam `supabase` por um falso)."""
    import functools

    @functools.wraps(fn)
    def envolvida(*a, **k):
        _u.usar_cliente(supabase)
        return fn(*a, **k)
    return envolvida


@_com_cliente
def authenticate(username: str, senha: str) -> dict | None:
    """Usuário (com o token da sessão) ou None. Lança LoginBloqueado após muitas falhas."""
    return _u.autenticar(username, senha)


@_com_cliente
def load_users() -> list[dict]:
    """Usuários sem salt/hash."""
    return _u.listar()


@_com_cliente
def existe_usuario() -> bool:
    return _u.existe_algum()


@_com_cliente
def find_user(username: str, only_active: bool = True) -> dict | None:
    return _u.buscar(username, so_ativos=only_active)


@_com_cliente
def create_user(username: str, senha: str, email: str | None = None, role: str = "auditor",
                nome: str | None = None, foto: str | None = None) -> dict:
    return _u.criar(username, senha, email=email, role=role, nome=nome, foto=foto)


@_com_cliente
def set_password(username: str, nova_senha: str) -> None:
    """Admin redefine a senha de outro usuário (ou o próprio, sem a atual, não pode: use alterar_senha)."""
    _u.trocar_senha(username, nova_senha)


@_com_cliente
def listar_usuarios() -> list[dict]:
    return _u.listar()


@_com_cliente
def _admins_ativos(exceto: str | None = None) -> int:
    return _u.admins_ativos(exceto)


@_com_cliente
def set_ativo(username: str, ativo: bool) -> None:
    _u.alterar(username, ativo=bool(ativo))


@_com_cliente
def set_role(username: str, role: str) -> None:
    _u.alterar(username, role=role)


def set_current_user(user: dict | None) -> None:
    _u.registrar_cliente(supabase)          # o cliente do módulo leva o token da sessão
    _u.set_current_user(user)


def get_current_user() -> dict | None:
    return _u.get_current_user()


def usuario_publico(user: dict | None = None) -> dict:
    """Dados da sessão sem token: {username, nome, role, email, foto}. Vazio se ninguém logou."""
    u = user if user is not None else _u.get_current_user()
    if not u:
        return {}
    return {"username": u.get("username", ""), "nome": u.get("nome") or u.get("username", ""),
            "role": normalizar_role(u.get("role")), "email": u.get("email") or "",
            "foto": u.get("foto") or ""}


@_com_cliente
def atualizar_perfil(username: str, nome: str, email: str | None, foto: str | None) -> dict:
    return _u.atualizar_perfil(username, nome, email, foto)


@_com_cliente
def redefinir_por_admin(admin: str, senha_admin: str, alvo: str, nova: str) -> None:
    """'Esqueci minha senha': um admin confirma com o usuário e a senha dele."""
    _u.redefinir_por_admin(admin, senha_admin, alvo, nova)


@_com_cliente
def alterar_senha(username: str, senha_atual: str, nova_senha: str) -> None:
    """Troca a senha do próprio usuário, exigindo a senha atual (conferida no banco)."""
    _u.trocar_senha(username, nova_senha, atual=senha_atual)


# ─────────────────────────────────────────────────────────────────────────────
# FUNÇÕES DO APP (quais módulos cada usuário vê) — tools/supabase_funcoes.sql
# Ficam fora da tabela "usuarios" (compartilhada com o Prisma).
# Usuário sem função vê todos os módulos; administrador sempre vê todos.
# ─────────────────────────────────────────────────────────────────────────────

T_FUNCOES  = "contab_funcoes"
T_USU_FUNC = "contab_usuario_funcao"


@_com_cliente
def listar_funcoes() -> list[dict]:
    """[{nome, modulos: [títulos]}] ordenado por nome (fonte única: plataforma/acesso.py)."""
    from plataforma import acesso
    return acesso.listar_funcoes(supabase)


@_com_cliente
def salvar_funcao(nome: str, modulos: list[str], nome_antigo: str | None = None) -> None:
    """Cria a função ou atualiza (renomeando, se nome_antigo for diferente). Só admin, pelo banco."""
    from plataforma import acesso
    acesso.salvar_funcao(nome, modulos, nome_antigo=nome_antigo)


@_com_cliente
def excluir_funcao(nome: str) -> None:
    """Apaga a função; os usuários que a tinham voltam a ficar sem função."""
    from plataforma import acesso
    acesso.excluir_funcao(nome)


@_com_cliente
def funcoes_dos_usuarios() -> dict[str, str]:
    """{username: nome da função}."""
    from plataforma import acesso
    return acesso.funcoes_dos_usuarios(supabase)


@_com_cliente
def set_funcao_usuario(username: str, funcao: str | None) -> None:
    """Define a função do usuário (None ou "" remove: o usuário passa a ver todos os módulos)."""
    from plataforma import acesso
    acesso.set_funcao_usuario(username, funcao)


def modulos_permitidos(user: dict | None = None) -> set[str] | None:
    """Títulos dos módulos que o usuário pode ver, ou None = todos (admin ou sem função)."""
    u = usuario_publico(user)
    if not u or u["role"] == "admin":
        return None
    res = supabase.table(T_USU_FUNC).select("funcao").eq("username", u["username"]).limit(1).execute()
    if not res.data:
        return None
    f = supabase.table(T_FUNCOES).select("modulos").eq("nome", res.data[0]["funcao"]).limit(1).execute()
    return set((f.data[0].get("modulos") or []) if f.data else [])
