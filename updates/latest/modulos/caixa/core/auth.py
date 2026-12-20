"""
core/auth.py — ponte para o controle de usuários ÚNICO do Prisma (plataforma/usuarios.py).

Login, sessão e cadastro de usuários são os mesmos nos dois módulos e passam pelo banco (funções prisma_*);
este arquivo só mantém os nomes que as telas do Caixa já usavam.
"""

from __future__ import annotations

import functools
import logging

from plataforma import usuarios as _u
from plataforma.usuarios import LoginBloqueado, SessaoExpirada, normalizar_role  # noqa: F401  (usados pelas telas)
from supabase_config import supabase

log = logging.getLogger(__name__)

ROLES_VALIDOS = _u.ROLES_VALIDOS


def _com_cliente(fn):
    """O controle único usa o mesmo cliente Supabase deste módulo (os testes trocam `supabase` por um falso)."""
    @functools.wraps(fn)
    def envolvida(*a, **k):
        _u.usar_cliente(supabase)
        return fn(*a, **k)
    return envolvida


@_com_cliente
def load_users() -> list[dict]:
    """Usuários sem salt/hash."""
    return _u.listar()


@_com_cliente
def nomes_usuarios() -> dict[str, str]:
    """{username: nome de exibição}."""
    return _u.nomes()


@_com_cliente
def find_user(username: str, only_active: bool = True) -> dict | None:
    return _u.buscar(username, so_ativos=only_active)


@_com_cliente
def create_user(username: str, senha: str, email: str | None = None, role: str = "auditor",
                nome: str | None = None, foto: str | None = None) -> dict:
    return _u.criar(username, senha, email=email, role=role, nome=nome, foto=foto)


@_com_cliente
def update_user(orig_username: str, new_username: str | None = None, email: str | None = None,
                role: str | None = None, nome: str | None = None, nova_senha: str | None = None,
                foto: str | None = None, senha_atual: str | None = None) -> dict:
    """Atualiza os campos não-None. A troca da PRÓPRIA senha exige `senha_atual`."""
    campos: dict = {}
    if new_username and new_username.strip().lower() != (orig_username or "").strip().lower():
        campos["username"] = new_username.strip().lower()
    if email is not None:
        campos["email"] = email.strip().lower()
    if nome is not None:
        campos["nome"] = nome.strip() or (new_username or orig_username)
    if role is not None:
        campos["role"] = role
    if foto is not None:
        campos["foto"] = foto or ""
    if nova_senha:
        _u.trocar_senha(orig_username, nova_senha, atual=senha_atual)
    u = _u.alterar(orig_username, **campos) if campos else _u.buscar(orig_username, so_ativos=False)
    return u


@_com_cliente
def set_ativo(username: str, ativo: bool) -> dict:
    return _u.alterar(username, ativo=bool(ativo))


@_com_cliente
def set_password(username: str, nova_senha: str) -> None:
    """Admin redefine a senha de outro usuário."""
    _u.trocar_senha(username, nova_senha)


@_com_cliente
def authenticate(username: str, senha: str) -> dict | None:
    """Usuário (com o token da sessão) ou None. Lança LoginBloqueado após muitas falhas."""
    return _u.autenticar(username, senha)


@_com_cliente
def redefinir_por_admin(admin: str, senha_admin: str, alvo: str, nova: str) -> None:
    _u.redefinir_por_admin(admin, senha_admin, alvo, nova)


# ─────────────────────────────────────────────────────────────────────────────
# PERMISSÕES PONTUAIS
# ─────────────────────────────────────────────────────────────────────────────

ROLES_EDITAM_CORES      = ("admin", "gestor")
USUARIOS_EDITAM_CORES   = ("evandro",)        # usernames (minúsculos) além dos papéis acima


def pode_editar_cores(usuario: dict | None) -> bool:
    """Quem pode mudar as cores dos auditores no Mapa de Lojas."""
    u = usuario or {}
    return (u.get("role") in ROLES_EDITAM_CORES
            or str(u.get("username", "")).strip().lower() in USUARIOS_EDITAM_CORES)


# ─────────────────────────────────────────────────────────────────────────────
# SESSÃO (a mesma do controle único)
# ─────────────────────────────────────────────────────────────────────────────

def set_current_user(user: dict | None) -> None:
    _u.registrar_cliente(supabase)          # o cliente do módulo leva o token da sessão
    _u.set_current_user(user)


def get_current_user() -> dict | None:
    return _u.get_current_user()
