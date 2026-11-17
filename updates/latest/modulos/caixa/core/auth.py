"""
core/auth.py
Autenticação, hash de senhas e gerenciamento de usuários via Supabase.
Sem dependências de UI.
"""

from __future__ import annotations

import base64
import hashlib
import hmac
import os
import logging
import re
import time
from datetime import datetime

from supabase_config import supabase

log = logging.getLogger(__name__)

# ─────────────────────────────────────────────────────────────────────────────
# CONSTANTES
# ─────────────────────────────────────────────────────────────────────────────

PBKDF_ITER_LEGADO = 150_000      # hashes antigos (sem prefixo)
PBKDF_ITER        = 600_000      # recomendação OWASP p/ PBKDF2-HMAC-SHA256
HASH_PREFIXO      = "pbkdf2$"    # formato novo: pbkdf2$<iterações>$<hash_b64>
ROLES_VALIDOS     = ("auditor", "gestor", "admin")

# Limite de tentativas de login (por username, em memória)
MAX_TENTATIVAS    = 5
BLOQUEIO_BASE_S   = 30           # dobra a cada nova rodada de falhas

# Sessão em memória — atualizada por login/logout
current_user: dict | None = None
usuarios_cache: list[dict] = []

_falhas: dict[str, tuple[int, float]] = {}   # username -> (nº falhas, bloqueado_até)


# ─────────────────────────────────────────────────────────────────────────────
# HASH / VERIFY
# ─────────────────────────────────────────────────────────────────────────────

def _derivar(senha: str, salt: bytes, iteracoes: int) -> bytes:
    return hashlib.pbkdf2_hmac("sha256", senha.encode("utf-8"), salt, iteracoes)


def _parse_hash(hash_armazenado: str) -> tuple[int, str]:
    """Retorna (iterações, hash_b64) para o formato novo ou legado."""
    if hash_armazenado.startswith(HASH_PREFIXO):
        _, iters, b64 = hash_armazenado.split("$", 2)
        return int(iters), b64
    return PBKDF_ITER_LEGADO, hash_armazenado


def hash_password(senha: str, salt_b64: str | None = None) -> tuple[str, str]:
    """
    Gera (ou reutiliza) um salt e retorna (salt_b64, hash) usando
    PBKDF2-HMAC-SHA256. O hash carrega o nº de iterações no prefixo.
    """
    if salt_b64 is None:
        salt     = os.urandom(16)
        salt_b64 = base64.b64encode(salt).decode()
    else:
        salt = base64.b64decode(salt_b64)
    dk = _derivar(senha, salt, PBKDF_ITER)
    return salt_b64, f"{HASH_PREFIXO}{PBKDF_ITER}${base64.b64encode(dk).decode()}"


def verify_password(senha: str, salt_b64: str, hash_armazenado: str) -> bool:
    """Verifica a senha contra o salt e hash armazenados (novo ou legado)."""
    try:
        salt            = base64.b64decode(salt_b64)
        iteracoes, b64  = _parse_hash(hash_armazenado)
        expected        = base64.b64decode(b64)
        return hmac.compare_digest(_derivar(senha, salt, iteracoes), expected)
    except Exception:
        log.warning("Falha ao verificar senha (hash malformado?)", exc_info=True)
        return False


def precisa_rehash(hash_armazenado: str) -> bool:
    try:
        return _parse_hash(hash_armazenado)[0] < PBKDF_ITER
    except Exception:
        return False


# ─────────────────────────────────────────────────────────────────────────────
# LIMITE DE TENTATIVAS
# ─────────────────────────────────────────────────────────────────────────────

def segundos_bloqueado(username: str) -> int:
    """Segundos restantes de bloqueio para o username (0 se liberado)."""
    _, ate = _falhas.get((username or "").lower(), (0, 0.0))
    return max(0, int(ate - time.time() + 0.999))


def _registrar_falha(username: str) -> None:
    chave = (username or "").lower()
    n, _ = _falhas.get(chave, (0, 0.0))
    n += 1
    ate = 0.0
    if n % MAX_TENTATIVAS == 0:
        rodada = n // MAX_TENTATIVAS
        ate = time.time() + BLOQUEIO_BASE_S * 2 ** (rodada - 1)
    _falhas[chave] = (n, ate)


class LoginBloqueado(Exception):
    """Muitas tentativas inválidas; ver .segundos."""
    def __init__(self, segundos: int):
        super().__init__(f"Muitas tentativas. Tente novamente em {segundos}s.")
        self.segundos = segundos


# ─────────────────────────────────────────────────────────────────────────────
# SUPABASE — CRUD DE USUÁRIOS
# ─────────────────────────────────────────────────────────────────────────────

def load_users() -> list[dict]:
    """Carrega todos os usuários do Supabase e atualiza o cache local."""
    global usuarios_cache
    res            = supabase.table("usuarios").select("*").execute()
    usuarios_cache = res.data or []
    return usuarios_cache


def save_users(users: list[dict]) -> None:
    """Persiste uma lista de usuários no Supabase via upsert."""
    if not users:
        return
    supabase.table("usuarios").upsert(users, on_conflict="username").execute()


def nomes_usuarios() -> dict[str, str]:
    """{username: nome de exibição} — só lê esses dois campos (nada de salt/hash)."""
    res = supabase.table("usuarios").select("username,nome").execute()
    return {r["username"]: (r.get("nome") or r["username"]) for r in (res.data or []) if r.get("username")}


def find_user(username: str, only_active: bool = True) -> dict | None:
    """Busca um usuário pelo username. Retorna None se não encontrado."""
    uname = (username or "").lower()
    q     = supabase.table("usuarios").select("*").eq("username", uname)
    if only_active:
        q = q.eq("ativo", True)
    res  = q.limit(1).execute()
    data = res.data or []
    return data[0] if data else None


def create_user(
    username: str,
    senha: str,
    email: str | None   = None,
    role: str           = "auditor",
    nome: str | None    = None,
    foto: str | None    = None,
) -> dict:
    """
    Cria um novo usuário no Supabase.
    Lança ValueError se username ou e-mail já existirem.
    """
    username = username.lower().strip()
    if email:
        email = email.lower().strip()

    # Verificar duplicatas
    if supabase.table("usuarios").select("username").eq("username", username).execute().data:
        raise ValueError("Já existe um usuário com esse username.")
    if email:
        if supabase.table("usuarios").select("email").eq("email", email).execute().data:
            raise ValueError("Já existe um usuário com esse e-mail.")

    # Normalizar role (legado: 'operador' vira 'auditor')
    role = role.lower().strip()
    if role == "operador":
        role = "auditor"
    if role not in ROLES_VALIDOS:
        role = "auditor"

    salt_b64, hash_b64 = hash_password(senha)
    novo = {
        "username":   username,
        "nome":       (nome or username).strip(),
        "email":      email,
        "role":       role,
        "salt":       salt_b64,
        "hash":       hash_b64,
        "foto":       foto,
        "ativo":      True,
        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    save_users([novo])
    load_users()
    return novo


def update_user(
    orig_username: str,
    new_username: str | None = None,
    email:        str | None = None,
    role:         str | None = None,
    nome:         str | None = None,
    nova_senha:   str | None = None,
    foto:         str | None = None,
) -> dict:
    """
    Atualiza campos do usuário. Apenas campos não-None são alterados.
    Lança ValueError em caso de conflito ou dados inválidos.
    """
    u = find_user(orig_username, only_active=False)
    if not u:
        raise ValueError("Usuário original não encontrado.")

    # Username
    if new_username and new_username.strip().lower() != u["username"]:
        new_username = new_username.lower().strip()
        if supabase.table("usuarios").select("username").eq("username", new_username).execute().data:
            raise ValueError("Já existe um usuário com esse username.")
        u["username"] = new_username

    # E-mail
    if email is not None:
        email = email.strip().lower()
        if not re.match(r"[^@]+@[^@]+\.[^@]+", email):
            raise ValueError("E-mail inválido.")
        dup = supabase.table("usuarios").select("email", "username").eq("email", email).execute().data or []
        if any(item["username"] != u["username"] for item in dup):
            raise ValueError("Já existe um usuário com esse e-mail.")
        u["email"] = email

    # Nome
    if nome is not None:
        u["nome"] = nome.strip() or u["username"]

    # Role
    if role is not None:
        role = role.lower().strip()
        if role == "operador":
            role = "auditor"
        if role not in ROLES_VALIDOS:
            role = "auditor"
        u["role"] = role

    # Foto
    if foto is not None:
        u["foto"] = foto or None

    # Senha
    if nova_senha:
        if len(nova_senha) < 6:
            raise ValueError("Nova senha deve ter pelo menos 6 caracteres.")
        u["salt"], u["hash"] = hash_password(nova_senha)

    save_users([u])
    load_users()
    return u


def set_password(username: str, nova_senha: str) -> None:
    """Redefine a senha de um usuário (sem validar sessão)."""
    u = find_user(username, only_active=False)
    if not u:
        raise ValueError("Usuário não encontrado.")
    u["salt"], u["hash"] = hash_password(nova_senha)
    save_users([u])
    load_users()


def authenticate(username: str, senha: str) -> dict | None:
    """
    Autentica o usuário. Retorna o dict do usuário em caso de sucesso,
    ou None em caso de falha. Lança LoginBloqueado após muitas falhas.
    Hashes antigos são regravados com o nº de iterações atual.
    """
    espera = segundos_bloqueado(username)
    if espera:
        raise LoginBloqueado(espera)

    u = find_user(username, only_active=True)
    if not u or not verify_password(senha, u["salt"], u["hash"]):
        _registrar_falha(username)
        return None

    _falhas.pop((username or "").lower(), None)
    if precisa_rehash(u["hash"]):
        try:
            u["salt"], u["hash"] = hash_password(senha)
            save_users([u])
        except Exception:
            log.warning("Não foi possível atualizar o hash de %s", username, exc_info=True)
    return u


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
# SESSÃO
# ─────────────────────────────────────────────────────────────────────────────

def set_current_user(user: dict | None) -> None:
    global current_user
    current_user = user


def get_current_user() -> dict | None:
    return current_user
