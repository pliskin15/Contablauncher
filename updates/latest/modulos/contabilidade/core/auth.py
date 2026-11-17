"""
core/auth.py
Autenticação, hash de senhas e gerenciamento de usuários via Supabase.
Sem dependências de UI.

Compartilha a tabela `usuarios` com o Prisma V22 (mesmo projeto Supabase): os usuários, as
senhas e as funções (roles) são os mesmos nos dois programas.
"""

from __future__ import annotations

import base64
import hashlib
import hmac
import logging
import os
import time
from datetime import datetime

from core.supabase_config import supabase

log = logging.getLogger(__name__)

# ─────────────────────────────────────────────────────────────────────────────
# CONSTANTES
# ─────────────────────────────────────────────────────────────────────────────

PBKDF_ITER_LEGADO = 150_000      # hashes antigos (sem prefixo)
PBKDF_ITER        = 600_000      # recomendação OWASP p/ PBKDF2-HMAC-SHA256
HASH_PREFIXO      = "pbkdf2$"    # formato novo: pbkdf2$<iterações>$<hash_b64>
ROLES_VALIDOS     = ("auditor", "gestor", "admin")   # funções iguais às do Prisma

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

def _chave(username: str) -> str:
    """Mesma normalização da busca do usuário, para "Ana " e "ana" contarem como um só."""
    return (username or "").strip().lower()


def segundos_bloqueado(username: str) -> int:
    """Segundos restantes de bloqueio para o username (0 se liberado)."""
    _, ate = _falhas.get(_chave(username), (0, 0.0))
    return max(0, int(ate - time.time() + 0.999))


def _registrar_falha(username: str) -> None:
    chave = _chave(username)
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


def existe_usuario() -> bool:
    """Há algum usuário cadastrado? Lê só o username (sem trazer salt/hash de ninguém)."""
    return bool(supabase.table("usuarios").select("username").limit(1).execute().data)


def save_users(users: list[dict]) -> None:
    """Persiste uma lista de usuários no Supabase via upsert."""
    if not users:
        return
    supabase.table("usuarios").upsert(users, on_conflict="username").execute()


def find_user(username: str, only_active: bool = True) -> dict | None:
    """Busca um usuário pelo username. Retorna None se não encontrado."""
    uname = (username or "").lower().strip()
    q     = supabase.table("usuarios").select("*").eq("username", uname)
    if only_active:
        q = q.eq("ativo", True)
    res  = q.limit(1).execute()
    data = res.data or []
    return data[0] if data else None


def normalizar_role(role: str | None) -> str:
    """Função válida (legado: 'operador' vira 'auditor'; desconhecida vira 'auditor')."""
    role = (role or "").lower().strip()
    if role == "operador":
        role = "auditor"
    return role if role in ROLES_VALIDOS else "auditor"


def create_user(
    username: str,
    senha: str,
    email: str | None = None,
    role: str         = "auditor",
    nome: str | None  = None,
    foto: str | None  = None,
) -> dict:
    """
    Cria um novo usuário no Supabase.
    Lança ValueError se username ou e-mail já existirem.
    """
    username = username.lower().strip()
    if email:
        email = email.lower().strip()

    if supabase.table("usuarios").select("username").eq("username", username).execute().data:
        raise ValueError("Já existe um usuário com esse username.")
    if email:
        if supabase.table("usuarios").select("email").eq("email", email).execute().data:
            raise ValueError("Já existe um usuário com esse e-mail.")

    salt_b64, hash_b64 = hash_password(senha)
    novo = {
        "username":   username,
        "nome":       (nome or username).strip(),
        "email":      email,
        "role":       normalizar_role(role),
        "salt":       salt_b64,
        "hash":       hash_b64,
        "foto":       foto,
        "ativo":      True,
        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    save_users([novo])
    load_users()
    return novo


def set_password(username: str, nova_senha: str) -> None:
    """Redefine a senha de um usuário (sem validar sessão)."""
    u = find_user(username, only_active=False)
    if not u:
        raise ValueError("Usuário não encontrado.")
    u["salt"], u["hash"] = hash_password(nova_senha)
    save_users([u])
    load_users()


def listar_usuarios() -> list[dict]:
    """Usuários para o painel de controle, sem salt/hash, ordenados por username."""
    campos = "username,nome,email,role,ativo,created_at"
    res = supabase.table("usuarios").select(campos).order("username").execute()
    out = []
    for u in res.data or []:
        u["role"] = normalizar_role(u.get("role"))
        out.append(u)
    return out


def _admins_ativos(exceto: str | None = None) -> int:
    res = supabase.table("usuarios").select("username,role").eq("ativo", True).execute()
    return sum(1 for u in res.data or []
               if normalizar_role(u.get("role")) == "admin" and u.get("username") != exceto)


def set_ativo(username: str, ativo: bool) -> None:
    """Ativa/desativa um usuário. Nunca deixa o sistema sem administrador ativo."""
    username = (username or "").lower().strip()
    u = find_user(username, only_active=False)
    if not u:
        raise ValueError("Usuário não encontrado.")
    if not ativo and normalizar_role(u.get("role")) == "admin" and _admins_ativos(exceto=username) == 0:
        raise ValueError("Não é possível desativar o último administrador ativo.")
    supabase.table("usuarios").update({"ativo": bool(ativo)}).eq("username", username).execute()


def set_role(username: str, role: str) -> None:
    """Altera a função do usuário. Nunca deixa o sistema sem administrador ativo."""
    username = (username or "").lower().strip()
    role = normalizar_role(role)
    u = find_user(username, only_active=False)
    if not u:
        raise ValueError("Usuário não encontrado.")
    if (role != "admin" and normalizar_role(u.get("role")) == "admin" and u.get("ativo")
            and _admins_ativos(exceto=username) == 0):
        raise ValueError("Não é possível remover a função do último administrador ativo.")
    supabase.table("usuarios").update({"role": role}).eq("username", username).execute()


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

    _falhas.pop(_chave(username), None)
    if precisa_rehash(u["hash"]):
        try:
            u["salt"], u["hash"] = hash_password(senha)
            save_users([u])
        except Exception:
            log.warning("Não foi possível atualizar o hash de %s", username, exc_info=True)
    return u


# ─────────────────────────────────────────────────────────────────────────────
# SESSÃO
# ─────────────────────────────────────────────────────────────────────────────

def set_current_user(user: dict | None) -> None:
    """Registra o usuário logado (com a função/role) para o resto do programa."""
    global current_user
    current_user = user


def get_current_user() -> dict | None:
    return current_user


def usuario_publico(user: dict | None = None) -> dict:
    """Dados da sessão sem salt/hash: {username, nome, role}. Vazio se ninguém logou."""
    u = user if user is not None else current_user
    if not u:
        return {}
    return {"username": u.get("username", ""), "nome": u.get("nome") or u.get("username", ""),
            "role": normalizar_role(u.get("role")), "email": u.get("email") or "",
            "foto": u.get("foto") or ""}


def atualizar_perfil(username: str, nome: str, email: str | None, foto: str | None) -> dict:
    """
    Grava nome, e-mail e foto do próprio usuário (foto None/"" remove) e atualiza a sessão.
    Lança ValueError se o nome estiver vazio ou o e-mail já for de outro usuário.
    """
    username = (username or "").lower().strip()
    nome = (nome or "").strip()
    email = (email or "").lower().strip() or None
    if not nome:
        raise ValueError("Informe o seu nome.")
    if email and "@" not in email:
        raise ValueError("E-mail inválido.")
    if email:
        outros = supabase.table("usuarios").select("username").eq("email", email).execute().data or []
        if any(o.get("username") != username for o in outros):
            raise ValueError("Esse e-mail já está em uso por outro usuário.")
    campos = {"nome": nome, "email": email, "foto": foto or None}
    supabase.table("usuarios").update(campos).eq("username", username).execute()
    if current_user and current_user.get("username") == username:
        current_user.update(campos)
    load_users()
    return campos


def alterar_senha(username: str, senha_atual: str, nova_senha: str) -> None:
    """Troca a senha do próprio usuário, exigindo a senha atual."""
    u = find_user(username, only_active=True)
    if not u or not verify_password(senha_atual, u["salt"], u["hash"]):
        raise ValueError("Senha atual incorreta.")
    set_password(username, nova_senha)


# ─────────────────────────────────────────────────────────────────────────────
# FUNÇÕES DO APP (quais módulos cada usuário vê) — tools/supabase_funcoes.sql
# Ficam fora da tabela "usuarios" (compartilhada com o Prisma).
# Usuário sem função vê todos os módulos; administrador sempre vê todos.
# ─────────────────────────────────────────────────────────────────────────────

T_FUNCOES  = "contab_funcoes"
T_USU_FUNC = "contab_usuario_funcao"


def listar_funcoes() -> list[dict]:
    """[{nome, modulos: [títulos]}] ordenado por nome."""
    res = supabase.table(T_FUNCOES).select("nome,modulos").order("nome").execute()
    return [{"nome": f["nome"], "modulos": list(f.get("modulos") or [])} for f in res.data or []]


def salvar_funcao(nome: str, modulos: list[str], nome_antigo: str | None = None) -> None:
    """Cria a função ou atualiza (renomeando, se nome_antigo for diferente)."""
    nome = (nome or "").strip()
    if not nome:
        raise ValueError("Informe o nome da função.")
    modulos = sorted(set(modulos))
    existe = supabase.table(T_FUNCOES).select("nome").eq("nome", nome).execute().data
    if nome_antigo and nome_antigo != nome:
        if existe:
            raise ValueError("Já existe uma função com esse nome.")
        # o "on update cascade" leva os usuários junto para o novo nome
        supabase.table(T_FUNCOES).update({"nome": nome, "modulos": modulos}).eq("nome", nome_antigo).execute()
    elif nome_antigo:
        supabase.table(T_FUNCOES).update({"modulos": modulos}).eq("nome", nome).execute()
    else:
        if existe:
            raise ValueError("Já existe uma função com esse nome.")
        supabase.table(T_FUNCOES).insert({"nome": nome, "modulos": modulos}).execute()


def excluir_funcao(nome: str) -> None:
    """Apaga a função; os usuários que a tinham voltam a ficar sem função."""
    supabase.table(T_FUNCOES).delete().eq("nome", nome).execute()


def funcoes_dos_usuarios() -> dict[str, str]:
    """{username: nome da função}."""
    res = supabase.table(T_USU_FUNC).select("username,funcao").execute()
    return {r["username"]: r["funcao"] for r in res.data or []}


def set_funcao_usuario(username: str, funcao: str | None) -> None:
    """Define a função do usuário (None ou "" remove: o usuário passa a ver todos os módulos)."""
    username = (username or "").lower().strip()
    if funcao:
        supabase.table(T_USU_FUNC).upsert({"username": username, "funcao": funcao},
                                          on_conflict="username").execute()
    else:
        supabase.table(T_USU_FUNC).delete().eq("username", username).execute()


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
