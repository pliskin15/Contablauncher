"""
core/usuarios_regras.py — painel "Usuários e funções" sem interface (só administradores).

    Permissão (auditor / gestor / administrador): tabela "usuarios", compartilhada com o Prisma.
    Função: define os módulos visíveis; usuário sem função (e todo administrador) vê todos.

    validar_novo / criar_usuario, validar_senha / redefinir_senha, alterar_acesso,
    validar_funcao / salvar_funcao, carregar (usuários, funções e quem tem qual função),
    linhas_usuarios / linhas_funcoes / resumo, motivo_nao_desativar, aviso_excluir_funcao.

Usado pelo painel antigo (core/usuarios_painel.py) e pela tela nova (ui_qt/usuarios.py).
Gravação e leitura no Supabase: core/auth.py.
"""
from __future__ import annotations

import logging

from core import auth
from core.login import SENHA_MIN

log = logging.getLogger(__name__)

NOMES_ROLE = {"auditor": "Auditor", "gestor": "Gestor", "admin": "Administrador"}
ROLE_POR_NOME = {v: k for k, v in NOMES_ROLE.items()}
SEM_FUNCAO = "(sem função — vê todos os módulos)"
AVISO_SEM_FUNCOES = "  ·  ⚠ Funções indisponíveis: rode tools/supabase_funcoes.sql no Supabase."


def eh_admin() -> bool:
    return auth.usuario_publico().get("role") == "admin"


def eu(username: str) -> bool:
    return username == auth.usuario_publico().get("username")


def valor_funcao(texto: str) -> str | None:
    return None if texto == SEM_FUNCAO else texto


def grupos_funcoes() -> list[tuple[str, list[str]]]:
    """[(seção, [módulos])] para marcar numa função: telas do Contabilidade + acesso aos módulos do Prisma."""
    import menu_principal
    return menu_principal.grupos_painel_funcoes()


# ─────────────────────────────────────────────────────────────────────────────
# Usuários
# ─────────────────────────────────────────────────────────────────────────────
def validar_novo(nome: str, user: str, email: str, senha: str, rep: str) -> str | None:
    """Mensagem de erro, ou None se estiver tudo certo (nome/user/email já sem espaços nas pontas)."""
    if not nome or not user:
        return "Preencha nome e username."
    if " " in user:
        return "O username não pode ter espaços."
    if email and "@" not in email:
        return "E-mail inválido."
    if len(senha) < SENHA_MIN:
        return f"A senha deve ter pelo menos {SENHA_MIN} caracteres."
    if senha != rep:
        return "A confirmação não confere com a senha."
    return None


def criar_usuario(nome: str, user: str, email: str, nome_role: str, funcao: str | None, senha: str) -> str | None:
    """Cria o usuário (ValueError/Exception se falhar). Devolve um aviso se a função não pôde ser gravada."""
    novo = auth.create_user(username=user, senha=senha, email=email or None,
                            role=ROLE_POR_NOME.get(nome_role, "auditor"), nome=nome)
    if funcao:
        try:
            auth.set_funcao_usuario(novo["username"], funcao)
        except Exception as e:
            log.exception("Falha ao definir função")
            return f"Usuário criado, mas a função não foi salva:\n{e}"
    return None


def validar_senha(nova: str, rep: str) -> str | None:
    if len(nova) < SENHA_MIN:
        return f"A senha deve ter pelo menos {SENHA_MIN} caracteres."
    if nova != rep:
        return "A confirmação não confere com a nova senha."
    return None


def redefinir_senha(username: str, nova: str) -> None:
    auth.set_password(username, nova)


def alterar_acesso(username: str, role_atual: str, funcao_atual: str | None, nome_role: str,
                   funcao: str | None) -> None:
    """Grava só o que mudou (permissão e/ou função)."""
    role = ROLE_POR_NOME.get(nome_role, "auditor")
    if role != role_atual:
        auth.set_role(username, role)
    if funcao != funcao_atual:
        auth.set_funcao_usuario(username, funcao)


def motivo_nao_desativar(username: str, ativar: bool) -> str | None:
    if not ativar and eu(username):
        return "Você não pode desativar o seu próprio usuário."
    return None


# ─────────────────────────────────────────────────────────────────────────────
# Funções
# ─────────────────────────────────────────────────────────────────────────────
def validar_funcao(nome: str, modulos: list[str]) -> str | None:
    if not nome:
        return "Informe o nome da função."
    if not modulos:
        return "Marque pelo menos um módulo."
    return None


def salvar_funcao(nome: str, modulos: list[str], nome_antigo: str | None = None) -> None:
    auth.salvar_funcao(nome, modulos, nome_antigo=nome_antigo)


def aviso_excluir_funcao(nome: str, funcao_de: dict[str, str]) -> str:
    n = sum(1 for f in funcao_de.values() if f == nome)
    extra = f"\n\n{n} usuário(s) com esta função passarão a ver todos os módulos." if n else ""
    return f"Excluir a função “{nome}”?{extra}"


# ─────────────────────────────────────────────────────────────────────────────
# Leitura e tabelas
# ─────────────────────────────────────────────────────────────────────────────
def carregar() -> dict:
    """{usuarios, funcoes {nome: módulos}, funcao_de {username: função}, aviso}. Erro nos usuários = exceção."""
    usuarios = auth.listar_usuarios()
    aviso = ""
    try:
        funcoes = auth.listar_funcoes()
        funcao_de = auth.funcoes_dos_usuarios()
    except Exception:
        log.exception("Falha ao carregar funções")
        funcoes, funcao_de = [], {}
        aviso = AVISO_SEM_FUNCOES
    return {"usuarios": usuarios, "funcoes": {f["nome"]: f["modulos"] for f in funcoes},
            "funcao_de": funcao_de, "aviso": aviso}


def linhas_usuarios(usuarios: list[dict], funcao_de: dict[str, str]) -> list[dict]:
    saida = []
    for u in usuarios:
        ativo = bool(u.get("ativo"))
        saida.append({
            "username": u["username"], "nome": u.get("nome") or "", "email": u.get("email") or "",
            "role": NOMES_ROLE.get(u["role"], u["role"]),
            "funcao": "(todos)" if u["role"] == "admin" else funcao_de.get(u["username"], "—"),
            "ativo": ativo, "situacao": "Ativo" if ativo else "Inativo",
            "criado": (u.get("created_at") or "")[:16].replace("T", " "),
        })
    return saida


def linhas_funcoes(funcoes: dict[str, list[str]], funcao_de: dict[str, str]) -> list[dict]:
    return [{"nome": nome, "qtd": len(mods), "usuarios": sum(1 for f in funcao_de.values() if f == nome),
             "modulos": ", ".join(mods)} for nome, mods in funcoes.items()]


def resumo(dados: dict) -> str:
    usuarios = dados["usuarios"]
    ativos = sum(1 for u in usuarios if u.get("ativo"))
    return f"{len(usuarios)} usuário(s) · {ativos} ativo(s) · {len(dados['funcoes'])} função(ões)" + dados["aviso"]
