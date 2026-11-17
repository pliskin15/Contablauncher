"""
core/usuarios_painel.py
Painel de controle (só para administradores), com duas abas:
- Usuários : lista, adiciona, altera permissão/função, ativa/desativa e redefine a senha
- Funções  : cria, edita e exclui funções — cada função define quais módulos o usuário vê

Dois conceitos diferentes:
- Permissão (auditor / gestor / administrador): fica na tabela "usuarios", compartilhada com
  o Prisma. Administrador vê todos os módulos e gerencia usuários.
- Função (criada aqui): define os módulos visíveis no menu. Usuário sem função vê todos.

abrir(parent, grupos) abre o painel; grupos = [(seção, [títulos dos módulos]), ...].
"""

from __future__ import annotations

import logging
import tkinter as tk
from tkinter import messagebox, ttk

from core import auth, theme
from core.login import SENHA_MIN, _Dialogo  # noqa: F401

log = logging.getLogger(__name__)

# validações, gravação e montagem das tabelas: core/usuarios_regras.py (as mesmas da tela nova)
from core import usuarios_regras as regras  # noqa: E402
from core.usuarios_regras import NOMES_ROLE as _NOMES_ROLE, SEM_FUNCAO  # noqa: E402,F401

_eh_admin = regras.eh_admin


# ─────────────────────────────────────────────────────────────────────────────
# DIÁLOGOS DE USUÁRIO
# ─────────────────────────────────────────────────────────────────────────────

class _CombosMixin:
    def combo(self, rotulo: str, valores: list[str], valor: str) -> ttk.Combobox:
        tk.Label(self.corpo, text=rotulo, bg=theme.BG_APP, fg=theme.FG_MUTED,
                 font=("Segoe UI", 9)).pack(anchor="w", pady=(8, 2))
        cb = ttk.Combobox(self.corpo, state="readonly", values=valores, font=("Segoe UI", 10))
        cb.set(valor)
        cb.pack(fill="x", ipady=3)
        return cb

    def combo_role(self, valor: str = "auditor") -> ttk.Combobox:
        return self.combo("Permissão", list(_NOMES_ROLE.values()), _NOMES_ROLE.get(valor, "Auditor"))

    def combo_funcao(self, funcoes: list[str], valor: str | None = None) -> ttk.Combobox:
        return self.combo("Função (módulos que vai ver)", [SEM_FUNCAO] + funcoes, valor or SEM_FUNCAO)

    @staticmethod
    def valor_funcao(cb: ttk.Combobox) -> str | None:
        return regras.valor_funcao(cb.get())


class NovoUsuarioDialog(_CombosMixin, _Dialogo):
    def __init__(self, parent: tk.Misc, funcoes: list[str]):
        super().__init__(parent, "Novo usuário", 400, 600)
        self.criado = False
        tk.Label(self.corpo, text="Adicionar usuário", bg=theme.BG_APP, fg=theme.ACCENT_CYAN,
                 font=("Segoe UI", 13, "bold")).pack(anchor="w")
        self._nome = self.campo("Nome completo")
        self._user = self.campo("Username")
        self._email = self.campo("E-mail (opcional)")
        self._role = self.combo_role()
        self._funcao = self.combo_funcao(funcoes)
        self._pwd = self.campo(f"Senha (mín. {SENHA_MIN} caracteres)", senha=True)
        self._rep = self.campo("Confirmar senha", senha=True)
        linha = tk.Frame(self.corpo, bg=theme.BG_APP)
        linha.pack(fill="x", pady=(16, 0))
        self.botao(linha, "Adicionar", self._salvar).pack(side="left")
        self.botao(linha, "Cancelar", self.cancelar, principal=False).pack(side="left", padx=8)
        self._rep.bind("<Return>", lambda _e: self._salvar())
        self._nome.focus_set()

    def _salvar(self) -> None:
        self.limpar_erro()
        nome, user, email = self._nome.get().strip(), self._user.get().strip(), self._email.get().strip()
        erro = regras.validar_novo(nome, user, email, self._pwd.get(), self._rep.get())
        if erro:
            return self.mostrar_erro(erro)
        try:
            aviso = regras.criar_usuario(nome, user, email, self._role.get(), self.valor_funcao(self._funcao),
                                         self._pwd.get())
        except ValueError as e:
            return self.mostrar_erro(str(e))
        except Exception as e:
            log.exception("Falha ao criar usuário")
            return self.mostrar_erro(f"Erro ao criar usuário:\n{e}")
        self.criado = True
        if aviso:
            messagebox.showwarning("Novo usuário", aviso, parent=self)
        self.destroy()


class RedefinirSenhaDialog(_Dialogo):
    def __init__(self, parent: tk.Misc, username: str):
        super().__init__(parent, "Redefinir senha", 380, 300)
        self._username = username
        self.alterada = False
        tk.Label(self.corpo, text=f"Nova senha para {username}", bg=theme.BG_APP, fg=theme.ACCENT_CYAN,
                 font=("Segoe UI", 12, "bold")).pack(anchor="w")
        self._nova = self.campo(f"Nova senha (mín. {SENHA_MIN} caracteres)", senha=True)
        self._rep = self.campo("Confirmar nova senha", senha=True)
        linha = tk.Frame(self.corpo, bg=theme.BG_APP)
        linha.pack(fill="x", pady=(16, 0))
        self.botao(linha, "Salvar", self._salvar).pack(side="left")
        self.botao(linha, "Cancelar", self.cancelar, principal=False).pack(side="left", padx=8)
        self._rep.bind("<Return>", lambda _e: self._salvar())
        self._nova.focus_set()

    def _salvar(self) -> None:
        self.limpar_erro()
        nova, rep = self._nova.get(), self._rep.get()
        erro = regras.validar_senha(nova, rep)
        if erro:
            return self.mostrar_erro(erro)
        try:
            regras.redefinir_senha(self._username, nova)
        except Exception as e:
            log.exception("Falha ao redefinir senha")
            return self.mostrar_erro(f"Erro ao redefinir senha:\n{e}")
        self.alterada = True
        self.destroy()


class AlterarAcessoDialog(_CombosMixin, _Dialogo):
    """Permissão (auditor/gestor/admin) e função (módulos) de um usuário."""

    def __init__(self, parent: tk.Misc, username: str, role_atual: str, funcao_atual: str | None,
                 funcoes: list[str], pode_mudar_role: bool):
        super().__init__(parent, "Alterar acesso", 380, 320)
        self._username = username
        self._role_atual, self._funcao_atual = role_atual, funcao_atual
        self.alterado = False
        tk.Label(self.corpo, text=f"Acesso de {username}", bg=theme.BG_APP, fg=theme.ACCENT_CYAN,
                 font=("Segoe UI", 12, "bold")).pack(anchor="w")
        self._role = self.combo_role(role_atual)
        if not pode_mudar_role:
            self._role.config(state="disabled")
        self._funcao = self.combo_funcao(funcoes, funcao_atual)
        linha = tk.Frame(self.corpo, bg=theme.BG_APP)
        linha.pack(fill="x", pady=(16, 0))
        self.botao(linha, "Salvar", self._salvar).pack(side="left")
        self.botao(linha, "Cancelar", self.cancelar, principal=False).pack(side="left", padx=8)

    def _salvar(self) -> None:
        self.limpar_erro()
        try:
            regras.alterar_acesso(self._username, self._role_atual, self._funcao_atual, self._role.get(),
                                  self.valor_funcao(self._funcao))
        except ValueError as e:
            return self.mostrar_erro(str(e))
        except Exception as e:
            log.exception("Falha ao alterar acesso")
            return self.mostrar_erro(f"Erro ao alterar acesso:\n{e}")
        self.alterado = True
        self.destroy()


# ─────────────────────────────────────────────────────────────────────────────
# DIÁLOGO DE FUNÇÃO (nome + módulos)
# ─────────────────────────────────────────────────────────────────────────────

class FuncaoDialog(_Dialogo):
    def __init__(self, parent: tk.Misc, grupos: list[tuple[str, list[str]]],
                 nome: str | None = None, modulos: list[str] | None = None):
        super().__init__(parent, "Editar função" if nome else "Nova função", 460, 620)
        self._nome_antigo = nome
        self.salvo = False
        marcados = set(modulos or [])
        tk.Label(self.corpo, text="Editar função" if nome else "Nova função", bg=theme.BG_APP,
                 fg=theme.ACCENT_CYAN, font=("Segoe UI", 13, "bold")).pack(anchor="w")
        self._nome = self.campo("Nome da função", texto=nome or "")
        tk.Label(self.corpo, text="Módulos que esta função pode ver", bg=theme.BG_APP, fg=theme.FG_MUTED,
                 font=("Segoe UI", 9)).pack(anchor="w", pady=(12, 2))

        # rodapé primeiro, para nunca sair da janela
        linha = tk.Frame(self.corpo, bg=theme.BG_APP)
        linha.pack(side="bottom", fill="x", pady=(12, 0))
        self.botao(linha, "Salvar", self._salvar).pack(side="left")
        self.botao(linha, "Cancelar", self.cancelar, principal=False).pack(side="left", padx=8)
        todos = tk.Label(linha, text="Marcar todos", bg=theme.BG_APP, fg=theme.ACCENT_BLUE,
                         font=("Segoe UI", 9, "underline"), cursor="hand2")
        todos.pack(side="right")
        todos.bind("<Button-1>", lambda _e: self._marcar_todos())

        caixa = tk.Frame(self.corpo, bg=theme.CARD_BG, highlightthickness=1, highlightbackground=theme.GRID_LINE)
        caixa.pack(fill="both", expand=True)
        canvas = tk.Canvas(caixa, bg=theme.CARD_BG, highlightthickness=0, bd=0)
        vsb = ttk.Scrollbar(caixa, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        lista = tk.Frame(canvas, bg=theme.CARD_BG)
        canvas.create_window((0, 0), window=lista, anchor="nw")
        lista.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<MouseWheel>", lambda e: canvas.yview_scroll(int(-e.delta / 120), "units"))

        self._vars: dict[str, tk.BooleanVar] = {}
        for secao, titulos in grupos:
            cab = tk.Frame(lista, bg=theme.CARD_BG)
            cab.pack(fill="x", padx=10, pady=(10, 2))
            tk.Label(cab, text=secao.upper(), bg=theme.CARD_BG, fg=theme.ACCENT_CYAN,
                     font=("Segoe UI", 8, "bold")).pack(side="left")
            alternar = tk.Label(cab, text="marcar seção", bg=theme.CARD_BG, fg=theme.ACCENT_BLUE,
                                font=("Segoe UI", 8, "underline"), cursor="hand2")
            alternar.pack(side="left", padx=8)
            alternar.bind("<Button-1>", lambda _e, t=titulos: self._alternar(t))
            for titulo in titulos:
                v = tk.BooleanVar(value=titulo in marcados)
                self._vars[titulo] = v
                cb = tk.Checkbutton(lista, text=titulo, variable=v, bg=theme.CARD_BG, fg=theme.FG_TEXT,
                                    selectcolor=theme.SURFACE2, activebackground=theme.CARD_BG,
                                    activeforeground=theme.FG_TEXT, font=("Segoe UI", 10), anchor="w")
                cb.pack(fill="x", padx=18)
                cb.bind("<MouseWheel>", lambda e: canvas.yview_scroll(int(-e.delta / 120), "units"))
        self._nome.focus_set()

    def _alternar(self, titulos: list[str]) -> None:
        marcar = not all(self._vars[t].get() for t in titulos)
        for t in titulos:
            self._vars[t].set(marcar)

    def _marcar_todos(self) -> None:
        self._alternar(list(self._vars))

    def _salvar(self) -> None:
        self.limpar_erro()
        nome = self._nome.get().strip()
        modulos = [t for t, v in self._vars.items() if v.get()]
        erro = regras.validar_funcao(nome, modulos)
        if erro:
            return self.mostrar_erro(erro)
        try:
            regras.salvar_funcao(nome, modulos, nome_antigo=self._nome_antigo)
        except ValueError as e:
            return self.mostrar_erro(str(e))
        except Exception as e:
            log.exception("Falha ao salvar função")
            return self.mostrar_erro(f"Erro ao salvar função:\n{e}")
        self.salvo = True
        self.destroy()


# ─────────────────────────────────────────────────────────────────────────────
# PAINEL
# ─────────────────────────────────────────────────────────────────────────────

def _botao(pai, texto, comando, principal=False) -> tk.Button:
    return tk.Button(pai, text=texto, command=comando, relief="flat", bd=0, cursor="hand2",
                     bg=theme.PRIMARY if principal else theme.SURFACE2,
                     fg="white" if principal else theme.FG_TEXT,
                     activebackground=theme.PRIMARY_HOVER if principal else theme.GRID_LINE,
                     activeforeground="white",
                     font=("Segoe UI Semibold", 10) if principal else ("Segoe UI", 10), padx=14, pady=6)


def _tabela(pai, colunas) -> ttk.Treeview:
    frame = tk.Frame(pai, bg=theme.BG_APP, padx=20)
    frame.pack(fill="both", expand=True)
    tree = ttk.Treeview(frame, columns=[c[0] for c in colunas], show="headings", selectmode="browse")
    for chave, titulo, largura in colunas:
        tree.heading(chave, text=titulo)
        tree.column(chave, width=largura, anchor="w")
    vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=vsb.set)
    vsb.pack(side="right", fill="y")
    tree.pack(side="left", fill="both", expand=True)
    return tree


class PainelUsuarios(tk.Toplevel):
    COL_USU = (("username", "Username", 120), ("nome", "Nome", 180), ("email", "E-mail", 180),
               ("role", "Permissão", 105), ("funcao", "Função", 150), ("ativo", "Situação", 70),
               ("created_at", "Criado em", 120))
    COL_FUN = (("nome", "Função", 200), ("qtd", "Módulos", 80), ("usuarios", "Usuários", 80),
               ("modulos", "Quais módulos", 560))

    def __init__(self, parent: tk.Misc, grupos: list[tuple[str, list[str]]], ao_mudar=None):
        super().__init__(parent)
        self.title("Painel de controle — Usuários e funções")
        self.configure(bg=theme.BG_APP)
        self.minsize(760, 440)
        w, h = 1000, 560
        x = (self.winfo_screenwidth() - w) // 2
        y = max((self.winfo_screenheight() - h) // 2 - 30, 0)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self._grupos = grupos
        self._ao_mudar = ao_mudar
        self._usuarios: dict[str, dict] = {}
        self._funcoes: dict[str, list[str]] = {}
        self._funcao_de: dict[str, str] = {}
        self._build()
        self.carregar()

    def _build(self) -> None:
        topo = tk.Frame(self, bg=theme.BG_APP, padx=20, pady=12)
        topo.pack(fill="x")
        tk.Label(topo, text="Painel de controle", bg=theme.BG_APP, fg=theme.ACCENT_CYAN,
                 font=("Segoe UI", 15, "bold")).pack(side="left")
        _botao(topo, "⟳ Atualizar", self.carregar).pack(side="right")

        self._abas = ttk.Notebook(self)
        self._abas.pack(fill="both", expand=True, padx=12)
        aba_u = tk.Frame(self._abas, bg=theme.BG_APP)
        aba_f = tk.Frame(self._abas, bg=theme.BG_APP)
        self._abas.add(aba_u, text="  Usuários  ")
        self._abas.add(aba_f, text="  Funções  ")

        # ── aba Usuários
        acoes = tk.Frame(aba_u, bg=theme.BG_APP, padx=20, pady=10)
        acoes.pack(fill="x")
        self._btn_acesso = _botao(acoes, "Alterar acesso", self._alterar_acesso)
        self._btn_senha = _botao(acoes, "Redefinir senha", self._redefinir_senha)
        self._btn_ativo = _botao(acoes, "Desativar", self._alternar_ativo)
        for b in (self._btn_acesso, self._btn_senha, self._btn_ativo):
            b.pack(side="left", padx=(0, 8))
        _botao(acoes, "＋ Adicionar usuário", self._novo_usuario, principal=True).pack(side="right")
        self._tree_u = _tabela(aba_u, self.COL_USU)
        self._tree_u.tag_configure("inativo", foreground=theme.FG_MUTED)
        self._tree_u.bind("<<TreeviewSelect>>", lambda _e: self._atualizar_botoes())
        self._tree_u.bind("<Double-1>", lambda _e: self._alterar_acesso())

        # ── aba Funções
        acoes = tk.Frame(aba_f, bg=theme.BG_APP, padx=20, pady=10)
        acoes.pack(fill="x")
        self._btn_editar_f = _botao(acoes, "Editar", self._editar_funcao)
        self._btn_excluir_f = _botao(acoes, "Excluir", self._excluir_funcao)
        for b in (self._btn_editar_f, self._btn_excluir_f):
            b.pack(side="left", padx=(0, 8))
        _botao(acoes, "＋ Nova função", self._nova_funcao, principal=True).pack(side="right")
        self._tree_f = _tabela(aba_f, self.COL_FUN)
        self._tree_f.bind("<<TreeviewSelect>>", lambda _e: self._atualizar_botoes())
        self._tree_f.bind("<Double-1>", lambda _e: self._editar_funcao())
        tk.Label(aba_f, text="Administradores sempre veem todos os módulos. Usuário sem função também vê todos.",
                 bg=theme.BG_APP, fg=theme.FG_MUTED, font=("Segoe UI", 9)).pack(anchor="w", padx=20, pady=(6, 0))

        self._status = tk.StringVar(value="")
        tk.Label(self, textvariable=self._status, bg=theme.BG_APP, fg=theme.FG_MUTED,
                 font=("Segoe UI", 9)).pack(anchor="w", padx=20, pady=8)

    # ── dados ────────────────────────────────────────────────────────────────
    def carregar(self) -> None:
        try:
            dados = regras.carregar()
        except Exception as e:
            log.exception("Falha ao carregar usuários")
            messagebox.showerror("Usuários", f"Não foi possível carregar os usuários.\n\n{e}", parent=self)
            return
        self._funcoes, self._funcao_de = dados["funcoes"], dados["funcao_de"]
        self._usuarios = {u["username"]: u for u in dados["usuarios"]}

        sel_u, sel_f = self._sel(self._tree_u), self._sel(self._tree_f)
        self._tree_u.delete(*self._tree_u.get_children())
        for l in regras.linhas_usuarios(dados["usuarios"], self._funcao_de):
            self._tree_u.insert("", "end", iid=l["username"], tags=() if l["ativo"] else ("inativo",), values=(
                l["username"], l["nome"], l["email"], l["role"], l["funcao"], l["situacao"], l["criado"]))

        self._tree_f.delete(*self._tree_f.get_children())
        for l in regras.linhas_funcoes(self._funcoes, self._funcao_de):
            self._tree_f.insert("", "end", iid=l["nome"], values=(l["nome"], l["qtd"], l["usuarios"], l["modulos"]))

        if sel_u in self._usuarios:
            self._tree_u.selection_set(sel_u)
        if sel_f in self._funcoes:
            self._tree_f.selection_set(sel_f)
        self._status.set(regras.resumo(dados))
        self._atualizar_botoes()

    @staticmethod
    def _sel(tree: ttk.Treeview) -> str | None:
        s = tree.selection()
        return s[0] if s else None

    def _atualizar_botoes(self) -> None:
        u = self._usuarios.get(self._sel(self._tree_u) or "")
        for b in (self._btn_acesso, self._btn_senha, self._btn_ativo):
            b.config(state="normal" if u else "disabled")
        self._btn_ativo.config(text="Ativar" if u and not u.get("ativo") else "Desativar")
        f = self._sel(self._tree_f)
        for b in (self._btn_editar_f, self._btn_excluir_f):
            b.config(state="normal" if f else "disabled")

    def _eu(self, username: str) -> bool:
        return regras.eu(username)

    def _mudou(self) -> None:
        self.carregar()
        if self._ao_mudar:
            try:
                self._ao_mudar()
            except Exception:
                log.exception("Falha ao atualizar o menu")

    # ── usuários ─────────────────────────────────────────────────────────────
    def _novo_usuario(self) -> None:
        dlg = NovoUsuarioDialog(self, list(self._funcoes))
        dlg.abrir()
        if dlg.criado:
            self._mudou()

    def _alterar_acesso(self) -> None:
        nome = self._sel(self._tree_u)
        if not nome:
            return
        u = self._usuarios[nome]
        dlg = AlterarAcessoDialog(self, nome, u["role"], self._funcao_de.get(nome), list(self._funcoes),
                                  pode_mudar_role=not self._eu(nome))
        dlg.abrir()
        if dlg.alterado:
            self._mudou()

    def _redefinir_senha(self) -> None:
        nome = self._sel(self._tree_u)
        if not nome:
            return
        dlg = RedefinirSenhaDialog(self, nome)
        dlg.abrir()
        if dlg.alterada:
            messagebox.showinfo("Redefinir senha", f"Senha de {nome} alterada.", parent=self)

    def _alternar_ativo(self) -> None:
        nome = self._sel(self._tree_u)
        if not nome:
            return
        ativar = not self._usuarios[nome].get("ativo")
        motivo = regras.motivo_nao_desativar(nome, ativar)
        if motivo:
            messagebox.showwarning("Desativar", motivo, parent=self)
            return
        if not messagebox.askyesno("Usuários", f"Deseja {'ativar' if ativar else 'desativar'} o usuário {nome}?",
                                   parent=self):
            return
        try:
            auth.set_ativo(nome, ativar)
        except ValueError as e:
            messagebox.showwarning("Usuários", str(e), parent=self)
            return
        except Exception as e:
            log.exception("Falha ao alterar situação")
            messagebox.showerror("Usuários", f"Erro: {e}", parent=self)
            return
        self._mudou()

    # ── funções ──────────────────────────────────────────────────────────────
    def _nova_funcao(self) -> None:
        dlg = FuncaoDialog(self, self._grupos)
        dlg.abrir()
        if dlg.salvo:
            self._mudou()

    def _editar_funcao(self) -> None:
        nome = self._sel(self._tree_f)
        if not nome:
            return
        dlg = FuncaoDialog(self, self._grupos, nome, self._funcoes.get(nome))
        dlg.abrir()
        if dlg.salvo:
            self._mudou()

    def _excluir_funcao(self) -> None:
        nome = self._sel(self._tree_f)
        if not nome:
            return
        if not messagebox.askyesno("Excluir função", regras.aviso_excluir_funcao(nome, self._funcao_de), parent=self):
            return
        try:
            auth.excluir_funcao(nome)
        except Exception as e:
            log.exception("Falha ao excluir função")
            messagebox.showerror("Excluir função", f"Erro: {e}", parent=self)
            return
        self._mudou()


def abrir(parent: tk.Misc, grupos: list[tuple[str, list[str]]], ao_mudar=None) -> PainelUsuarios | None:
    if not _eh_admin():
        messagebox.showwarning("Usuários", "Somente administradores podem gerenciar usuários.", parent=parent)
        return None
    painel = PainelUsuarios(parent, grupos, ao_mudar)
    painel.lift()
    painel.focus_force()
    return painel
