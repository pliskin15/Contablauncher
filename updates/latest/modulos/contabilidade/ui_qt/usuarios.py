"""
ui_qt/usuarios.py — "Usuários e funções" (só administradores) em PyQt6, no padrão do Prisma.

Regras: core/usuarios_regras.py (as mesmas do painel antigo, core/usuarios_painel.py); gravação em core/auth.py.
Abre dentro da guia, a partir do Perfil. O que muda (só apresentação):
    - busca por nome/usuário/e-mail e filtro "mostrar inativos" na aba Usuários;
    - na função, os módulos aparecem numa árvore por seção (marcar a seção marca todos dela);
    - a lista é carregada em segundo plano.
"""
from __future__ import annotations

import logging

from PyQt6.QtCore import Qt, pyqtSignal
from PyQt6.QtWidgets import (QCheckBox, QComboBox, QHBoxLayout, QLabel, QLineEdit, QMessageBox, QTabWidget,
                             QTreeWidget, QTreeWidgetItem, QVBoxLayout, QWidget)

from compartilhado.conciliacao.tela_comum import _ajustar_colunas, _btn, _cell, _tabela
from core import auth
from core import usuarios_regras as regras
from core.login import SENHA_MIN
from ui_qt.comum import Indicador, Tarefa, cabecalho, texto_mudo
from ui_qt.perfil import _Dialogo

log = logging.getLogger(__name__)
COLS_USU = [("username", "Usuário"), ("nome", "Nome"), ("email", "E-mail"), ("role", "Permissão"),
            ("funcao", "Função"), ("situacao", "Situação"), ("criado", "Criado em")]
COLS_FUN = [("nome", "Função"), ("qtd", "Módulos"), ("usuarios", "Usuários"), ("modulos", "Quais módulos")]


class _ComCombos(_Dialogo):
    def combo(self, rotulo: str, valores: list[str], valor: str) -> QComboBox:
        lb = QLabel(rotulo)
        lb.setObjectName("label_sec")
        self._lay.addWidget(lb)
        cb = QComboBox()
        cb.addItems(valores)
        cb.setCurrentText(valor)
        cb.setMinimumHeight(34)
        self._lay.addWidget(cb)
        return cb

    def combo_role(self, valor: str = "auditor") -> QComboBox:
        return self.combo("Permissão", list(regras.NOMES_ROLE.values()), regras.NOMES_ROLE.get(valor, "Auditor"))

    def combo_funcao(self, funcoes: list[str], valor: str | None = None) -> QComboBox:
        return self.combo("Função (módulos que vai ver)", [regras.SEM_FUNCAO] + funcoes, valor or regras.SEM_FUNCAO)


class DialogoNovoUsuario(_ComCombos):
    def __init__(self, funcoes: list[str], parent=None):
        super().__init__("Adicionar usuário", parent)
        self.aviso: str | None = None
        self._nome = self.campo("Nome completo")
        self._user = self.campo("Usuário (username)")
        self._email = self.campo("E-mail (opcional)")
        self._role = self.combo_role()
        self._funcao = self.combo_funcao(funcoes)
        self._pwd = self.campo(f"Senha (mín. {SENHA_MIN} caracteres)", senha=True)
        self._rep = self.campo("Confirmar senha", senha=True)
        self._rep.returnPressed.connect(self._salvar)
        self.rodape("Adicionar", self._salvar)

    def _salvar(self) -> None:
        nome, user, email = self._nome.text().strip(), self._user.text().strip(), self._email.text().strip()
        erro = regras.validar_novo(nome, user, email, self._pwd.text(), self._rep.text())
        if erro:
            return self.mostrar_erro(erro)
        try:
            self.aviso = regras.criar_usuario(nome, user, email, self._role.currentText(),
                                              regras.valor_funcao(self._funcao.currentText()), self._pwd.text())
        except ValueError as e:
            return self.mostrar_erro(str(e))
        except Exception as e:                       # noqa: BLE001
            log.exception("Falha ao criar usuário")
            return self.mostrar_erro(f"Erro ao criar usuário:\n{e}")
        self.accept()


class DialogoRedefinirSenha(_Dialogo):
    def __init__(self, username: str, parent=None):
        super().__init__(f"Nova senha para {username}", parent)
        self._username = username
        self._nova = self.campo(f"Nova senha (mín. {SENHA_MIN} caracteres)", senha=True)
        self._rep = self.campo("Confirmar nova senha", senha=True)
        self._rep.returnPressed.connect(self._salvar)
        self.rodape("Salvar", self._salvar)

    def _salvar(self) -> None:
        erro = regras.validar_senha(self._nova.text(), self._rep.text())
        if erro:
            return self.mostrar_erro(erro)
        try:
            regras.redefinir_senha(self._username, self._nova.text())
        except Exception as e:                       # noqa: BLE001
            log.exception("Falha ao redefinir senha")
            return self.mostrar_erro(f"Erro ao redefinir senha:\n{e}")
        self.accept()


class DialogoAcesso(_ComCombos):
    """Permissão (auditor/gestor/admin) e função (módulos) de um usuário."""

    def __init__(self, username: str, role_atual: str, funcao_atual: str | None, funcoes: list[str],
                 pode_mudar_role: bool, parent=None):
        super().__init__(f"Acesso de {username}", parent)
        self._username, self._role_atual, self._funcao_atual = username, role_atual, funcao_atual
        self._role = self.combo_role(role_atual)
        if not pode_mudar_role:
            self._role.setEnabled(False)
            self._role.setToolTip("Você não pode mudar a sua própria permissão")
        self._funcao = self.combo_funcao(funcoes, funcao_atual)
        self.rodape("Salvar", self._salvar)

    def _salvar(self) -> None:
        try:
            regras.alterar_acesso(self._username, self._role_atual, self._funcao_atual, self._role.currentText(),
                                  regras.valor_funcao(self._funcao.currentText()))
        except ValueError as e:
            return self.mostrar_erro(str(e))
        except Exception as e:                       # noqa: BLE001
            log.exception("Falha ao alterar acesso")
            return self.mostrar_erro(f"Erro ao alterar acesso:\n{e}")
        self.accept()


class DialogoFuncao(_Dialogo):
    def __init__(self, grupos: list[tuple[str, list[str]]], nome: str | None = None,
                 modulos: list[str] | None = None, parent=None):
        super().__init__("Editar função" if nome else "Nova função", parent)
        self.setMinimumSize(480, 620)
        self._nome_antigo = nome
        marcados = set(modulos or [])
        self._nome = self.campo("Nome da função", nome or "")
        topo = QHBoxLayout()
        lb = QLabel("Módulos que esta função pode ver")
        lb.setObjectName("label_sec")
        topo.addWidget(lb)
        topo.addStretch(1)
        todos = _btn("Marcar todos")
        todos.setObjectName("btn_secundario")
        todos.clicked.connect(self._marcar_todos)
        topo.addWidget(todos)
        self._lay.addLayout(topo)
        self.arvore = QTreeWidget()
        self.arvore.setHeaderHidden(True)
        self.itens: dict[str, QTreeWidgetItem] = {}
        for secao, titulos in grupos:
            pai = QTreeWidgetItem([secao])
            pai.setFlags(pai.flags() | Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsAutoTristate)
            f = pai.font(0)
            f.setBold(True)
            pai.setFont(0, f)
            self.arvore.addTopLevelItem(pai)
            for t in titulos:
                it = QTreeWidgetItem([t])
                it.setFlags(it.flags() | Qt.ItemFlag.ItemIsUserCheckable)
                it.setCheckState(0, Qt.CheckState.Checked if t in marcados else Qt.CheckState.Unchecked)
                pai.addChild(it)
                self.itens[t] = it
            pai.setExpanded(True)
        self._lay.addWidget(self.arvore, 1)
        self.rodape("Salvar", self._salvar)

    def modulos(self) -> list[str]:
        return [t for t, it in self.itens.items() if it.checkState(0) == Qt.CheckState.Checked]

    def _marcar_todos(self) -> None:
        marcar = len(self.modulos()) < len(self.itens)
        for it in self.itens.values():
            it.setCheckState(0, Qt.CheckState.Checked if marcar else Qt.CheckState.Unchecked)

    def _salvar(self) -> None:
        nome, modulos = self._nome.text().strip(), self.modulos()
        erro = regras.validar_funcao(nome, modulos)
        if erro:
            return self.mostrar_erro(erro)
        try:
            regras.salvar_funcao(nome, modulos, nome_antigo=self._nome_antigo)
        except ValueError as e:
            return self.mostrar_erro(str(e))
        except Exception as e:                       # noqa: BLE001
            log.exception("Falha ao salvar função")
            return self.mostrar_erro(f"Erro ao salvar função:\n{e}")
        self.accept()


class TelaUsuarios(QWidget):
    voltar = pyqtSignal()
    mudou = pyqtSignal()                             # usuários/funções alterados (o menu pode se atualizar)

    def __init__(self, grupos: list[tuple[str, list[str]]] | None = None, parent=None):
        super().__init__(parent)
        self._grupos = grupos
        self.dados: dict = {"usuarios": [], "funcoes": {}, "funcao_de": {}, "aviso": ""}
        self.usuarios: dict[str, dict] = {}
        self._tarefa: Tarefa | None = None
        self._montar()
        self.carregar()

    def grupos(self) -> list[tuple[str, list[str]]]:
        if self._grupos is None:
            self._grupos = regras.grupos_funcoes()
        return self._grupos

    # ------------------------------------------------------------------ montagem
    def _montar(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(10)
        raiz.addLayout(cabecalho("Usuários e funções", "Permissões e módulos que cada usuário acessa — vale para o "
                                 "Prisma todo", self.voltar.emit))
        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {"usuarios": Indicador("Usuários"), "ativos": Indicador("Ativos"),
                    "admins": Indicador("Administradores"), "funcoes": Indicador("Funções")}
        for i in self.ind.values():
            kp.addWidget(i, 1)
        raiz.addLayout(kp)

        self.abas = QTabWidget()
        # ── usuários
        aba_u = QWidget()
        lu = QVBoxLayout(aba_u)
        lu.setContentsMargins(0, 10, 0, 0)
        acoes = QHBoxLayout()
        acoes.setSpacing(8)
        self.btn_acesso = _btn("Alterar acesso")
        self.btn_senha = _btn("Redefinir senha")
        self.btn_ativo = _btn("Desativar")
        for b, fn in ((self.btn_acesso, self.alterar_acesso), (self.btn_senha, self.redefinir_senha),
                      (self.btn_ativo, self.alternar_ativo)):
            b.setObjectName("btn_secundario")
            b.clicked.connect(fn)
            acoes.addWidget(b)
        acoes.addSpacing(12)
        self.busca = QLineEdit()
        self.busca.setPlaceholderText("Buscar nome, usuário ou e-mail")
        self.busca.setFixedWidth(260)
        self.busca.textChanged.connect(self._preencher_usuarios)
        acoes.addWidget(self.busca)
        self.chk_inativos = QCheckBox("Mostrar inativos")
        self.chk_inativos.setChecked(True)
        self.chk_inativos.toggled.connect(self._preencher_usuarios)
        acoes.addWidget(self.chk_inativos)
        acoes.addStretch(1)
        novo = _btn("+ Adicionar usuário", largura=170)
        novo.clicked.connect(self.novo_usuario)
        acoes.addWidget(novo)
        lu.addLayout(acoes)
        self.tab_u = _tabela([t for _, t in COLS_USU])
        self.tab_u.itemSelectionChanged.connect(self._botoes)
        self.tab_u.doubleClicked.connect(lambda _i: self.alterar_acesso())
        lu.addWidget(self.tab_u, 1)
        self.abas.addTab(aba_u, "Usuários")
        # ── funções
        aba_f = QWidget()
        lf = QVBoxLayout(aba_f)
        lf.setContentsMargins(0, 10, 0, 0)
        acoes = QHBoxLayout()
        acoes.setSpacing(8)
        self.btn_editar_f = _btn("Editar")
        self.btn_excluir_f = _btn("Excluir", perigo=True)
        self.btn_editar_f.setObjectName("btn_secundario")
        self.btn_editar_f.clicked.connect(self.editar_funcao)
        self.btn_excluir_f.clicked.connect(self.excluir_funcao)
        acoes.addWidget(self.btn_editar_f)
        acoes.addWidget(self.btn_excluir_f)
        acoes.addStretch(1)
        nova = _btn("+ Nova função", largura=150)
        nova.clicked.connect(self.nova_funcao)
        acoes.addWidget(nova)
        lf.addLayout(acoes)
        self.tab_f = _tabela([t for _, t in COLS_FUN])
        self.tab_f.itemSelectionChanged.connect(self._botoes)
        self.tab_f.doubleClicked.connect(lambda _i: self.editar_funcao())
        lf.addWidget(self.tab_f, 1)
        lf.addWidget(texto_mudo("Administradores sempre veem todos os módulos. Usuário sem função também vê todos."))
        self.abas.addTab(aba_f, "Funções")
        raiz.addWidget(self.abas, 1)
        self.lbl_status = texto_mudo("Carregando…")
        raiz.addWidget(self.lbl_status)

    # ------------------------------------------------------------------ dados
    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def carregar(self) -> None:
        if self.ocupado():
            return
        t = Tarefa(regras.carregar, self)
        t.pronto.connect(self._carregado)
        t.falhou.connect(lambda msg: (self.lbl_status.setText("Não foi possível carregar os usuários."),
                                      QMessageBox.critical(self, "Usuários",
                                                           f"Não foi possível carregar os usuários.\n\n{msg}")))
        t.finished.connect(self._fim)
        self._tarefa = t
        t.start()

    def _fim(self) -> None:
        self._tarefa = None

    def _carregado(self, dados: dict) -> None:
        self.dados = dados
        self.usuarios = {u["username"]: u for u in dados["usuarios"]}
        us = dados["usuarios"]
        self.ind["usuarios"].definir(len(us))
        self.ind["ativos"].definir(sum(1 for u in us if u.get("ativo")))
        self.ind["admins"].definir(sum(1 for u in us if u.get("role") == "admin"))
        self.ind["funcoes"].definir(len(dados["funcoes"]))
        self._preencher_usuarios()
        self._preencher_funcoes()
        self.lbl_status.setText(regras.resumo(dados))

    def _sel(self, tab) -> str | None:
        linhas = tab.selectionModel().selectedRows()
        return tab.item(linhas[0].row(), 0).text() if linhas else None

    def _preencher_usuarios(self, *_) -> None:
        manter = self._sel(self.tab_u)
        f = self.busca.text().strip().lower()
        linhas = [l for l in regras.linhas_usuarios(self.dados["usuarios"], self.dados["funcao_de"])
                  if (self.chk_inativos.isChecked() or l["ativo"])
                  and (not f or f in f"{l['username']} {l['nome']} {l['email']}".lower())]
        t = self.tab_u
        t.setRowCount(len(linhas))
        for i, l in enumerate(linhas):
            for c, (k, _) in enumerate(COLS_USU):
                st = ("conciliado" if l["ativo"] else "ignorado") if k == "situacao" else "ignorado"
                it = _cell(l[k], st, negrito=k == "situacao")
                if not l["ativo"] and k != "situacao":
                    it.setForeground(t.palette().placeholderText())
                t.setItem(i, c, it)
            if l["username"] == manter:
                t.selectRow(i)
        _ajustar_colunas(t, largura_max=280)
        self._botoes()

    def _preencher_funcoes(self) -> None:
        manter = self._sel(self.tab_f)
        linhas = regras.linhas_funcoes(self.dados["funcoes"], self.dados["funcao_de"])
        t = self.tab_f
        t.setRowCount(len(linhas))
        for i, l in enumerate(linhas):
            for c, (k, _) in enumerate(COLS_FUN):
                it = _cell(l[k], "ignorado")
                if k == "modulos":
                    it.setToolTip(l[k].replace(", ", "\n"))
                t.setItem(i, c, it)
            if l["nome"] == manter:
                t.selectRow(i)
        _ajustar_colunas(t, largura_max=600)
        self._botoes()

    def _botoes(self) -> None:
        u = self.usuarios.get(self._sel(self.tab_u) or "")
        for b in (self.btn_acesso, self.btn_senha, self.btn_ativo):
            b.setEnabled(u is not None)
        self.btn_ativo.setText("Ativar" if u and not u.get("ativo") else "Desativar")
        f = self._sel(self.tab_f)
        self.btn_editar_f.setEnabled(f is not None)
        self.btn_excluir_f.setEnabled(f is not None)

    def _mudou(self) -> None:
        self.carregar()
        self.mudou.emit()

    # ------------------------------------------------------------------ usuários
    def novo_usuario(self) -> None:
        d = DialogoNovoUsuario(list(self.dados["funcoes"]), self)
        if d.exec():
            if d.aviso:
                QMessageBox.warning(self, "Novo usuário", d.aviso)
            self._mudou()

    def alterar_acesso(self) -> None:
        nome = self._sel(self.tab_u)
        if not nome:
            return
        u = self.usuarios[nome]
        d = DialogoAcesso(nome, u["role"], self.dados["funcao_de"].get(nome), list(self.dados["funcoes"]),
                          pode_mudar_role=not regras.eu(nome), parent=self)
        if d.exec():
            self._mudou()

    def redefinir_senha(self) -> None:
        nome = self._sel(self.tab_u)
        if nome and DialogoRedefinirSenha(nome, self).exec():
            QMessageBox.information(self, "Redefinir senha", f"Senha de {nome} alterada.")

    def alternar_ativo(self) -> None:
        nome = self._sel(self.tab_u)
        if not nome:
            return
        ativar = not self.usuarios[nome].get("ativo")
        motivo = regras.motivo_nao_desativar(nome, ativar)
        if motivo:
            QMessageBox.warning(self, "Desativar", motivo)
            return
        if QMessageBox.question(self, "Usuários", f"Deseja {'ativar' if ativar else 'desativar'} o usuário {nome}?") \
                != QMessageBox.StandardButton.Yes:
            return
        try:
            auth.set_ativo(nome, ativar)
        except ValueError as e:
            QMessageBox.warning(self, "Usuários", str(e))
            return
        except Exception as e:                       # noqa: BLE001
            log.exception("Falha ao alterar situação")
            QMessageBox.critical(self, "Usuários", f"Erro: {e}")
            return
        self._mudou()

    # ------------------------------------------------------------------ funções
    def nova_funcao(self) -> None:
        if DialogoFuncao(self.grupos(), parent=self).exec():
            self._mudou()

    def editar_funcao(self) -> None:
        nome = self._sel(self.tab_f)
        if nome and DialogoFuncao(self.grupos(), nome, self.dados["funcoes"].get(nome), parent=self).exec():
            self._mudou()

    def excluir_funcao(self) -> None:
        nome = self._sel(self.tab_f)
        if not nome:
            return
        if QMessageBox.question(self, "Excluir função", regras.aviso_excluir_funcao(nome, self.dados["funcao_de"])) \
                != QMessageBox.StandardButton.Yes:
            return
        try:
            auth.excluir_funcao(nome)
        except Exception as e:                       # noqa: BLE001
            log.exception("Falha ao excluir função")
            QMessageBox.critical(self, "Excluir função", f"Erro: {e}")
            return
        self._mudou()
