"""
ui_qt/inicio.py — página inicial do módulo Contabilidade.

    Início
    Rotinas contábeis e fiscais.
    [ Buscar tela…  (Ctrl+K) ]
    Usadas recentemente   [card] [card] [card]
    Conciliações · cartões, vendas…   [card] [card] [card] ...
    Fiscal · …                        ...

- só aparecem as telas que a função do usuário permite (mesma regra do menu antigo);
- a busca filtra por título, descrição e grupo (sem ligar para acento/maiúscula); Enter abre a 1ª;
- "Usadas recentemente" lembra as últimas telas abertas por usuário, neste PC;
- telas ainda não refeitas abrem em janela própria (etiqueta "janela própria").
"""
from __future__ import annotations

from PyQt6.QtCore import QSettings, Qt, pyqtSignal
from PyQt6.QtGui import QKeySequence, QShortcut
from PyQt6.QtWidgets import (
    QFrame, QGridLayout, QLabel, QLineEdit, QScrollArea, QVBoxLayout, QWidget,
)

import catalogo
from plataforma.ui.cards import CardTela

COLUNAS = 3
MAX_RECENTES = 3
DICA_ANTIGA = "Ainda no visual antigo: abre em uma janela própria."


class Recentes:
    """Últimas telas abertas pelo usuário (QSettings do Prisma, por usuário)."""

    def __init__(self, username: str, settings: QSettings | None = None):
        self._s = settings or QSettings("Prisma", "Plataforma")
        self._chave = f"contabilidade/recentes/{(username or '').lower()}"

    def lista(self) -> list[str]:
        v = self._s.value(self._chave, [])
        if isinstance(v, str):
            v = [v] if v else []
        return [t for t in (v or []) if t in catalogo.POR_TITULO]

    def registrar(self, titulo: str) -> None:
        nova = [titulo] + [t for t in self.lista() if t != titulo]
        self._s.setValue(self._chave, nova[:MAX_RECENTES * 2])


class TelaInicio(QWidget):
    """`abrir_tela(Tela)` é chamado ao escolher uma tela (a janela decide guia ou janela própria)."""
    abrir = pyqtSignal(object)

    def __init__(self, telas: list[catalogo.Tela], recentes: Recentes, parent=None):
        super().__init__(parent)
        self._telas = telas
        self._recentes = recentes
        self.cards: dict[str, list[CardTela]] = {}

        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(0, 0, 0, 0)
        rolagem = QScrollArea()
        rolagem.setWidgetResizable(True)
        rolagem.setFrameShape(QFrame.Shape.NoFrame)
        raiz.addWidget(rolagem)
        conteudo = QWidget()
        conteudo.setObjectName("flat")
        rolagem.setWidget(conteudo)
        self._lay = QVBoxLayout(conteudo)
        self._lay.setContentsMargins(40, 28, 40, 28)
        self._lay.setSpacing(0)

        titulo = QLabel("Início")
        titulo.setObjectName("tela_titulo")
        self._lay.addWidget(titulo)
        self._lay.addSpacing(4)
        sub = QLabel("Rotinas contábeis e fiscais. Escolha uma tela ou busque pelo nome.")
        sub.setObjectName("tela_sub")
        self._lay.addWidget(sub)
        self._lay.addSpacing(18)

        self.busca = QLineEdit()
        self.busca.setPlaceholderText("Buscar tela…  (Ctrl+K)")
        self.busca.setClearButtonEnabled(True)
        self.busca.setMinimumHeight(38)
        self.busca.setMaximumWidth(520)
        self.busca.textChanged.connect(self._filtrar)
        self.busca.returnPressed.connect(self._abrir_primeira)
        self._lay.addWidget(self.busca)
        for atalho in ("Ctrl+K", "Ctrl+F"):
            QShortcut(QKeySequence(atalho), self, activated=self._focar_busca)
        self._lay.addSpacing(22)

        self._area = QVBoxLayout()
        self._area.setSpacing(0)
        self._lay.addLayout(self._area)
        self._vazio = QLabel()
        self._vazio.setObjectName("tela_sub")
        self._vazio.hide()
        self._lay.addWidget(self._vazio)
        self._lay.addStretch(1)
        self._montar()

    # ── montagem ────────────────────────────────────────────────────────────
    def _card(self, t: catalogo.Tela) -> CardTela:
        c = CardTela(t.glifo, t.titulo, t.descricao,
                     etiqueta="" if t.migrada else "janela própria",
                     dica="" if t.migrada else DICA_ANTIGA)
        c.clicked.connect(lambda t=t: self._escolher(t))
        self.cards.setdefault(t.titulo, []).append(c)
        return c

    def _secao(self, titulo: str, apoio: str, telas: list[catalogo.Tela]) -> QWidget:
        w = QWidget()
        w.setObjectName("flat")
        v = QVBoxLayout(w)
        v.setContentsMargins(0, 0, 0, 22)
        v.setSpacing(10)
        cab = QLabel(f"{titulo}  <span style='font-weight:400'>· {apoio}</span>" if apoio else titulo)
        cab.setObjectName("grupo_titulo")
        v.addWidget(cab)
        grade = QGridLayout()
        grade.setSpacing(12)
        for i, t in enumerate(telas):
            grade.addWidget(self._card(t), i // COLUNAS, i % COLUNAS)
        for col in range(COLUNAS):
            grade.setColumnStretch(col, 1)
        v.addLayout(grade)
        return w

    def _limpar(self) -> None:
        while self._area.count():
            it = self._area.takeAt(0)
            if it.widget():
                it.widget().deleteLater()
        self.cards = {}

    def _montar(self, termo: str = "") -> None:
        self._limpar()
        if termo.strip():
            achadas = catalogo.buscar(self._telas, termo)
            if achadas:
                self._area.addWidget(self._secao("Resultados", f"{len(achadas)} tela(s)", achadas))
            self._vazio.setText(f"Nenhuma tela encontrada para “{termo.strip()}”.")
            self._vazio.setVisible(not achadas)
            return
        self._vazio.hide()
        recentes = [catalogo.POR_TITULO[t] for t in self._recentes.lista()
                    if catalogo.POR_TITULO[t] in self._telas][:MAX_RECENTES]
        self._recentes_mostrados = [t.titulo for t in recentes]
        if recentes:
            self._area.addWidget(self._secao("Usadas recentemente", "", recentes))
        for grupo, apoio in catalogo.GRUPOS:
            do_grupo = [t for t in self._telas if t.grupo == grupo]
            if do_grupo:
                self._area.addWidget(self._secao(grupo, apoio, do_grupo))
        if not self._telas:
            self._vazio.setText("Sua função não tem nenhuma tela do Contabilidade liberada. "
                                "Fale com um administrador.")
            self._vazio.show()

    # ── ações ───────────────────────────────────────────────────────────────
    def _filtrar(self, termo: str) -> None:
        self._montar(termo)

    def _focar_busca(self) -> None:
        self.busca.setFocus()
        self.busca.selectAll()

    def _abrir_primeira(self) -> None:
        achadas = catalogo.buscar(self._telas, self.busca.text())
        if achadas and self.busca.text().strip():
            self._escolher(achadas[0])

    def _escolher(self, t: catalogo.Tela) -> None:
        self._recentes.registrar(t.titulo)
        self.abrir.emit(t)

    def marcar_abrindo(self, titulo: str, abrindo: bool) -> None:
        for c in self.cards.get(titulo, []):
            try:
                c.set_abrindo(abrindo)
            except RuntimeError:          # card já descartado (busca mudou)
                pass

    def showEvent(self, e) -> None:
        """Ao voltar ao início, atualiza "Usadas recentemente" (sem mexer nos cards no meio do uso)."""
        super().showEvent(e)
        if self.busca.text().strip():
            return
        atuais = [t for t in self._recentes.lista()
                  if catalogo.POR_TITULO[t] in self._telas][:MAX_RECENTES]
        if atuais != getattr(self, "_recentes_mostrados", []):
            self._montar()
