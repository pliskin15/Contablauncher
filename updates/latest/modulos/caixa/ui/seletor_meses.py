"""
ui/seletor_meses.py — seletor moderno de meses (vários, avulsos ou em faixa).

Mesmo desenho do seletor da Plataforma Web e do app de orçamento (static/seletor-meses.js):
botão com ícone e resumo ("Dezembro 2026", "Out – Dez 2026", "4 meses") que abre um painel com
atalhos (Este mês, Últimos 3/6/12, Este ano), navegação de ano, grade 4×3 de meses, chips dos
escolhidos, Limpar e Aplicar. Shift+clique marca a faixa. Meses futuros ficam desabilitados.

    s = SeletorMeses(["2026-12"])
    s.aplicado.connect(lambda meses: ...)      # lista 'aaaa-mm' em ordem crescente
"""
from __future__ import annotations

from datetime import date

from PyQt6.QtCore import QPoint, QPointF, QRectF, Qt, pyqtSignal
from PyQt6.QtGui import QColor, QGuiApplication, QPainter, QPen
from PyQt6.QtWidgets import (
    QApplication, QFrame, QGraphicsDropShadowEffect, QGridLayout, QHBoxLayout, QLabel, QPushButton, QVBoxLayout,
    QWidget,
)

from config import MESES_PTBR
from theme import COLORS as C

CURTOS = [m[:3] for m in MESES_PTBR]


def _chave(a: int, m: int) -> str:
    return f"{a:04d}-{m:02d}"


def _partes(k: str) -> tuple[int, int]:
    return int(k[:4]), int(k[5:7])


def _indice(k: str) -> int:
    a, m = _partes(k)
    return a * 12 + m - 1


def _de_indice(i: int) -> str:
    return _chave(i // 12, i % 12 + 1)


def nome_longo(k: str) -> str:
    a, m = _partes(k)
    return f"{MESES_PTBR[m - 1]} {a}"


def nome_curto(k: str) -> str:
    a, m = _partes(k)
    return f"{CURTOS[m - 1]}/{str(a)[2:]}"


def resumo(meses: list[str]) -> str:
    """Texto do botão: 'Dezembro 2026', 'Out – Dez 2026', 'Nov/25 – Fev/26' ou '4 meses'."""
    meses = sorted(meses)
    if not meses:
        return "Nenhum mês"
    if len(meses) == 1:
        return nome_longo(meses[0])
    idx = [_indice(k) for k in meses]
    if any(b != a + 1 for a, b in zip(idx, idx[1:])):
        return f"{len(meses)} meses"
    (a1, m1), (a2, m2) = _partes(meses[0]), _partes(meses[-1])
    if a1 == a2:
        return f"{CURTOS[m1 - 1]} – {CURTOS[m2 - 1]} {a2}"
    return f"{nome_curto(meses[0])} – {nome_curto(meses[-1])}"


class _IconeCalendario(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedSize(18, 18)
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)

    def paintEvent(self, _e):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        caneta = QPen(QColor(C["ACENTO"]), 1.8)
        caneta.setCapStyle(Qt.PenCapStyle.RoundCap)
        p.setPen(caneta)
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.drawRoundedRect(QRectF(2, 3.5, 14, 12.5), 2.5, 2.5)
        for x1, y1, x2, y2 in ((2, 7, 16, 7), (6, 1.5, 6, 4.5), (12, 1.5, 12, 4.5)):
            p.drawLine(QPointF(x1, y1), QPointF(x2, y2))
        p.end()


class _Painel(QFrame):
    """Janela flutuante (Qt.Popup: fecha ao clicar fora ou com Esc)."""

    aplicar = pyqtSignal(list)

    def __init__(self, selecionados: list[str], maximo: str, parent=None):
        super().__init__(parent, Qt.WindowType.Popup | Qt.WindowType.FramelessWindowHint
                         | Qt.WindowType.NoDropShadowWindowHint)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
        self.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose)
        self._max = _indice(maximo)
        self._maximo = maximo
        self._rascunho = set(selecionados)
        self._ano = _partes(sorted(selecionados)[-1] if selecionados else maximo)[0]
        self._ancora: str | None = None

        externo = QVBoxLayout(self)
        externo.setContentsMargins(14, 10, 14, 18)          # espaço para a sombra
        self._cartao = QFrame()
        self._cartao.setObjectName("sm_cartao")
        sombra = QGraphicsDropShadowEffect(self._cartao)
        sombra.setBlurRadius(28)
        sombra.setOffset(0, 8)
        sombra.setColor(QColor(15, 23, 42, 60))
        self._cartao.setGraphicsEffect(sombra)
        externo.addWidget(self._cartao)
        self._cartao.setStyleSheet(self._qss())

        l = QVBoxLayout(self._cartao)
        l.setContentsMargins(14, 14, 14, 12)
        l.setSpacing(10)

        atalhos = QHBoxLayout()
        atalhos.setSpacing(5)
        for rot, n in (("Este mês", 1), ("Últimos 3", 3), ("Últimos 6", 6), ("Últimos 12", 12),
                       ("Este ano", self._max % 12 + 1)):
            b = QPushButton(rot)
            b.setObjectName("sm_atalho")
            b.setMinimumWidth(b.fontMetrics().horizontalAdvance(rot) + 24)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(lambda _c=False, n=n: self._ultimos(n))
            atalhos.addWidget(b)
        atalhos.addStretch()
        l.addLayout(atalhos)

        linha_ano = QHBoxLayout()
        self._b_ant = self._botao_ano("‹", -1)
        self._lbl_ano = QLabel()
        self._lbl_ano.setObjectName("sm_ano")
        self._lbl_ano.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._b_prox = self._botao_ano("›", +1)
        linha_ano.addWidget(self._b_ant)
        linha_ano.addWidget(self._lbl_ano, 1)
        linha_ano.addWidget(self._b_prox)
        l.addLayout(linha_ano)

        grade = QGridLayout()
        grade.setSpacing(6)
        self._botoes: list[QPushButton] = []
        for i, nome in enumerate(CURTOS):
            b = QPushButton(nome)
            b.setObjectName("sm_mes")
            b.setFixedHeight(38)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(lambda _c=False, m=i + 1: self._clicar(m))
            grade.addWidget(b, i // 4, i % 4)
            self._botoes.append(b)
        l.addLayout(grade)

        linha = QFrame()
        linha.setObjectName("sm_linha")
        linha.setFixedHeight(1)
        l.addWidget(linha)
        self._chips = QHBoxLayout()
        self._chips.setSpacing(5)
        caixa_chips = QWidget()
        caixa_chips.setLayout(self._chips)
        self._chips.setContentsMargins(0, 0, 0, 0)
        caixa_chips.setMinimumHeight(24)
        l.addWidget(caixa_chips)

        rodape = QHBoxLayout()
        dica = QLabel("Shift + clique: faixa")
        dica.setObjectName("sm_dica")
        rodape.addWidget(dica)
        rodape.addStretch()
        bl = QPushButton("Limpar")
        bl.setObjectName("sm_limpar")
        bl.setCursor(Qt.CursorShape.PointingHandCursor)
        bl.clicked.connect(self._limpar)
        self._b_aplicar = QPushButton("Aplicar")
        self._b_aplicar.setObjectName("sm_aplicar")
        self._b_aplicar.setCursor(Qt.CursorShape.PointingHandCursor)
        self._b_aplicar.setDefault(True)
        self._b_aplicar.clicked.connect(self._aplicar)
        rodape.addWidget(bl)
        rodape.addWidget(self._b_aplicar)
        l.addLayout(rodape)

        self.setFixedWidth(400)
        self._desenhar()

    # ── estilo (lido na hora: segue o tema claro/escuro atual) ──────────────
    @staticmethod
    def _qss() -> str:
        a, sup, borda, txt, sec = C["ACENTO"], C["SURFACE"], C["BORDA"], C["TEXTO"], C["TEXTO_SEC"]
        cor = QColor(a)
        tom = f"rgba({cor.red()},{cor.green()},{cor.blue()},0.11)"
        return f"""
        QFrame#sm_cartao {{ background:{sup}; border:1px solid {borda}; border-radius:14px; }}
        QFrame#sm_linha {{ background:{borda}; border:none; }}
        QLabel {{ color:{txt}; background:transparent; }}
        QLabel#sm_ano {{ font-size:11pt; font-weight:700; }}
        QLabel#sm_dica {{ color:{sec}; font-size:8pt; }}
        QPushButton {{ font-size:9.5pt; }}
        QPushButton#sm_atalho {{ background:transparent; color:{txt}; border:1px solid {borda}; border-radius:11px;
            padding:3px 9px; font-size:8.5pt; }}
        QPushButton#sm_atalho:hover {{ border-color:{a}; color:{a}; }}
        QPushButton#sm_seta {{ background:transparent; color:{txt}; border:none; border-radius:8px; font-size:14pt;
            min-width:30px; min-height:30px; }}
        QPushButton#sm_seta:hover {{ background:{tom}; }}
        QPushButton#sm_seta:disabled {{ color:{C['TEXTO_DES']}; }}
        QPushButton#sm_mes {{ background:transparent; color:{txt}; border:1px solid transparent; border-radius:10px; }}
        QPushButton#sm_mes:hover {{ background:{tom}; }}
        QPushButton#sm_mes[atual="true"] {{ border-color:{a}; }}
        QPushButton#sm_mes[sel="true"] {{ background:{a}; color:{C['SOBRE_ACENTO']}; font-weight:700; }}
        QPushButton#sm_mes[sel="true"]:hover {{ background:{C['ACENTO_HOVER']}; }}
        QPushButton#sm_mes:disabled {{ color:{C['TEXTO_DES']}; }}
        QLabel#sm_chip {{ background:{tom}; border-radius:10px; padding:2px 4px 2px 9px; font-size:8.5pt; }}
        QPushButton#sm_tira {{ background:transparent; border:none; color:{sec}; font-size:10pt; padding:0 3px; }}
        QPushButton#sm_tira:hover {{ color:{txt}; }}
        QLabel#sm_vazio {{ color:{sec}; font-size:8.5pt; }}
        QPushButton#sm_limpar {{ background:transparent; color:{txt}; border:1px solid {borda}; border-radius:8px;
            padding:6px 14px; }}
        QPushButton#sm_aplicar {{ background:{a}; color:{C['SOBRE_ACENTO']}; border:none; border-radius:8px;
            padding:6px 16px; font-weight:700; }}
        QPushButton#sm_aplicar:hover {{ background:{C['ACENTO_HOVER']}; }}
        QPushButton#sm_aplicar:disabled {{ background:{borda}; color:{sec}; }}
        """

    def _botao_ano(self, texto: str, passo: int) -> QPushButton:
        b = QPushButton(texto)
        b.setObjectName("sm_seta")
        b.setCursor(Qt.CursorShape.PointingHandCursor)
        b.clicked.connect(lambda: self._mudar_ano(passo))
        return b

    # ── ações ────────────────────────────────────────────────────────────────
    def _mudar_ano(self, passo: int) -> None:
        self._ano += passo
        self._desenhar()

    def _ultimos(self, n: int) -> None:
        self._rascunho = {_de_indice(self._max - i) for i in range(n)}
        self._ano = self._max // 12
        self._desenhar()

    def _clicar(self, mes: int) -> None:
        k = _chave(self._ano, mes)
        shift = QApplication.keyboardModifiers() & Qt.KeyboardModifier.ShiftModifier
        if shift and self._ancora:
            i, j = sorted((_indice(self._ancora), _indice(k)))
            self._rascunho |= {_de_indice(x) for x in range(i, j + 1) if x <= self._max}
        elif k in self._rascunho:
            self._rascunho.discard(k)
        else:
            self._rascunho.add(k)
        self._ancora = k
        self._desenhar()

    def _tirar(self, k: str) -> None:
        self._rascunho.discard(k)
        self._desenhar()

    def _limpar(self) -> None:
        self._rascunho.clear()
        self._ancora = None
        self._desenhar()

    def _aplicar(self) -> None:
        if self._rascunho:
            self.aplicar.emit(sorted(self._rascunho))
            self.close()

    def keyPressEvent(self, e):
        if e.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            self._aplicar()
        else:
            super().keyPressEvent(e)

    # ── desenho ──────────────────────────────────────────────────────────────
    def _desenhar(self) -> None:
        self._lbl_ano.setText(str(self._ano))
        self._b_prox.setEnabled(self._ano < self._max // 12)
        anos = {_partes(k)[0] for k in self._rascunho}
        self._b_ant.setToolTip("Há meses marcados em anos anteriores" if any(a < self._ano for a in anos) else "")
        self._b_prox.setToolTip("Há meses marcados em anos seguintes" if any(a > self._ano for a in anos) else "")
        for i, b in enumerate(self._botoes):
            k = _chave(self._ano, i + 1)
            b.setEnabled(_indice(k) <= self._max)
            b.setProperty("sel", k in self._rascunho)
            b.setProperty("atual", k == self._maximo)
            b.setToolTip(nome_longo(k))
            b.style().unpolish(b)
            b.style().polish(b)
        while self._chips.count():
            it = self._chips.takeAt(0)
            if it.widget():
                it.widget().deleteLater()
        lista = sorted(self._rascunho)
        if not lista:
            v = QLabel("Escolha ao menos um mês")
            v.setObjectName("sm_vazio")
            self._chips.addWidget(v)
        for k in lista[:6]:
            chip = QLabel(nome_curto(k))
            chip.setObjectName("sm_chip")
            x = QPushButton("×")
            x.setObjectName("sm_tira")
            x.setCursor(Qt.CursorShape.PointingHandCursor)
            x.setToolTip(f"Tirar {nome_longo(k)}")
            x.clicked.connect(lambda _c=False, k=k: self._tirar(k))
            caixa = QHBoxLayout()
            caixa.setSpacing(0)
            caixa.addWidget(chip)
            caixa.addWidget(x)
            self._chips.addLayout(caixa)
        if len(lista) > 6:
            mais = QLabel(f"+{len(lista) - 6}")
            mais.setObjectName("sm_vazio")
            mais.setToolTip(", ".join(nome_longo(k) for k in lista[6:]))
            self._chips.addWidget(mais)
        self._chips.addStretch()
        self._b_aplicar.setEnabled(bool(lista))


class SeletorMeses(QPushButton):
    """Botão "📅 Meses · Dezembro 2026 ▾" que abre o painel. Sinal `aplicado(list[str])`."""

    aplicado = pyqtSignal(list)

    def __init__(self, selecionados: list[str] | None = None, maximo: str | None = None, parent=None):
        super().__init__(parent)
        hoje = date.today()
        self._maximo = maximo or _chave(hoje.year, hoje.month)
        self._meses = sorted(k for k in (selecionados or []) if _indice(k) <= _indice(self._maximo)) or [self._maximo]
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFixedHeight(40)
        self.setMinimumWidth(190)
        self.setObjectName("sm_botao")
        l = QHBoxLayout(self)
        l.setContentsMargins(10, 2, 10, 2)
        l.setSpacing(8)
        l.addWidget(_IconeCalendario())
        textos = QVBoxLayout()
        textos.setSpacing(0)
        self._lbl_rot = QLabel("MESES")
        self._lbl_val = QLabel()
        for w in (self._lbl_rot, self._lbl_val):
            w.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
            textos.addWidget(w)
        l.addLayout(textos)
        l.addStretch()
        self._seta = QLabel("▾")
        self._seta.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
        l.addWidget(self._seta)
        self.clicked.connect(self._abrir)
        self._estilizar()
        self._atualizar()

    def meses(self) -> list[str]:
        return list(self._meses)

    def _estilizar(self) -> None:
        self.setStyleSheet(
            f"QPushButton#sm_botao{{background:{C['SURFACE']};border:1px solid {C['BORDA']};border-radius:10px;text-align:left;}}"
            f"QPushButton#sm_botao:hover{{border-color:{C['ACENTO']};}}")
        self._lbl_rot.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:7pt;letter-spacing:1px;background:transparent;")
        self._lbl_val.setStyleSheet(f"color:{C['TEXTO']};font-size:10pt;font-weight:600;background:transparent;")
        self._seta.setStyleSheet(f"color:{C['TEXTO_SEC']};background:transparent;")

    def _atualizar(self) -> None:
        self._lbl_val.setText(resumo(self._meses))
        self.setToolTip(", ".join(nome_longo(k) for k in self._meses))

    def _abrir(self) -> None:
        self._estilizar()                                   # o tema pode ter mudado
        painel = _Painel(self._meses, self._maximo, self)
        painel.aplicar.connect(self._ao_aplicar)
        painel.adjustSize()
        pos = self.mapToGlobal(QPoint(-14, self.height() - 4))
        tela = (QGuiApplication.screenAt(pos) or QGuiApplication.primaryScreen()).availableGeometry()
        if pos.x() + painel.width() > tela.right():
            pos.setX(tela.right() - painel.width())
        if pos.y() + painel.height() > tela.bottom():
            pos.setY(self.mapToGlobal(QPoint(0, 0)).y() - painel.height())
        painel.move(pos)
        painel.show()

    def _ao_aplicar(self, meses: list[str]) -> None:
        self._meses = meses
        self._atualizar()
        self.aplicado.emit(list(meses))
