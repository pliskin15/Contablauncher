"""
ui/fechamento_web.py — telas do auditor para o fechamento de caixa enviado pelas lojas na web.

  GradeFechamento       aba "Fechamento das lojas" na planilha do perfil (Controle de Lojas):
                        lojas × dias com a situação de cada dia; clique no dia troca o calendário
                        pela tela do dia (com "← Voltar ao calendário").
  TelaDiaFechamento     o dia da loja: memorando, análise de remessas, justificativas, resposta,
                        termo, etapas e log; na vez do auditor, parecer + cobrança de termo
                        (análise) ou retirar cobrança / pedir novo valor (reconferência).
  BotaoNovidades        sininho no cabeçalho (ao lado de "Módulos"); abre o PainelNovidades,
                        tela flutuante com as mensagens das lojas. "Abrir o dia" leva ao Controle
                        de Lojas → perfil → aba Fechamento, já no dia.

Os dados e as regras vêm da Plataforma Web (core/fechamento_web.py).
"""
from __future__ import annotations

import os
from datetime import date, datetime
from typing import Callable

from PyQt6.QtCore import Qt, QTimer, pyqtSignal
from PyQt6.QtGui import QColor, QCursor
from PyQt6.QtWidgets import (
    QApplication, QFrame, QGridLayout, QHBoxLayout, QHeaderView, QLabel, QLineEdit, QMessageBox, QPushButton,
    QScrollArea, QStackedWidget, QTableWidget, QTableWidgetItem, QTextEdit, QVBoxLayout, QWidget,
)

from core import fechamento_web as fw
from theme import COLORS
from ui.workers_base import WorkerCancelavel

C = COLORS
FORMAS_REMESSA = ("PIX", "PIX MAQUINETA", "CARTÃO", "DINHEIRO", "DEPÓSITO")
TOLERANCIA = 1.5


# ─────────────────────────────────────────────────────────────────────────────
# tarefa em segundo plano (a web pode demorar ou estar desligada)
# ─────────────────────────────────────────────────────────────────────────────

class _Tarefa(WorkerCancelavel):
    concluido = pyqtSignal(object)

    def __init__(self, funcao: Callable, *args, **kw):
        super().__init__()
        self._f, self._a, self._k = funcao, args, kw

    def executar(self):
        self.concluido.emit(self._f(*self._a, **self._k))


_VIVAS: set = set()   # threads rodando: sobrevivem à tela que as abriu (ex.: voltar no meio da carga)


class _ComTarefas:
    """Roda em segundo plano; a resposta só chega se a tela ainda existir."""

    def _rodar(self, funcao, *args, ok=None, falha=None, **kw):
        from PyQt6 import sip
        if not hasattr(self, "_tarefas"):
            self._tarefas = []
        t = _Tarefa(funcao, *args, **kw)
        falha = falha or (lambda m: QMessageBox.warning(self, "Plataforma Web", m))

        def viva(fn):
            return lambda v: None if sip.isdeleted(self) else fn(v)
        if ok:
            t.concluido.connect(viva(ok))
        t.erro.connect(viva(falha))

        def fim(t=t):
            _VIVAS.discard(t)
            if not sip.isdeleted(self) and t in self._tarefas:
                self._tarefas.remove(t)
        t.finished.connect(fim)
        _VIVAS.add(t)
        self._tarefas.append(t)
        t.start()
        return t


def _rotulo(texto, tam=9, cor=None, negrito=False, quebra=False):
    l = QLabel(texto)
    l.setStyleSheet(f"color:{cor or C['TEXTO']};font-size:{tam}pt;{'font-weight:700;' if negrito else ''}"
                    "background:transparent;border:none;")
    l.setWordWrap(quebra)
    l.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
    return l


def _chip(situacao: str) -> QLabel:
    cor = fw.CORES.get(situacao, C["SURFACE2"])
    l = QLabel(f"  {situacao}  ")
    texto = "#1d2330" if situacao in fw.TEXTO_ESCURO else "#ffffff"
    l.setStyleSheet(f"background:{cor};color:{texto};border-radius:4px;padding:2px 6px;font-size:8pt;"
                    "font-weight:600;border:none;")
    return l


def _botao(texto, cor=None, secundario=False):
    b = QPushButton(texto)
    b.setFixedHeight(34)
    b.setCursor(Qt.CursorShape.PointingHandCursor)
    if secundario:
        b.setObjectName("btn_secundario")
    if cor:
        b.setStyleSheet(f"QPushButton{{background:{cor};color:#fff;border:none;border-radius:6px;font-weight:600;"
                        f"padding:0 14px;}}QPushButton:hover{{background:{cor}cc;}}"
                        f"QPushButton:disabled{{background:{C['BORDA']};}}")
    return b


def _secao(titulo: str) -> tuple[QFrame, QVBoxLayout]:
    caixa = QFrame()
    caixa.setStyleSheet(f"QFrame#secao_fw{{background:{C['SURFACE']};border:1px solid {C['BORDA']};"
                        "border-radius:8px;}")
    caixa.setObjectName("secao_fw")
    lay = QVBoxLayout(caixa)
    lay.setContentsMargins(14, 10, 14, 12)
    lay.setSpacing(6)
    t = QLabel(titulo.upper())
    t.setStyleSheet(f"color:{C['CIANO']};font-size:8pt;font-weight:700;letter-spacing:1px;"
                    "background:transparent;border:none;")
    lay.addWidget(t)
    return caixa, lay


def _tabela(cabecalho: list[str], linhas: list[list], esticar: int | None = None) -> QTableWidget:
    t = QTableWidget(len(linhas), len(cabecalho))
    t.setHorizontalHeaderLabels(cabecalho)
    t.verticalHeader().setVisible(False)
    t.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
    t.setSelectionMode(QTableWidget.SelectionMode.NoSelection)
    t.setWordWrap(True)
    t.setStyleSheet("font-size:9pt;")
    for r, linha in enumerate(linhas):
        for c, valor in enumerate(linha):
            cor = None
            if isinstance(valor, tuple):
                valor, cor = valor
            it = QTableWidgetItem(str(valor))
            if cor:
                it.setForeground(QColor(cor))
            t.setItem(r, c, it)
    cab = t.horizontalHeader()
    for c in range(len(cabecalho)):
        cab.setSectionResizeMode(c, QHeaderView.ResizeMode.ResizeToContents)
    if esticar is not None:
        cab.setSectionResizeMode(esticar, QHeaderView.ResizeMode.Stretch)
    t.resizeRowsToContents()
    altura = t.horizontalHeader().height() + sum(t.rowHeight(r) for r in range(t.rowCount())) + 6
    t.setFixedHeight(min(max(altura, 40), 320))
    return t


def _valor_br(texto: str) -> str:
    """'40.00' → '40,00' (como o auditor digita)."""
    try:
        return f"{float(texto):.2f}".replace(".", ",")
    except (TypeError, ValueError):
        return ""


def _abrir_pdf(parent, id_: int, tipo: str, termo_id: str | None = None) -> None:
    QApplication.setOverrideCursor(QCursor(Qt.CursorShape.WaitCursor))
    try:
        caminho = fw.baixar_pdf(id_, tipo, termo_id)
    except fw.ErroWeb as e:
        QApplication.restoreOverrideCursor()
        QMessageBox.warning(parent, "Plataforma Web", str(e))
        return
    QApplication.restoreOverrideCursor()
    os.startfile(str(caminho))  # noqa: S606 (abre no leitor de PDF do Windows)


# ─────────────────────────────────────────────────────────────────────────────
# O DIA DA LOJA
# ─────────────────────────────────────────────────────────────────────────────

class TelaDiaFechamento(QWidget, _ComTarefas):
    """O dia da loja, no lugar do calendário; `voltar` volta à grade, `alterado` pede recarga."""
    voltar = pyqtSignal()
    alterado = pyqtSignal()

    def __init__(self, fechamento_id: int, usuario: dict, parent=None):
        super().__init__(parent)
        self._id = fechamento_id
        self._usuario = usuario
        self._d: dict | None = None
        self._campos: dict[str, QLineEdit] = {}
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        self._scroll = QScrollArea()
        self._scroll.setWidgetResizable(True)
        self._scroll.setStyleSheet("QScrollArea{border:none;background:transparent;}")
        lay.addWidget(self._scroll)
        self._mostrar_mensagem("Carregando o dia na Plataforma Web…")
        self._carregar(marcar_lido=True)

    # ── carga ────────────────────────────────────────────────────────────────
    def _mostrar_mensagem(self, texto: str) -> None:
        w = QWidget()
        l = QVBoxLayout(w)
        topo = QHBoxLayout()
        b = _botao("← Voltar ao calendário", secundario=True)
        b.clicked.connect(self.voltar)
        topo.addWidget(b)
        topo.addStretch()
        l.addLayout(topo)
        l.addStretch()
        lbl = _rotulo(texto, 10, C["TEXTO_SEC"])
        lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        l.addWidget(lbl)
        l.addStretch()
        self._scroll.setWidget(w)

    def _carregar(self, marcar_lido: bool = False) -> None:
        def buscar():
            d = fw.fechamento(self._id)
            if marcar_lido and (d["pode_analisar"] or d["pode_reconferir"]):
                fw.marcar_lido(self._id)
            return d
        self._rodar(buscar, ok=self._montar, falha=lambda m: self._mostrar_mensagem(m))

    # ── tela ─────────────────────────────────────────────────────────────────
    def _montar(self, d: dict) -> None:
        self._d = d
        self._campos = {}
        w = QWidget()
        root = QVBoxLayout(w)
        root.setContentsMargins(18, 16, 18, 16)
        root.setSpacing(10)

        # cabeçalho
        topo = QHBoxLayout()
        bv = _botao("← Voltar ao calendário", secundario=True)
        bv.clicked.connect(self.voltar)
        topo.addWidget(bv)
        topo.addSpacing(8)
        topo.addWidget(_rotulo(f"Loja {d['loja']} — caixa de {fw.data_br(d['data'])}", 13, negrito=True))
        topo.addWidget(_chip(d["situacao"]))
        topo.addStretch()
        for tipo, rot, tem in (("memorando", "Memorando (PDF)", d["tem_memorando"]),
                               ("termo", "Termo (PDF)", d["tem_termo"])):
            b = _botao(rot, secundario=True)
            b.setEnabled(tem)
            b.clicked.connect(lambda _=False, t=tipo: _abrir_pdf(self, self._id, t))
            topo.addWidget(b)
        root.addLayout(topo)
        info = f"Etapa: {d['etapa_nome']}"
        if d["atraso"]:
            info += f"  ·  etapa atrasada há {d['atraso']} dia(s)"
        info += f"  ·  Total de vendas {fw.brl(d['total'])}"
        root.addWidget(_rotulo(info, 9, C["NEGATIVO"] if d["atraso"] else C["TEXTO_SEC"]))

        # vez do auditor
        if d["pode_analisar"] or d["pode_reconferir"]:
            root.addWidget(self._formulario(d))

        # análise de remessas
        caixa, l = _secao("Análise de remessas")
        linhas = []
        for forma in FORMAS_REMESSA:
            r = d["remessas"].get(forma, {})
            dif = r.get("Diferença", 0.0)
            cor = C["NEGATIVO"] if dif < -TOLERANCIA else C["POSITIVO"] if dif > TOLERANCIA else None
            linhas.append([forma, fw.brl(r.get("Remessa", 0)), fw.brl(r.get("Saídas", 0)), (fw.brl(dif), cor)])
        l.addWidget(_tabela(["Forma", "Remessa", "Saídas", "Diferença"], linhas, esticar=0))
        root.addWidget(caixa)

        # justificativas da loja
        caixa, l = _secao("Justificativas da loja")
        if d["justificativas"]:
            linhas = [[j["forma"], j["tipo"], fw.brl(j["valor"]),
                       ("Não identificada — termo (sugestão)" if j.get("termo") else j["texto"]),
                       f"{j.get('quem', '')} {fw.data_hora_br(j.get('quando'))}"] for j in d["justificativas"]]
            l.addWidget(_tabela(["Forma", "Tipo", "Valor", "Justificativa", "Quem / quando"], linhas, esticar=3))
        else:
            l.addWidget(_rotulo("Nenhuma justificativa (sem divergência fora de ±1,50 ou ainda não enviadas).",
                                9, C["TEXTO_SEC"]))
        if d["finalizado_em"]:
            l.addWidget(_rotulo(f"Enviado ao auditor por {d['finalizado_por']} em "
                                f"{fw.data_hora_br(d['finalizado_em'])}.", 8.5, C["TEXTO_SEC"]))
        root.addWidget(caixa)

        # o que já aconteceu com o auditor
        if d["parecer"]:
            caixa, l = _secao("Análise do auditor")
            l.addWidget(_rotulo(f"{d['auditor']} em {fw.data_hora_br(d['parecer_em'])}", 8.5, C["TEXTO_SEC"]))
            l.addWidget(_rotulo(d["parecer"], quebra=True))
            ini = d["cobranca_inicial"]
            l.addWidget(_rotulo("Cobrança de termo: " + (", ".join(f"{k} {fw.brl(v)}" for k, v in ini.items())
                                                         if ini else "nenhuma"), 9, negrito=True))
            root.addWidget(caixa)
        if d["resposta"]:
            caixa, l = _secao("Resposta da loja à cobrança")
            l.addWidget(_rotulo(f"{d['resposta_por']} em {fw.data_hora_br(d['resposta_em'])}", 8.5, C["TEXTO_SEC"]))
            l.addWidget(_rotulo(d["resposta"], quebra=True))
            if d.get("resposta_valores"):
                l.addWidget(_rotulo(f"Ainda falta, segundo a loja: {fw.brl(d['valor_resposta'])}", 9, negrito=True))
            root.addWidget(caixa)
        if d["parecer_final"]:
            caixa, l = _secao("Reconferência")
            l.addWidget(_rotulo(fw.data_hora_br(d["parecer_final_em"]), 8.5, C["TEXTO_SEC"]))
            l.addWidget(_rotulo(d["parecer_final"], quebra=True))
            l.addWidget(_rotulo("Termo cobrado: " + (fw.brl(d["valor_cobranca"]) if float(d["valor_cobranca"])
                                                     else "cobrança retirada"), 9, negrito=True))
            root.addWidget(caixa)
        termos = d.get("termos") or []
        if termos:
            caixa, l = _secao("Termos")
            linhas = [[t["colaborador"], t.get("matricula") or "", t["forma"], fw.brl(t["valor"]),
                       f"{fw.data_hora_br(t['quando'])} · {t['quem']}"] for t in termos]
            linhas.append([("Total dos termos", None), "", "", (fw.brl(d["valor_termos"]), None), ""])
            l.addWidget(_tabela(["Colaborador", "Matrícula", "Forma", "Valor", "Anexado"], linhas, esticar=0))
            botoes = QHBoxLayout()
            for t in termos:
                if t.get("tem_pdf"):
                    b = _botao(f"PDF · {t['colaborador'].split(' (')[0]}", secundario=True)
                    b.clicked.connect(lambda _=False, tid=t["id"]: _abrir_pdf(self, self._id, "termo", tid))
                    botoes.addWidget(b)
            botoes.addStretch()
            l.addLayout(botoes)
            if d.get("termos_concluidos_em"):
                l.addWidget(_rotulo(f"Concluídos por {d['termos_concluidos_por']} em "
                                    f"{fw.data_hora_br(d['termos_concluidos_em'])}.", 8.5, C["TEXTO_SEC"]))
            root.addWidget(caixa)
        if d["tem_termo"]:
            caixa, l = _secao("Termo (modelo antigo)")
            l.addWidget(_rotulo(f"Anexado por {d['termo_enviado_por']} em {fw.data_hora_br(d['termo_enviado_em'])}"))
            root.addWidget(caixa)

        # etapas e log
        caixa, l = _secao("Etapas e prazos")
        linhas = [[e["nome"], e["responsavel"], fw.data_hora_br(e["inicio"]) or fw.data_br(e["inicio"]),
                   fw.data_br(e["prazo"]), fw.data_hora_br(e["fim"]), e.get("quem") or "",
                   (e["situacao"], C["NEGATIVO"] if e["atrasada"] else None)] for e in d["etapas"]]
        l.addWidget(_tabela(["Etapa", "Responsável", "Início", "Prazo", "Fim", "Quem", "Situação"], linhas, esticar=6))
        root.addWidget(caixa)
        caixa, l = _secao("Log")
        linhas = [[fw.data_hora_br(h["quando"]), h["quem"], h.get("etapa", ""), h["acao"]]
                  for h in reversed(d["historico"])]
        l.addWidget(_tabela(["Quando", "Quem", "Etapa", "O que foi feito"], linhas, esticar=3))
        root.addWidget(caixa)

        root.addStretch()
        self._scroll.setWidget(w)

    def _formulario(self, d: dict) -> QFrame:
        analise = d["pode_analisar"]
        caixa, l = _secao("Análise do auditor" if analise else "Reconferência do auditor")
        caixa.setStyleSheet(caixa.styleSheet() + f"QFrame#secao_fw{{border:2px solid {C['ACENTO']};}}")
        if analise:
            txt = ("Escreva o parecer e diga quanto cobrar de termo em cada falta. "
                   "Cobrança zero encerra o dia; com cobrança, a loja responde uma vez ou anexa o termo.")
        else:
            txt = ("A loja respondeu à cobrança. Retire a cobrança e finalize, ou peça um novo valor "
                   "(aí a loja só pode anexar o termo).")
        l.addWidget(_rotulo(txt, 9, C["TEXTO_SEC"], quebra=True))

        if d["faltas"]:
            grade = QGridLayout()
            grade.setHorizontalSpacing(12)
            for i, (forma, falta) in enumerate(d["faltas"].items()):
                grade.addWidget(_rotulo(forma, negrito=True), i, 0)
                grade.addWidget(_rotulo(f"falta {fw.brl(falta)}", 9, C["NEGATIVO"]), i, 1)
                campo = QLineEdit(_valor_br(d["valores_iniciais"].get(forma, "0")))
                campo.setFixedWidth(120)
                campo.setPlaceholderText("0,00")
                self._campos[forma] = campo
                grade.addWidget(_rotulo("cobrar termo de R$"), i, 2)
                grade.addWidget(campo, i, 3)
                sug = d["sugestao_cobranca"].get(forma)
                if analise and sug:
                    grade.addWidget(_rotulo(f"sugestão da loja: {fw.brl(sug)}", 8.5, C["TEXTO_SEC"]), i, 4)
                resto = (d.get("resposta_valores") or {}).get(forma)
                if not analise and resto is not None:
                    cobrado = d["cobranca"].get(forma, "0")
                    txt = (f"a loja diz que ainda faltam {fw.brl(resto)} (cobrado {fw.brl(cobrado)})"
                           if float(resto) != float(cobrado) else f"a loja manteve {fw.brl(resto)}")
                    grade.addWidget(_rotulo(txt, 8.5, C["TEXTO_SEC"]), i, 4)
            grade.setColumnStretch(5, 1)
            l.addLayout(grade)
        else:
            l.addWidget(_rotulo("Nenhuma falta na análise de remessas: não há termo para cobrar.", 9, C["TEXTO_SEC"]))

        if not analise and d["resposta"]:
            l.addWidget(_rotulo(f"Resposta da loja: {d['resposta']}", 9, quebra=True))
        l.addWidget(_rotulo("Parecer" if analise else "Parecer da reconferência", 9, negrito=True))
        self._parecer = QTextEdit()
        self._parecer.setFixedHeight(80)
        self._parecer.setPlaceholderText("Escreva o parecer…")
        l.addWidget(self._parecer)

        botoes = QHBoxLayout()
        botoes.addStretch()
        if analise:
            b = _botao("Concluir análise", cor=C["ACENTO"])
            b.clicked.connect(lambda: self._enviar(retirar=False))
            botoes.addWidget(b)
        else:
            b1 = _botao("Retirar cobrança e finalizar", cor=C["POSITIVO"])
            b1.clicked.connect(lambda: self._enviar(retirar=True))
            b2 = _botao("Pedir novo valor", cor=C["NEGATIVO"])
            b2.clicked.connect(lambda: self._enviar(retirar=False))
            botoes.addWidget(b1)
            botoes.addWidget(b2)
        l.addLayout(botoes)
        return caixa

    def _enviar(self, retirar: bool) -> None:
        d = self._d
        valores = {forma: c.text().strip() for forma, c in self._campos.items()}
        parecer = self._parecer.toPlainText().strip()
        if retirar:
            pergunta = "Retirar a cobrança de termo e finalizar o dia?"
        else:
            total = 0.0
            for v in valores.values():
                try:
                    total += float((v or "0").replace(".", "").replace(",", "."))
                except ValueError:
                    pass
            if d["pode_analisar"]:
                pergunta = (f"Concluir a análise cobrando termo de {fw.brl(total)}?" if total
                            else "Concluir a análise SEM cobrança de termo? O dia será encerrado.")
            else:
                if not total:
                    QMessageBox.warning(self, "Novo valor", "Informe o novo valor do termo (ou use Retirar cobrança).")
                    return
                pergunta = f"Pedir termo de {fw.brl(total)}? Depois disso a loja só poderá anexar o termo."
        if QMessageBox.question(self, "Confirmar", pergunta) != QMessageBox.StandardButton.Yes:
            return
        auditor = self._usuario.get("username") or self._usuario.get("nome") or "auditor"
        self.setEnabled(False)

        def ok(novo):
            self.setEnabled(True)
            self.alterado.emit()
            QMessageBox.information(self, "Fechamento", f"Registrado. Situação do dia: {novo['situacao']}.")
            self._montar(novo)

        def falha(msg):
            self.setEnabled(True)
            QMessageBox.warning(self, "Não foi possível registrar", msg)

        self._rodar(fw.concluir, self._id, auditor, parecer, valores, retirar, ok=ok, falha=falha)


# ─────────────────────────────────────────────────────────────────────────────
# GRADE DO PERFIL (aba "Fechamento das lojas")
# ─────────────────────────────────────────────────────────────────────────────

class _CelulaFechamento(QLabel):
    clicada = pyqtSignal(dict)

    def __init__(self, loja: str, cel: dict | None, dentro: bool, faixa: tuple[int, int]):
        super().__init__()
        self._cel = cel or {}
        self.setFixedSize(38, 26)
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        dia = self._cel.get("dia", "")
        if not dentro:
            self.setStyleSheet(f"background:{C['BG']};color:{C['TEXTO_DES']};font-size:7pt;"
                               f"border:1px dashed {C['BORDA']};border-radius:2px;")
            self.setText("·")
            self.setToolTip(f"Dia {dia}: a loja {loja} é de outro auditor neste dia "
                            f"(este perfil responde pelos dias {faixa[0]}–{faixa[1]}).")
            return
        sit = self._cel.get("situacao", fw.FUTURO)
        cor = fw.CORES.get(sit, C["SURFACE2"])
        texto = "#1d2330" if sit in fw.TEXTO_ESCURO else "#ffffff"
        borda = f"2px solid {C['NEGATIVO']}" if self._cel.get("atraso") else "1px solid #1e2333"
        if sit == fw.FUTURO:
            texto, borda = C["TEXTO_DES"], f"1px solid {C['BORDA']}"
        self.setStyleSheet(f"background:{cor};color:{texto};font-size:7.5pt;font-weight:700;"
                           f"border:{borda};border-radius:2px;")
        letra = self._cel.get("letra", "")
        if self._cel.get("nao_lidas"):
            letra = f"● {letra}".strip()
        self.setText(letra)
        dica = f"Loja {loja} — {fw.data_br(self._cel.get('data'))}: {sit}"
        if self._cel.get("atraso"):
            dica += f" (etapa atrasada há {self._cel['atraso']} dia(s))"
        if self._cel.get("nao_lidas"):
            dica += "\nNovidade da loja — clique para abrir."
        self.setToolTip(dica)
        if self._cel.get("fechamento_id"):
            self.setCursor(QCursor(Qt.CursorShape.PointingHandCursor))

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton and self._cel:
            self.clicada.emit(self._cel)


class GradeFechamento(QWidget, _ComTarefas):
    """Lojas do perfil × dias do mês com a situação do fechamento enviado pela web."""

    def __init__(self, perfil: dict, usuario: dict, faixas: dict[str, tuple[int, int]], parent=None):
        super().__init__(parent)
        self._perfil, self._usuario, self._faixas = perfil, usuario, faixas
        try:
            self._ano, self._mes, self._n_dias = fw.mes_do_perfil(perfil.get("mes", ""))
        except (ValueError, IndexError):
            hoje = date.today()
            self._ano, self._mes, self._n_dias = hoje.year, hoje.month, 31
        self._lojas = fw.lojas_dos_perfis([perfil])
        self._dia: TelaDiaFechamento | None = None

        # página 0 = calendário; página 1 = o dia da loja (substitui o calendário)
        fora = QVBoxLayout(self)
        fora.setContentsMargins(0, 0, 0, 0)
        self._pilha = QStackedWidget()
        fora.addWidget(self._pilha)
        pagina = QWidget()
        self._pilha.addWidget(pagina)
        root = QVBoxLayout(pagina)
        root.setContentsMargins(0, 4, 0, 0)
        root.setSpacing(6)
        topo = QHBoxLayout()
        legenda = QHBoxLayout()
        legenda.setSpacing(6)
        for s in fw.LEGENDA:
            legenda.addWidget(_chip(s))
        topo.addLayout(legenda)
        topo.addStretch()
        self._status = _rotulo("", 8.5, C["TEXTO_SEC"])
        topo.addWidget(self._status)
        b = _botao("Atualizar", secundario=True)
        b.clicked.connect(self.carregar)
        topo.addWidget(b)
        root.addLayout(topo)
        root.addWidget(_rotulo("Clique no dia para abrir o fechamento da loja. Letras: J justificativa pendente · "
                               "A em análise · C cobrança de termo · R em reconferência · T termo pendente · "
                               "! em atraso · ● novidade da loja · contorno vermelho = etapa fora do prazo.",
                               8.5, C["TEXTO_SEC"], quebra=True))

        self._scroll = QScrollArea()
        self._scroll.setWidgetResizable(True)
        self._scroll.setStyleSheet("border:none;background:transparent;")
        root.addWidget(self._scroll, 1)

        self._timer = QTimer(self)
        self._timer.setInterval(60_000)
        self._timer.timeout.connect(lambda: self.isVisible() and self._dia is None and self.carregar())
        self._timer.start()
        self.carregar()

    def carregar(self) -> None:
        if not self._lojas:
            self._status.setText("Perfil sem lojas.")
            return
        self._status.setText("Atualizando…")
        self._rodar(fw.situacao, self._lojas, self._ano, self._mes, ok=self._montar,
                    falha=lambda m: self._status.setText(m))

    def _montar(self, dados: dict) -> None:
        self._status.setText(f"Atualizado às {datetime.now():%H:%M}")
        w = QWidget()
        w.setStyleSheet("background:transparent;")
        lay = QVBoxLayout(w)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)

        cab = QHBoxLayout()
        cab.setSpacing(1)
        lbl = QLabel("LOJA")
        lbl.setFixedSize(90, 24)
        lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lbl.setStyleSheet(f"background:{C['BG']};color:{C['CIANO']};font-size:7.5pt;font-weight:700;"
                          f"border:1px solid {C['BORDA']};")
        cab.addWidget(lbl)
        for d in range(1, self._n_dias + 1):
            domingo = date(self._ano, self._mes, d).weekday() == 6
            l = QLabel(str(d))
            l.setFixedSize(38, 24)
            l.setAlignment(Qt.AlignmentFlag.AlignCenter)
            l.setStyleSheet(f"background:{'#1a0a0a' if domingo else C['BG']};color:{C['TEXTO_SEC']};"
                            f"font-size:7.5pt;font-weight:700;border:1px solid {C['BORDA']};")
            cab.addWidget(l)
        cab.addStretch()
        lay.addLayout(cab)

        com_auditor = 0
        for loja in self._lojas:
            linha = QHBoxLayout()
            linha.setSpacing(1)
            nome = QLabel(loja)
            nome.setFixedSize(90, 26)
            nome.setAlignment(Qt.AlignmentFlag.AlignCenter)
            nome.setStyleSheet(f"background:{C['SURFACE']};color:{C['TEXTO']};font-size:8pt;"
                               f"border:1px solid {C['BORDA']};")
            linha.addWidget(nome)
            ini, fim = self._faixas.get(loja, (1, self._n_dias))
            celulas = {c["dia"]: c for c in dados["lojas"].get(loja, [])}
            for d in range(1, self._n_dias + 1):
                c = celulas.get(d)
                dentro = ini <= d <= fim
                if c and dentro and c["com_auditor"]:
                    com_auditor += 1
                cel = _CelulaFechamento(loja, c, dentro, (ini, fim))
                if dentro:
                    cel.clicada.connect(self._abrir)
                linha.addWidget(cel)
            linha.addStretch()
            lay.addLayout(linha)
        lay.addStretch()
        if com_auditor:
            self._status.setText(self._status.text() + f"  ·  {com_auditor} dia(s) aguardando você")
        self._scroll.setWidget(w)

    def _abrir(self, cel: dict) -> None:
        if not cel.get("fechamento_id"):
            sit = cel.get("situacao", "")
            msg = {fw.DOMINGO: "Domingo: a loja não abre.", fw.FUTURO: "Este dia ainda não chegou."}.get(
                sit, f"{sit}: a loja ainda não enviou o memorando deste dia.")
            QMessageBox.information(self, "Fechamento", msg)
            return
        self.abrir_dia(cel["fechamento_id"])

    def abrir_dia(self, fechamento_id: int) -> None:
        """Mostra o dia da loja no lugar do calendário."""
        self._fechar_dia()
        self._dia = TelaDiaFechamento(fechamento_id, self._usuario, self)
        self._dia.voltar.connect(self._voltar_ao_calendario)
        self._pilha.addWidget(self._dia)
        self._pilha.setCurrentWidget(self._dia)

    def _fechar_dia(self) -> None:
        if self._dia is not None:
            self._pilha.removeWidget(self._dia)
            self._dia.hide()
            self._dia.deleteLater()
            self._dia = None

    def _voltar_ao_calendario(self) -> None:
        self._fechar_dia()
        self._pilha.setCurrentIndex(0)
        self.carregar()



# ─────────────────────────────────────────────────────────────────────────────
# NOVIDADES DAS LOJAS (sininho no cabeçalho, ao lado de "Módulos")
# ─────────────────────────────────────────────────────────────────────────────

G_SINO = ""


class PainelNovidades(QFrame):
    """Tela flutuante com as novidades, no mesmo padrão visual da tela do dia."""
    abrir = pyqtSignal(dict)
    atualizar = pyqtSignal()

    LARGURA = 440

    def __init__(self, msgs: list[dict], erro: str = "", parent=None):
        super().__init__(parent, Qt.WindowType.Popup | Qt.WindowType.FramelessWindowHint)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
        self.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose)
        fora = QVBoxLayout(self)
        fora.setContentsMargins(0, 0, 0, 0)
        caixa = QFrame()
        caixa.setObjectName("painel_novidades")
        caixa.setStyleSheet(f"QFrame#painel_novidades{{background:{C['BG']};border:1px solid {C['BORDA']};"
                            "border-radius:10px;}")
        fora.addWidget(caixa)
        lay = QVBoxLayout(caixa)
        lay.setContentsMargins(14, 12, 14, 12)
        lay.setSpacing(8)

        topo = QHBoxLayout()
        topo.addWidget(_rotulo("Novidades das lojas (TESTE)", 11, negrito=True))
        if msgs:
            topo.addWidget(_rotulo(f"{len(msgs)}", 9, C["NEGATIVO"], negrito=True))
        topo.addStretch()
        b = _botao("Atualizar", secundario=True)
        b.clicked.connect(lambda: (self.atualizar.emit(), self.close()))
        topo.addWidget(b)
        lay.addLayout(topo)

        if erro:
            lay.addWidget(_rotulo(erro, 9, C["NEGATIVO"], quebra=True))
        elif not msgs:
            vazio, l = _secao("Tudo em dia")
            l.addWidget(_rotulo("Nenhuma novidade das lojas. Quando uma loja enviar justificativas, responder "
                                "a uma cobrança ou anexar um termo, aparece aqui.", 9, C["TEXTO_SEC"], quebra=True))
            lay.addWidget(vazio)
        else:
            area = QScrollArea()
            area.setWidgetResizable(True)
            area.setStyleSheet("QScrollArea{border:none;background:transparent;}")
            lista = QWidget()
            lista.setStyleSheet("background:transparent;")
            ll = QVBoxLayout(lista)
            ll.setContentsMargins(0, 0, 4, 0)
            ll.setSpacing(8)
            for m in msgs[:30]:
                ll.addWidget(self._cartao(m))
            ll.addStretch()
            area.setWidget(lista)
            area.setFixedHeight(min(420, 104 * min(len(msgs), 4) + 8))
            lay.addWidget(area)
        self.setFixedWidth(self.LARGURA)

    def _cartao(self, m: dict) -> QFrame:
        cartao, l = _secao(f"Loja {m['loja']} · caixa de {fw.data_br(m['data'])}")
        l.addWidget(_rotulo(m["texto"], 9, quebra=True))
        base = QHBoxLayout()
        if m.get("situacao"):
            base.addWidget(_chip(m["situacao"]))
        base.addWidget(_rotulo(fw.data_hora_br(m.get("criada_em")), 8.5, C["TEXTO_SEC"]))
        base.addStretch()
        b = _botao("Abrir o dia", cor=C["ACENTO"])
        b.clicked.connect(lambda _=False, m=m: (self.abrir.emit(m), self.close()))
        base.addWidget(b)
        l.addLayout(base)
        return cartao


class BotaoNovidades(QPushButton, _ComTarefas):
    """Sininho do cabeçalho: conta as novidades (consulta a web a cada minuto) e abre o painel."""
    abrir_dia = pyqtSignal(dict)

    INTERVALO = 60_000

    def __init__(self, usuario: dict, parent=None):
        super().__init__(parent)
        self._usuario = usuario
        self._lojas: list[str] | None = None
        self._msgs: list[dict] = []
        self._erro = ""
        self._anterior = 0
        self.setObjectName("cab_botao")
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        from plataforma.ui.icones import icone_glifo
        self.setIcon(icone_glifo(G_SINO, "#FFFFFF", 14))
        self.clicked.connect(self._abrir_painel)
        self._pintar()
        self._timer = QTimer(self)
        self._timer.setInterval(self.INTERVALO)
        self._timer.timeout.connect(self.atualizar)
        self._timer.start()
        self.atualizar()

    def _pintar(self) -> None:
        n = len(self._msgs)
        self.setText(f"  {n}" if n else "")
        self.setToolTip(self._erro or (f"{n} novidade(s) das lojas (TESTE)" if n else "Novidades das lojas (TESTE)"))
        # com novidade: fundo vermelho; sem: o estilo do cabeçalho (cab_botao)
        self.setStyleSheet(f"QPushButton#cab_botao{{background:{C['NEGATIVO']};border-color:{C['NEGATIVO']};"
                           "color:#fff;font-weight:700;}" if n else "")

    def atualizar(self) -> None:
        if getattr(self, "_tarefas", None):
            return                                   # a anterior ainda não voltou

        def buscar():
            if self._lojas is None:
                from core.controle_logic import carregar_perfis
                self._lojas = fw.lojas_dos_perfis(carregar_perfis(self._usuario), fw.meses_recentes(date.today()))
            return fw.notificacoes(self._lojas)

        def falha(msg):
            self._msgs, self._erro = [], msg
            self._pintar()

        self._rodar(buscar, ok=self._receber, falha=falha)

    def _receber(self, msgs: list) -> None:
        self._msgs, self._erro = msgs, ""
        self._pintar()
        if len(msgs) > self._anterior and self.window():
            QApplication.alert(self.window(), 0)     # pisca na barra de tarefas
        self._anterior = len(msgs)

    def _abrir_painel(self) -> None:
        p = PainelNovidades(self._msgs, self._erro, self.window())
        p.abrir.connect(self.abrir_dia)
        p.atualizar.connect(self.atualizar)
        p.adjustSize()
        canto = self.mapToGlobal(self.rect().bottomRight())
        p.move(canto.x() - p.width(), canto.y() + 6)
        p.show()
