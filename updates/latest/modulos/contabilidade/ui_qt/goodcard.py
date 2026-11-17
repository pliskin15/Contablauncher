"""
ui_qt/goodcard.py — Vendas GOODCARD em PyQt6, no padrão das conciliações do Prisma.

Regras: core/goodcard.py (as mesmas da tela antiga core/lojas.py). Fluxo:
    loja (filtro por regional) → arquivos (Vendas, Razão Goodcard, Razão 2157 opcional) → Conciliar
    → tabela com status, busca e filtro → duplo clique: detalhes, ou ajuste manual na não encontrada
    → Exportar Excel. Embaixo, o resumo de cada loja (mês/ano); clicar num card abre a loja.
A conciliação de cada loja fica salva em core/lojas_data.json, como antes.
"""
from __future__ import annotations

import logging
import os
import re
from datetime import datetime
from typing import Callable

from PyQt6.QtCore import Qt, QThread, QTimer, pyqtSignal
from PyQt6.QtWidgets import (
    QComboBox, QFileDialog, QFrame, QGroupBox, QHBoxLayout, QLabel, QLineEdit, QMessageBox, QPushButton,
    QScrollArea, QToolButton, QVBoxLayout, QWidget,
)

from compartilhado.conciliacao.tela_base import SeletorArquivo
from compartilhado.conciliacao.tela_comum import (
    ROW_INDEX_ROLE, _ajustar_colunas, _badge, _btn, _cell, _label_secao, _tabela,
)
from core import goodcard as regras

log = logging.getLogger(__name__)

FILTRO_EXCEL = "Excel (*.xlsx *.xls);;Todos (*.*)"
TODAS = "Todas"
MESES = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]

# status_tag das regras → cor das conciliações do Prisma
COR_STATUS = {"verde": "conciliado", "amarelo": "parcial", "vermelho": "pendente",
              "cinza": "ignorado", "roxo": "outra_conta"}
ROTULO_STATUS = {"verde": "OK", "amarelo": "Atenção", "vermelho": "Não encontrado",
                 "cinza": "Fora do período", "roxo": "Na 2157"}
CHIP_STATUS = {"verde": "ok", "vermelho": "ruim"}
COLUNAS = ["Data", "NF / Doc", "Cliente", "Valor venda", "Conta partida", "Status", "Observação"]
DIREITA = Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter


def _brl(v) -> str:
    return "R$ " + regras._brl(v)


def status_legivel(r: dict) -> str:
    """'✔ OK (Manual)' → 'OK (Manual)': o símbolo vira emoji colorido na tabela; a cor já diz o status.
    (O texto salvo/exportado continua com o símbolo — o Resumo do Excel conta por ele.)"""
    return str(r.get("status", "—")).lstrip("✔⚠✖—↪ ️") or "—"


# ─────────────────────────────────────────────────────────────────────────────
# Trabalho em segundo plano (Supabase e leitura das planilhas não travam a tela)
# ─────────────────────────────────────────────────────────────────────────────
class _Tarefa(QThread):
    pronto = pyqtSignal(object)
    falhou = pyqtSignal(str)

    def __init__(self, fn: Callable[[], object], parent=None):
        super().__init__(parent)
        self._fn = fn

    def run(self) -> None:
        try:
            self.pronto.emit(self._fn())
        except Exception as e:                      # noqa: BLE001 — a mensagem vai para o usuário
            log.warning("GOODCARD: falha em segundo plano", exc_info=True)
            self.falhou.emit(str(e))


def conciliar_arquivos(p_vendas: str, p_razao: str, p_2157: str = "") -> dict:
    """Lê as bases e concilia (mesma sequência da janela de importação antiga)."""
    df_v = regras._ler_vendas(p_vendas)
    df_c, meta = regras._ler_razao(p_razao)
    df_c2, meta2 = (regras._ler_razao(p_2157) if p_2157 else (None, None))
    rows, aviso = regras.conciliar_bases(df_v, df_c, meta or {}, df_c2)
    resumos = {"vendas": regras._resumo_vendas(df_v), "razao": regras._resumo_razao(df_c, meta)}
    if df_c2 is not None:
        resumos["2157"] = regras._resumo_razao(df_c2, meta2)
    return {"rows": rows, "aviso": aviso, "resumos": resumos}


# ─────────────────────────────────────────────────────────────────────────────
# Diálogos
# ─────────────────────────────────────────────────────────────────────────────
def _dialogo_base():
    from ui_qt.perfil import _Dialogo
    return _Dialogo


def dialogo_detalhes(r: dict, parent=None):
    """Venda e lançamento(s) do razão de uma linha (somente leitura)."""
    dlg = _dialogo_base()("Detalhes da conciliação", parent)
    dlg.setMinimumSize(560, 560)
    area = QScrollArea()
    area.setWidgetResizable(True)
    area.setFrameShape(QFrame.Shape.NoFrame)
    corpo = QWidget()
    lay = QVBoxLayout(corpo)
    lay.setContentsMargins(0, 0, 8, 0)
    lay.setSpacing(4)

    def secao(txt):
        lay.addSpacing(8)
        lay.addWidget(_label_secao(txt))

    def linha(rot, val):
        h = QHBoxLayout()
        a = QLabel(rot)
        a.setObjectName("label_sec")
        a.setFixedWidth(130)
        a.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)
        b = QLabel(str(val) if str(val).strip() else "—")
        b.setWordWrap(True)
        b.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        h.addWidget(a)
        h.addWidget(b, 1)
        lay.addLayout(h)

    secao("Venda")
    for rot, val in [
        ("Data", f"{r.get('data', '—')} {r.get('hora', '')}".strip()),
        ("NF / Doc", r.get("doc", "—")),
        ("Cliente", r.get("cliente") or "—"),
        ("Placa / OS", f"{r.get('placa') or '—'}  /  {r.get('ordem') or '—'}"),
        ("Cód. de venda", r.get("cod_venda") or "—"),
        ("Valor da venda", _brl(r["valor_venda"])),
        ("Status", status_legivel(r)),
        ("Critério", r.get("criterio", "—")),
        ("Observação", r.get("obs") or "—"),
    ]:
        linha(rot, val)

    secao("Contabilidade")
    linhas = r.get("linhas_contab") or ([r["linha_contab"]] if r.get("linha_contab") else [])
    if not linhas:
        v = QLabel("Nenhum lançamento contábil encontrado.")
        v.setObjectName("valor_negativo")
        lay.addWidget(v)
    for k, lc in enumerate(linhas, start=1):
        if len(linhas) > 1:
            t = QLabel(f"Lançamento {k}")
            t.setObjectName("label_sec")
            lay.addSpacing(4)
            lay.addWidget(t)
        for col, val in lc.items():
            if str(val).strip():
                linha(col, val)
    lay.addStretch(1)
    area.setWidget(corpo)
    dlg._lay.addWidget(area, 1)
    rod = QHBoxLayout()
    rod.addStretch(1)
    fechar = QPushButton("Fechar")
    fechar.setDefault(True)
    fechar.clicked.connect(dlg.accept)
    rod.addWidget(fechar)
    dlg._lay.addSpacing(8)
    dlg._lay.addLayout(rod)
    return dlg


def dialogo_ajuste(r: dict, parent=None):
    """Ajuste manual de uma venda não encontrada (regra: core.goodcard.aplicar_ajuste)."""
    dlg = _dialogo_base()("Ajuste manual", parent)
    info = QLabel(f"Venda de {r.get('data', '—')}  ·  {_brl(r['valor_venda'])}  ·  {r.get('doc', '—')}\n"
                  "Informe o lançamento encontrado à mão — a venda passa a contar como conciliada.")
    info.setObjectName("tela_sub")
    info.setWordWrap(True)
    dlg._lay.addWidget(info)
    dlg.data = dlg.campo("Data contábil (dd/mm/aaaa)", r.get("ajuste_data", ""))
    dlg.conta = dlg.campo("Conta partida *", r.get("ajuste_conta", ""))
    dlg.valor = dlg.campo("Valor (vazio = valor da venda)", r.get("ajuste_valor", ""))

    def salvar():
        try:
            regras.aplicar_ajuste(r, dlg.data.text(), dlg.conta.text(), dlg.valor.text())
        except ValueError as e:
            dlg.mostrar_erro(str(e))
            dlg.conta.setFocus()
            return
        dlg.accept()

    dlg.rodape("Salvar ajuste", salvar)
    dlg.conta.setFocus()
    return dlg


# ─────────────────────────────────────────────────────────────────────────────
# Card de resumo de uma loja
# ─────────────────────────────────────────────────────────────────────────────
class CardLoja(QFrame):
    clicked = pyqtSignal(str)

    def __init__(self, loja: str, res: dict, atual: bool = False, parent=None):
        super().__init__(parent)
        self.loja = loja
        self.setObjectName("kpi")
        self.setProperty("atual", "sim" if atual else "nao")
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFixedWidth(210)
        self.setFixedHeight(108)
        self.setToolTip(f"Abrir a conciliação de {loja}")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(12, 8, 12, 8)
        lay.setSpacing(3)
        nome = QLabel(loja)
        nome.setObjectName("grupo_titulo")
        nome.setWordWrap(True)
        lay.addWidget(nome)
        if res["vendas"]:
            total = QLabel(f"{_brl(res['total'])}  ·  {res['vendas']} venda(s)")
            total.setObjectName("kpi_rotulo")
            lay.addWidget(total)
            n = res["divergencias"]
            chip = _badge("Tudo OK" if n == 0 else f"{n} divergência{'s' if n > 1 else ''}",
                          "ok" if n == 0 else "ruim")
            h = QHBoxLayout()
            h.addWidget(chip)
            h.addStretch(1)
            lay.addLayout(h)
            if res["fora"]:
                f = QLabel(f"+ {res['fora']} fora do período")
                f.setObjectName("tela_sub")
                lay.addWidget(f)
        else:
            vazio = QLabel(f"{res['fora']} venda(s) fora do período" if res["fora"] else "Sem dados no período")
            vazio.setObjectName("tela_sub")
            vazio.setWordWrap(True)
            lay.addWidget(vazio)
        lay.addStretch(1)

    def mousePressEvent(self, ev):
        if ev.button() == Qt.MouseButton.LeftButton:
            self.clicked.emit(self.loja)
        super().mousePressEvent(ev)


# ─────────────────────────────────────────────────────────────────────────────
# Tela
# ─────────────────────────────────────────────────────────────────────────────
class TelaGoodcard(QWidget):
    voltar = pyqtSignal()

    def __init__(self, buscar_lojas: Callable[[], list] | None = None,
                 carregar: Callable[[], dict] | None = None,
                 salvar: Callable[[dict], None] | None = None, parent=None):
        super().__init__(parent)
        self._buscar_lojas = buscar_lojas or regras._fetch_lojas_supabase
        self._salvar_dados = salvar or regras._save_data
        self._dados = (carregar or regras._load_data)()
        self._dados.setdefault("conciliacoes", {})
        self._lojas: list[dict] = []
        self._loja: str | None = None
        self._rows: list[dict] = []
        self._tarefas: list[_Tarefa] = []
        self._montar()
        QTimer.singleShot(0, self.recarregar_lojas)

    # ── layout ──
    def _montar(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(10)

        topo = QHBoxLayout()
        tt = QVBoxLayout()
        tt.setSpacing(2)
        t = QLabel("Vendas GOODCARD")
        t.setObjectName("tela_titulo")
        s = QLabel("Vendas Goodcard × Razão da conta Goodcard, loja a loja")
        s.setObjectName("tela_sub")
        tt.addWidget(t)
        tt.addWidget(s)
        topo.addLayout(tt)
        topo.addStretch(1)
        b_voltar = _btn("Voltar", largura=90)
        b_voltar.setObjectName("btn_secundario")
        b_voltar.setToolTip("Voltar ao início")
        b_voltar.clicked.connect(self.voltar)
        topo.addWidget(b_voltar, 0, Qt.AlignmentFlag.AlignTop)
        raiz.addLayout(topo)

        # loja
        lj = QHBoxLayout()
        lj.setSpacing(8)
        lj.addWidget(self._rotulo("Regional"))
        self.cb_regional = QComboBox()
        self.cb_regional.setMinimumWidth(130)
        self.cb_regional.currentTextChanged.connect(self._ao_mudar_regional)
        lj.addWidget(self.cb_regional)
        lj.addSpacing(8)
        lj.addWidget(self._rotulo("Loja"))
        self.cb_loja = QComboBox()
        self.cb_loja.setMinimumWidth(280)
        self.cb_loja.setPlaceholderText("Escolha a loja")
        self.cb_loja.currentTextChanged.connect(self._ao_mudar_loja)
        lj.addWidget(self.cb_loja)
        self.btn_recarregar = QToolButton()
        self.btn_recarregar.setText("")
        self.btn_recarregar.setObjectName("icone_tela")
        self.btn_recarregar.setToolTip("Recarregar as lojas do banco")
        self.btn_recarregar.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_recarregar.setFixedSize(34, 34)
        self.btn_recarregar.clicked.connect(self.recarregar_lojas)
        lj.addWidget(self.btn_recarregar)
        self.lbl_cnpj = QLabel()
        self.lbl_cnpj.setObjectName("tela_sub")
        lj.addSpacing(6)
        lj.addWidget(self.lbl_cnpj)
        lj.addStretch(1)
        raiz.addLayout(lj)

        # arquivos
        grp = QGroupBox("Arquivos da loja")
        gl = QVBoxLayout(grp)
        gl.setContentsMargins(14, 16, 14, 12)
        gl.setSpacing(6)
        self.arq_vendas = SeletorArquivo("Vendas Goodcard", FILTRO_EXCEL)
        self.arq_razao = SeletorArquivo("Razão Goodcard", FILTRO_EXCEL)
        self.arq_2157 = SeletorArquivo("Razão 2157", FILTRO_EXCEL)
        self.arq_2157._campo.setPlaceholderText("Opcional — procura ali as vendas lançadas na conta errada")
        for a in (self.arq_vendas, self.arq_razao, self.arq_2157):
            a._campo.textChanged.connect(self._atualizar_botoes)
            gl.addWidget(a)
        acoes = QHBoxLayout()
        self.lbl_arquivos = QLabel("Escolha a loja e as duas bases para conciliar.")
        self.lbl_arquivos.setObjectName("tela_sub")
        self.lbl_arquivos.setWordWrap(True)
        acoes.addWidget(self.lbl_arquivos, 1)
        self.btn_exportar = _btn("Exportar Excel", largura=130)
        self.btn_exportar.setObjectName("btn_secundario")
        self.btn_exportar.clicked.connect(self._exportar)
        self.btn_conciliar = _btn("Conciliar", largura=130)
        self.btn_conciliar.clicked.connect(self._conciliar)
        acoes.addWidget(self.btn_exportar)
        acoes.addWidget(self.btn_conciliar)
        gl.addLayout(acoes)
        raiz.addWidget(grp)

        # status + filtros
        filtros = QHBoxLayout()
        filtros.setSpacing(6)
        self.lbl_loja = _label_secao("Conciliação")
        filtros.addWidget(self.lbl_loja)
        filtros.addSpacing(6)
        self.chips: dict[str, QLabel] = {}
        for tag in ("verde", "amarelo", "vermelho", "cinza", "roxo"):
            c = _badge("", CHIP_STATUS.get(tag, "neutro"))
            self.chips[tag] = c
            filtros.addWidget(c)
        filtros.addStretch(1)
        self.cb_status = QComboBox()
        self.cb_status.addItem("Todos os status", None)
        for tag, rot in ROTULO_STATUS.items():
            self.cb_status.addItem(rot, tag)
        self.cb_status.currentIndexChanged.connect(self._preencher_tabela)
        filtros.addWidget(self.cb_status)
        self.busca = QLineEdit()
        self.busca.setPlaceholderText("Buscar NF, cliente, placa, observação…")
        self.busca.setClearButtonEnabled(True)
        self.busca.setFixedHeight(34)
        self.busca.setMinimumWidth(260)
        self.busca.textChanged.connect(self._preencher_tabela)
        filtros.addWidget(self.busca)
        raiz.addLayout(filtros)

        self.tabela = _tabela(COLUNAS)
        self.tabela.itemDoubleClicked.connect(lambda it: self._abrir_linha(it.row()))
        self.tabela.setToolTip("Duplo clique: detalhes  ·  numa venda não encontrada, ajuste manual")
        raiz.addWidget(self.tabela, 1)
        self.lbl_vazio = QLabel()
        self.lbl_vazio.setObjectName("tela_sub")
        self.lbl_vazio.setAlignment(Qt.AlignmentFlag.AlignCenter)
        raiz.addWidget(self.lbl_vazio)

        # resumo das lojas
        rs = QHBoxLayout()
        rs.setSpacing(8)
        rs.addWidget(_label_secao("Resumo das lojas"))
        rs.addSpacing(8)
        rs.addWidget(self._rotulo("Mês"))
        self.cb_mes = QComboBox()
        self.cb_mes.addItem("Todos", None)
        for i, m in enumerate(MESES, start=1):
            self.cb_mes.addItem(f"{i:02d} · {m}", f"{i:02d}")
        rs.addWidget(self.cb_mes)
        rs.addWidget(self._rotulo("Ano"))
        self.cb_ano = QComboBox()
        self.cb_ano.addItem("Todos", None)
        for a in range(2020, datetime.now().year + 2):
            self.cb_ano.addItem(str(a), str(a))
        rs.addWidget(self.cb_ano)
        rs.addStretch(1)
        self.cb_mes.currentIndexChanged.connect(self._preencher_cards)
        self.cb_ano.currentIndexChanged.connect(self._preencher_cards)
        raiz.addLayout(rs)

        self.area_cards = QScrollArea()
        self.area_cards.setWidgetResizable(True)
        self.area_cards.setFrameShape(QFrame.Shape.NoFrame)
        self.area_cards.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.area_cards.setFixedHeight(120)
        self._cards_host = QWidget()
        self._cards_lay = QHBoxLayout(self._cards_host)
        self._cards_lay.setContentsMargins(0, 0, 0, 0)
        self._cards_lay.setSpacing(10)
        self.area_cards.setWidget(self._cards_host)
        raiz.addWidget(self.area_cards)

        self.lbl_status = QLabel()
        self.lbl_status.setObjectName("tela_sub")
        raiz.addWidget(self.lbl_status)

        self._preencher_tabela()
        self._atualizar_botoes()

    @staticmethod
    def _rotulo(txt: str) -> QLabel:
        lb = QLabel(txt)
        lb.setObjectName("label_sec")
        return lb

    # ── segundo plano ──
    def _rodar(self, fn, pronto, falhou) -> _Tarefa:
        t = _Tarefa(fn, self)
        t.pronto.connect(pronto)
        t.falhou.connect(falhou)
        t.finished.connect(lambda t=t: self._tarefas.remove(t) if t in self._tarefas else None)
        self._tarefas.append(t)
        t.start()
        return t

    def ocupado(self) -> bool:
        return any(t.isRunning() for t in self._tarefas)

    # ── lojas ──
    def recarregar_lojas(self) -> None:
        self.btn_recarregar.setEnabled(False)
        self.lbl_status.setText("Carregando lojas do banco de dados…")
        self._rodar(self._buscar_lojas, self._lojas_carregadas, self._lojas_falharam)

    def _lojas_carregadas(self, lojas) -> None:
        self.btn_recarregar.setEnabled(True)
        self._lojas = list(lojas or [])
        atual = self.cb_regional.currentText()
        regionais = sorted({l["regional"] for l in self._lojas if l.get("regional")})
        self.cb_regional.blockSignals(True)
        self.cb_regional.clear()
        self.cb_regional.addItems([TODAS] + regionais)
        self.cb_regional.setCurrentText(atual if atual in regionais else TODAS)
        self.cb_regional.blockSignals(False)
        self._preencher_lojas()
        self._preencher_cards()
        self.lbl_status.setText(f"{len(self._lojas)} loja(s) carregada(s) do banco."
                                + ("" if self._loja else " Escolha uma loja para começar."))

    def _lojas_falharam(self, msg: str) -> None:
        self.btn_recarregar.setEnabled(True)
        self.lbl_status.setText("Não foi possível carregar as lojas.")
        QMessageBox.critical(self, "Vendas GOODCARD", f"Não foi possível carregar as lojas:\n{msg}")

    def _nomes_filtrados(self) -> list[str]:
        reg = self.cb_regional.currentText()
        return [l["loja"] for l in self._lojas if reg in ("", TODAS) or l.get("regional") == reg]

    def _preencher_lojas(self) -> None:
        nomes = self._nomes_filtrados()
        self.cb_loja.blockSignals(True)
        self.cb_loja.clear()
        self.cb_loja.addItems(nomes)
        self.cb_loja.setCurrentIndex(nomes.index(self._loja) if self._loja in nomes else -1)
        self.cb_loja.blockSignals(False)
        if self._loja not in nomes:
            self._selecionar(None)

    def _ao_mudar_regional(self, _txt: str) -> None:
        self._preencher_lojas()

    def _ao_mudar_loja(self, nome: str) -> None:
        self._selecionar(nome or None)

    def selecionar_loja(self, nome: str) -> None:
        """Escolhe a loja (também pelo card do resumo), ajustando a regional se preciso."""
        if nome not in self._nomes_filtrados():
            self.cb_regional.setCurrentText(TODAS)
        self.cb_loja.setCurrentText(nome)

    def _selecionar(self, nome: str | None) -> None:
        if nome == self._loja:
            return
        self._loja = nome
        info = next((l for l in self._lojas if l["loja"] == nome), {})
        self.lbl_cnpj.setText(f"CNPJ {info['cnpj']}" if info.get("cnpj") else "")
        self._rows = self._dados["conciliacoes"].get(nome, []) if nome else []
        self.lbl_loja.setText(f"Conciliação · {nome}" if nome else "Conciliação")
        self.lbl_arquivos.setText(
            "Escolha as duas bases e clique em Conciliar." if nome else "Escolha a loja e as duas bases para conciliar.")
        self._preencher_tabela()
        self._preencher_cards()
        self._atualizar_botoes()
        if nome:
            self.lbl_status.setText(f"{nome}: {len(self._rows)} venda(s) da última conciliação salva."
                                    if self._rows else f"{nome}: ainda sem conciliação salva.")

    # ── ações ──
    def _atualizar_botoes(self) -> None:
        pronto = bool(self._loja and self.arq_vendas.texto() and self.arq_razao.texto())
        livre = not self.ocupado()
        self.btn_conciliar.setEnabled(pronto and livre)
        self.btn_conciliar.setToolTip("" if pronto else "Escolha a loja, a base de Vendas e o Razão Goodcard")
        self.btn_exportar.setEnabled(bool(self._loja and self._rows) and livre)

    def _conciliar(self) -> None:
        if not self.btn_conciliar.isEnabled():
            return
        loja = self._loja
        pv, pr, p2 = self.arq_vendas.texto(), self.arq_razao.texto(), self.arq_2157.texto()
        self.btn_conciliar.setText("Conciliando…")
        self.lbl_status.setText(f"{loja}: lendo as planilhas e conciliando…")
        self._rodar(lambda: conciliar_arquivos(pv, pr, p2),
                    lambda res, loja=loja: self._conciliado(loja, res), self._falhou_conciliar)
        self._atualizar_botoes()

    def _fim_conciliar(self) -> None:
        self.btn_conciliar.setText("Conciliar")
        QTimer.singleShot(0, self._atualizar_botoes)

    def _falhou_conciliar(self, msg: str) -> None:
        self._fim_conciliar()
        self.lbl_status.setText("Conciliação não gerada — verifique as bases.")
        QMessageBox.critical(self, "Erro na conciliação", msg)

    def _conciliado(self, loja: str, res: dict) -> None:
        self._fim_conciliar()
        rows = res["rows"]
        self._dados["conciliacoes"][loja] = rows
        self._persistir()
        partes = [f"Vendas: {res['resumos']['vendas']}", f"Razão: {res['resumos']['razao']}"]
        if "2157" in res["resumos"]:
            partes.append(f"2157: {res['resumos']['2157']}")
        self.lbl_arquivos.setText("\n".join(partes))
        if loja == self._loja:
            self._rows = rows
            self._preencher_tabela()
        self._preencher_cards()
        c = regras.contagem_status(rows)
        self.lbl_status.setText(
            f"{loja}: {len(rows)} venda(s) — {c['verde']} OK · {c['amarelo']} atenção · "
            f"{c['vermelho']} não encontrada(s) · {c['cinza']} fora do período"
            + (f" · {c['roxo']} na 2157" if c["roxo"] else "")
            + (f"  |  {res['aviso']}" if res.get("aviso") else ""))

    def _persistir(self) -> None:
        try:
            self._salvar_dados(self._dados)
        except OSError as e:
            QMessageBox.warning(self, "Vendas GOODCARD", f"A conciliação não pôde ser salva no disco:\n{e}")

    def _exportar(self) -> None:
        if not (self._loja and self._rows):
            return
        nome = re.sub(r'[\\/:*?"<>|]+', "_", self._loja).strip()
        path, _ = QFileDialog.getSaveFileName(
            self, "Exportar conciliação para Excel",
            f"Conciliacao_Goodcard_{nome}_{datetime.now():%Y%m%d}.xlsx", "Excel (*.xlsx)")
        if not path:
            return
        try:
            regras.exportar_conciliacao_excel(path, self._loja, self._rows)
        except PermissionError:
            QMessageBox.critical(self, "Exportar Excel", "Não foi possível gravar o arquivo.\n"
                                 "Se ele estiver aberto no Excel, feche-o e tente novamente.")
            return
        except Exception as e:                       # noqa: BLE001
            QMessageBox.critical(self, "Exportar Excel", f"Erro ao exportar:\n{e}")
            return
        self.lbl_status.setText(f"Exportado: {path}")
        if QMessageBox.question(self, "Exportar Excel", "Exportação concluída.\nDeseja abrir o arquivo?") \
                == QMessageBox.StandardButton.Yes:
            try:
                os.startfile(path)                   # Windows
            except (AttributeError, OSError) as e:
                QMessageBox.warning(self, "Exportar Excel", f"Não foi possível abrir:\n{e}")

    # ── tabela ──
    def _visiveis(self) -> list[int]:
        tag = self.cb_status.currentData()
        termo = self.busca.text().strip().casefold()
        idx = []
        for i, r in enumerate(self._rows):
            if tag and r.get("status_tag") != tag:
                continue
            if termo and termo not in " ".join(str(r.get(k, "")) for k in
                                               ("doc", "cliente", "placa", "ordem", "obs", "conta_contab",
                                                "data", "cod_venda")).casefold():
                continue
            idx.append(i)
        return idx

    def _preencher_tabela(self, *_):
        c = regras.contagem_status(self._rows)
        for tag, chip in self.chips.items():
            chip.setText(f"{c[tag]} {ROTULO_STATUS[tag].lower()}")
            chip.setVisible(bool(self._rows) and (c[tag] > 0 or tag in ("verde", "vermelho")))
        idx = self._visiveis()
        t = self.tabela
        t.setSortingEnabled(False)
        t.setRowCount(len(idx))
        for lin, i in enumerate(idx):
            r = self._rows[i]
            st = COR_STATUS.get(r.get("status_tag"), "pendente")
            valores = [r.get("data", "—"), r.get("doc", "—"), r.get("cliente") or "—",
                       _brl(r.get("valor_venda", 0)), r.get("conta_contab", "—"), status_legivel(r),
                       r.get("obs", "")]
            for col, v in enumerate(valores):
                it = _cell(v, st, negrito=(col == 5), alinhamento=DIREITA if col == 3 else None)
                if col == 0:
                    it.setData(ROW_INDEX_ROLE, i)
                if col == 6:
                    it.setToolTip(str(v))
                t.setItem(lin, col, it)
        _ajustar_colunas(t, largura_max=260)
        if not self._rows:
            self.lbl_vazio.setText("Escolha uma loja e concilie as bases para ver as vendas aqui."
                                   if not self._loja else "Esta loja ainda não tem conciliação. "
                                   "Escolha as bases acima e clique em Conciliar.")
        else:
            self.lbl_vazio.setText("" if idx else "Nenhuma venda com esse filtro.")
        self.lbl_vazio.setVisible(not idx)

    def indice_da_linha(self, linha: int) -> int | None:
        it = self.tabela.item(linha, 0)
        return None if it is None else it.data(ROW_INDEX_ROLE)

    def _abrir_linha(self, linha: int) -> None:
        i = self.indice_da_linha(linha)
        if i is None:
            return
        r = self._rows[i]
        if r.get("status_tag") == "vermelho":
            dlg = dialogo_ajuste(r, self)
            if dlg.exec():
                self._dados["conciliacoes"][self._loja] = self._rows
                self._persistir()
                self._preencher_tabela()
                self._preencher_cards()
                self.lbl_status.setText(f"Ajuste manual salvo: {r.get('doc', '')} → conta {r['conta_contab']}.")
        else:
            dialogo_detalhes(r, self).exec()

    # ── resumo das lojas ──
    def _preencher_cards(self, *_):
        while self._cards_lay.count():
            w = self._cards_lay.takeAt(0).widget()
            if w is not None:
                w.deleteLater()
        mes, ano = self.cb_mes.currentData(), self.cb_ano.currentData()
        concils = self._dados["conciliacoes"]
        if not self._lojas:
            v = QLabel("Nenhuma loja carregada.")
            v.setObjectName("tela_sub")
            self._cards_lay.addWidget(v)
        for l in self._lojas:
            card = CardLoja(l["loja"], regras.resumo_loja(concils.get(l["loja"], []), mes, ano),
                            atual=(l["loja"] == self._loja))
            card.clicked.connect(self.selecionar_loja)
            self._cards_lay.addWidget(card)
        self._cards_lay.addStretch(1)

    def cards(self) -> list[CardLoja]:
        return [self._cards_lay.itemAt(i).widget() for i in range(self._cards_lay.count())
                if isinstance(self._cards_lay.itemAt(i).widget(), CardLoja)]
