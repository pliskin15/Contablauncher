"""
ui/memorando_cards.py — construtores dos cards de resultado
"""
from __future__ import annotations
from PyQt6.QtWidgets import (
    QFrame, QHBoxLayout, QHeaderView, QLabel, QVBoxLayout,
)
from theme import COLORS

import logging
log = logging.getLogger(__name__)

C = COLORS
from ui.memorando_comum import _card, _cell, _cor_dif, _fmt, _tabela, _tbl_altura, _total_row


# ─────────────────────────────────────────────────────────────────────────────
# CARD BUILDERS
# ─────────────────────────────────────────────────────────────────────────────

def _build_card_totais(r) -> QFrame:
    frame, lay = _card("Resumo Geral")
    row = QHBoxLayout(); row.setSpacing(10)
    for titulo, valor, cor in [
        ("Cupom Fiscal",  r["total_cupom"],       C["TEXTO"]),
        ("Nota Fiscal",   r["total_nota"],         C["TEXTO"]),
        ("Total Vendas",  r["total_geral_vendas"], C["CIANO"]),
        ("Recebimentos",  r["total_geral_receb"],  C["TEXTO"]),
        ("Saídas Div.",   r["total_geral_saidas"], C["TEXTO"]),
    ]:
        cell = QFrame()
        cell.setStyleSheet(
            f"QFrame{{background:{C['SURFACE2']};border:1px solid {C['BORDA']};border-radius:8px;}}")
        cl = QVBoxLayout(cell); cl.setContentsMargins(12,8,12,8); cl.setSpacing(2)
        lt = QLabel(titulo)
        lt.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:8pt;background:transparent;border:none;")
        lv = QLabel(_fmt(valor))
        lv.setStyleSheet(
            f"color:{cor};font-size:12pt;font-weight:700;"
            f"font-family:Consolas,monospace;background:transparent;border:none;")
        cl.addWidget(lt); cl.addWidget(lv)
        row.addWidget(cell, 1)
    lay.addLayout(row)
    return frame

def _build_card_vendas(r) -> QFrame:
    frame, lay = _card("Relatório de Vendas")
    tbl = _tabela(["Forma de Pagamento","Cupom Fiscal","Nota Fiscal","Total"], modo="proporcional")
    ordem = ["DINHEIRO","CARTAO CREDITO","CARTAO DEBITO","DEVCAR","CARTÃO",
             "PIX MAQUINETA","PIX","DEPOSITO"]
    for forma in ordem:
        if forma not in r["vendas"]: continue
        v = r["vendas"][forma]
        row = tbl.rowCount(); tbl.insertRow(row)
        tbl.setItem(row,0,_cell(forma.title()))
        tbl.setItem(row,1,_cell(_fmt(v.get("Cupom",0)), dir=True))
        tbl.setItem(row,2,_cell(_fmt(v.get("Nota",0)),  dir=True))
        tbl.setItem(row,3,_cell(_fmt(v.get("Total",0)), dir=True, bold=True))
    _total_row(tbl,[r["total_cupom"],r["total_nota"],r["total_geral_vendas"]])
    _tbl_altura(tbl)
    lay.addWidget(tbl)
    return frame

def _build_card_receb(r) -> QFrame:
    frame, lay = _card("Recebimentos Detalhados")
    tbl = _tabela(["Tipo","Descrição","Valor"], modo="fixo")
    # Tipo e Descrição fixos, Valor alinha à direita
    hdr = tbl.horizontalHeader()
    hdr.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
    hdr.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
    hdr.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
    receb = r["receb"]
    for k, v in receb.get("ANTECIPADOS",{}).items():
        row = tbl.rowCount(); tbl.insertRow(row)
        tbl.setItem(row,0,_cell("Antecipado", fg=C["ALERTA"]))
        tbl.setItem(row,1,_cell(k))
        tbl.setItem(row,2,_cell(_fmt(v), dir=True))
    for k, v in receb.get("DUPLICATAS",{}).items():
        row = tbl.rowCount(); tbl.insertRow(row)
        tbl.setItem(row,0,_cell("Duplicata", fg=C["NEUTRO"]))
        tbl.setItem(row,1,_cell(k))
        tbl.setItem(row,2,_cell(_fmt(v), dir=True))
    for desc, val in [("Abatimento",receb.get("ABATIMENTO",0)),
                      ("Depósito",  receb.get("DEPÓSITO",0))]:
        row = tbl.rowCount(); tbl.insertRow(row)
        tbl.setItem(row,0,_cell("Outros"))
        tbl.setItem(row,1,_cell(desc))
        tbl.setItem(row,2,_cell(_fmt(val), dir=True))
    _total_row(tbl,[r["total_geral_receb"]])
    _tbl_altura(tbl)
    lay.addWidget(tbl)
    return frame

def _build_card_remessas(r) -> QFrame:
    frame, lay = _card("Análise de Remessas")
    tbl = _tabela(["Forma","Remessa","Saídas","Diferença"], modo="primeiro_estica")
    for k, vals in r["remessas"].items():
        dif = float(vals.get("Diferença",0))
        bg, fg = _cor_dif(dif)
        is_total = "TOTAL" in k or "CONSOLIDADO" in k
        row = tbl.rowCount(); tbl.insertRow(row)
        tbl.setItem(row,0,_cell(k, bold=is_total, fg=C["CIANO"] if is_total else None))
        tbl.setItem(row,1,_cell(_fmt(vals.get("Remessa",0)), dir=True))
        tbl.setItem(row,2,_cell(_fmt(vals.get("Saídas",0)),  dir=True))
        tbl.setItem(row,3,_cell(_fmt(dif), dir=True, bg=bg, fg=fg, bold=True))
    _tbl_altura(tbl)
    lay.addWidget(tbl)
    return frame

def _build_card_saidas(r) -> QFrame:
    frame, lay = _card("Saídas Diversas e Devoluções")
    tbl = _tabela(["Descrição","Valor"])
    total = 0.0
    for k, v in {**r["saidas"],**r["dev_sucata"]}.items():
        if float(v) == 0: continue
        row = tbl.rowCount(); tbl.insertRow(row)
        tbl.setItem(row,0,_cell(k))
        tbl.setItem(row,1,_cell(_fmt(v), dir=True))
        total += float(v)
    _total_row(tbl,[total])
    _tbl_altura(tbl)
    lay.addWidget(tbl)
    return frame

def _build_card_prazo(r) -> QFrame:
    frame, lay = _card("Vendas / Devoluções a Prazo")
    vp = r["valores_prazo"]
    tbl = _tabela(["Descrição","Valor"])
    for desc, val in [
        ("Vendas a Prazo Coligada",  vp["vendas_prazo_coligada"]),
        ("Vendas a Prazo",           vp["vendas_prazo"]),
        ("Devolução a Prazo",        vp["devolucao_prazo"]),
        ("Devoluções Cliente Prazo", vp["devolucoes_cliente_prazo"]),
    ]:
        row = tbl.rowCount(); tbl.insertRow(row)
        tbl.setItem(row,0,_cell(desc))
        tbl.setItem(row,1,_cell(_fmt(val), dir=True))
    _tbl_altura(tbl)
    lay.addWidget(tbl)
    return frame
