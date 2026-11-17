"""
ui/conciliacao_telas.py — telas de Cartões, PIX QR Code e PIX Maquineta
"""
from __future__ import annotations


from PyQt6.QtWidgets import (
    QMessageBox,
)

from compartilhado.base.validacao import TIPOS_EXCEL, TIPOS_PDF
import logging
log = logging.getLogger(__name__)
from compartilhado.conciliacao.tela_comum import ROW_INDEX_ROLE, _cell, _fmt, _status_label
from compartilhado.conciliacao.tela_base import ConciliacaoBaseWidget, SeletorArquivo


# ─────────────────────────────────────────────────────────────────────────────
# CONCILIAÇÃO DE CARTÕES
# ─────────────────────────────────────────────────────────────────────────────
class ConciliacaoCartoesWidget(ConciliacaoBaseWidget):
    COLS_VENDAS = ["Origem", "Referência", "Data", "Tipo", "Valor", "Saldo Rest.",
                   "Descrição", "Status", "Par Banco"]
    COLS_BANCO = ["Data", "Hora", "Cartão", "Tipo", "Autho", "CV", "Terminal",
                  "Parcelas", "Valor", "Saldo Rest.", "Status", "Par Venda"]

    def __init__(self, parent=None):
        super().__init__("Conciliação de Cartões", parent)

    def _build_seletores(self, layout):
        self._sel_cupom  = SeletorArquivo("Cupom Fiscal:")
        self._sel_nota   = SeletorArquivo("Nota Fiscal:")
        self._sel_recibo = SeletorArquivo("Recibo:")
        self._sel_banco  = SeletorArquivo("Extrato Excel:", filtro="Excel (*.xlsx *.xls)")
        self._sel_razao  = SeletorArquivo("Razão (Excel):", filtro="Excel (*.xls *.xlsx)")
        self._sel_razao.setToolTip("Razão Modelo I: entram os lançamentos com CONTA PARTIDA 2157 "
                                   "(lote diário de cartões)")
        layout.addWidget(self._sel_cupom)
        layout.addWidget(self._sel_nota)
        layout.addWidget(self._sel_recibo)
        layout.addWidget(self._sel_banco)
        layout.addWidget(self._sel_razao)

    def _executar(self):
        cupom  = self._sel_cupom.texto()
        nota   = self._sel_nota.texto()
        recibo = self._sel_recibo.texto()
        banco  = self._sel_banco.texto()
        razao  = self._sel_razao.texto()
        if not banco:
            QMessageBox.warning(self, "Aviso", "Selecione o extrato Excel.")
            return
        if not cupom and not nota and not recibo and not razao:
            QMessageBox.warning(self, "Aviso", "Selecione pelo menos um documento de vendas (Cupom, Nota, "
                                               "Recibo ou Razão).")
            return
        if not self._validar_entradas(
            (cupom, "Cupom Fiscal", TIPOS_PDF), (nota, "Nota Fiscal", TIPOS_PDF),
            (recibo, "Recibo", TIPOS_PDF), (banco, "Extrato Excel", TIPOS_EXCEL),
            (razao, "Razão", TIPOS_EXCEL),
        ):
            return
        def _tarefa(cb_progresso=None, cb_log=None):
            from compartilhado.conciliacao.cartoes import (conciliar_agente, conciliar_com_razao, ler_mov_cartao,
                                                           ler_razao_cartao, ler_vendas_cartao)
            if cb_log:       cb_log("Lendo documentos de vendas…")
            if cb_progresso: cb_progresso(2)
            dv = ler_vendas_cartao(cupom, nota, recibo) if (cupom or nota or recibo) else None
            if cb_log:       cb_log("Lendo extrato…")
            if cb_progresso: cb_progresso(8)
            db = ler_mov_cartao(banco)
            if not razao:
                return conciliar_agente(dv, db, cb_progresso=cb_progresso, cb_log=cb_log)
            if cb_log:       cb_log("Lendo o Razão (conta 2157)…")
            dr = ler_razao_cartao(razao)
            return conciliar_com_razao(dv, dr, db, cb_progresso=cb_progresso, cb_log=cb_log)

        self._iniciar_worker(_tarefa)

    def _preencher_tabela_vendas(self, df):
        self._tbl_vendas.setRowCount(0)
        if df is None or df.empty:
            return
        for orig_idx, row in df.iterrows():
            r = self._tbl_vendas.rowCount()
            self._tbl_vendas.insertRow(r)
            status = str(row.get("status", ""))
            vals = [
                str(row.get("origem", "")),
                str(row.get("referencia", "")),
                str(row.get("data", "")),
                str(row.get("tipo", "")),
                _fmt(row.get("valor", 0)),
                _fmt(row.get("saldo_rest", 0)),
                str(row.get("descricao", "")),
                _status_label(status),
                str(row.get("par_banco", "")),
            ]
            for c, v in enumerate(vals):
                item = _cell(v, status, negrito=(c == 7))
                item.setData(ROW_INDEX_ROLE, orig_idx)
                self._tbl_vendas.setItem(r, c, item)

    def _preencher_tabela_banco(self, df):
        self._tbl_banco.setRowCount(0)
        if df is None or df.empty:
            return
        for orig_idx, row in df.iterrows():
            r = self._tbl_banco.rowCount()
            self._tbl_banco.insertRow(r)
            status = str(row.get("status", ""))
            vals = [
                str(row.get("DT_VENDA", "")),
                str(row.get("HR_VENDA", "")),
                str(row.get("CARTAO", "")),
                str(row.get("TIPO", "")),
                str(row.get("AUTHO", "")),
                str(row.get("CV", "")),
                str(row.get("TERMINAL", "")),
                str(row.get("PARCELAS", "")),
                _fmt(row.get("VALOR", 0)),
                _fmt(row.get("saldo_rest", 0)),
                _status_label(status),
                str(row.get("par_venda", "")),
            ]
            for c, v in enumerate(vals):
                item = _cell(v, status, negrito=(c == 10))
                item.setData(ROW_INDEX_ROLE, orig_idx)
                self._tbl_banco.setItem(r, c, item)


# ─────────────────────────────────────────────────────────────────────────────
# CONCILIAÇÃO PIX QR CODE
# ─────────────────────────────────────────────────────────────────────────────
class ConciliacaoPixQRCodeWidget(ConciliacaoBaseWidget):
    COLS_BANCO = ["DT Receb.", "Pedido", "TXID", "Valor", "Status", "Par Venda"]

    def __init__(self, parent=None):
        super().__init__("Conciliação PIX QR Code", parent)

    def _build_seletores(self, layout):
        self._sel_cupom  = SeletorArquivo("Cupom Fiscal:")
        self._sel_nota   = SeletorArquivo("Nota Fiscal:")
        self._sel_recibo = SeletorArquivo("Recibo:")
        self._sel_pix    = SeletorArquivo("Mov. PIX:")
        for w in [self._sel_cupom, self._sel_nota, self._sel_recibo, self._sel_pix]:
            layout.addWidget(w)

    def _executar(self):
        cupom  = self._sel_cupom.texto()
        nota   = self._sel_nota.texto()
        recibo = self._sel_recibo.texto()
        pix    = self._sel_pix.texto()
        if not pix:
            QMessageBox.warning(self, "Aviso", "Selecione o relatório PIX.")
            return
        if not self._validar_entradas(
            (cupom, "Cupom Fiscal", TIPOS_PDF), (nota, "Nota Fiscal", TIPOS_PDF),
            (recibo, "Recibo", TIPOS_PDF), (pix, "Mov. PIX", TIPOS_PDF),
        ):
            return
        def _tarefa(cb_progresso=None, cb_log=None):
            from compartilhado.conciliacao.pix_qrcode import conciliar_automatico, ler_mov_pix, ler_vendas_pix
            if cb_log:       cb_log("Lendo documentos de vendas…")
            if cb_progresso: cb_progresso(2)
            dv = ler_vendas_pix(cupom, nota, recibo)
            if cb_log:       cb_log("Lendo relatório PIX…")
            if cb_progresso: cb_progresso(8)
            db = ler_mov_pix(pix)
            if cb_log:       cb_log("Conciliando PIX QR Code…")
            if cb_progresso: cb_progresso(10)
            r1, r2 = conciliar_automatico(dv, db)
            if cb_progresso: cb_progresso(100)
            return r1, r2

        self._iniciar_worker(_tarefa)

    def _preencher_tabela_banco(self, df):
        self._tbl_banco.setRowCount(0)
        if df is None or df.empty:
            return
        for orig_idx, row in df.iterrows():
            r = self._tbl_banco.rowCount()
            self._tbl_banco.insertRow(r)
            status = str(row.get("status", ""))
            vals = [
                str(row.get("DT_RECEB", "")),
                str(row.get("PEDIDO", "")),
                str(row.get("TXID", "")),
                _fmt(row.get("VALOR", 0)),
                _status_label(status),
                str(row.get("par_venda", "")),
            ]
            for c, v in enumerate(vals):
                item = _cell(v, status, negrito=(c == 4))
                item.setData(ROW_INDEX_ROLE, orig_idx)
                self._tbl_banco.setItem(r, c, item)


# ─────────────────────────────────────────────────────────────────────────────
# CONCILIAÇÃO PIX MAQUINETA
# ─────────────────────────────────────────────────────────────────────────────
class ConciliacaoPixMaquinetaWidget(ConciliacaoBaseWidget):
    COLS_BANCO = ["Data", "Hora", "Terminal", "CV", "TXID", "Valor", "Saldo Rest.", "Status", "Par Venda"]

    def __init__(self, parent=None):
        super().__init__("Conciliação PIX Maquineta", parent)

    def _build_seletores(self, layout):
        self._sel_cupom  = SeletorArquivo("Cupom Fiscal:")
        self._sel_nota   = SeletorArquivo("Nota Fiscal:")
        self._sel_recibo = SeletorArquivo("Recibo:")
        self._sel_pix    = SeletorArquivo("Mov. PIX Maq.:", filtro="Excel (*.xlsx *.xls)")
        self._sel_razao  = SeletorArquivo("Razão (Excel):", filtro="Excel (*.xls *.xlsx)")
        for w in [self._sel_cupom, self._sel_nota, self._sel_recibo, self._sel_pix, self._sel_razao]:
            layout.addWidget(w)

    def _executar(self):
        cupom  = self._sel_cupom.texto()
        nota   = self._sel_nota.texto()
        recibo = self._sel_recibo.texto()
        pix    = self._sel_pix.texto()
        razao  = self._sel_razao.texto()
        if not pix:
            QMessageBox.warning(self, "Aviso", "Selecione o movimento PIX Maquineta (Excel).")
            return
        if not (cupom or nota or recibo or razao):
            QMessageBox.warning(self, "Aviso", "Selecione ao menos um documento de vendas (Cupom, Nota, Recibo ou Razão).")
            return

        if not self._validar_entradas(
            (cupom, "Cupom Fiscal", TIPOS_PDF), (nota, "Nota Fiscal", TIPOS_PDF),
            (recibo, "Recibo", TIPOS_PDF), (pix, "Mov. PIX Maquineta", TIPOS_EXCEL),
            (razao, "Razão", TIPOS_EXCEL),
        ):
            return
        self._aviso_sem_vendas = False

        def _tarefa(cb_progresso=None, cb_log=None):
            import pandas as pd
            from compartilhado.conciliacao import pix_maquineta as m
            if cb_log:       cb_log("Lendo documentos de vendas…")
            if cb_progresso: cb_progresso(2)
            partes = []
            if cupom:  partes.append(m.ler_cupom_fiscal(cupom))
            if nota:   partes.append(m.ler_nota_fiscal(nota))
            if recibo: partes.append(m.ler_recibos(recibo))
            if razao:  partes.append(m.ler_razao(razao))
            partes = [p for p in partes if p is not None and not p.empty]
            if partes:
                dv = pd.concat(partes, ignore_index=True)
            else:
                dv = pd.DataFrame(columns=["origem", "referencia", "data", "tipo", "valor", "descricao"])
                dv["valor"] = pd.Series(dtype=float)
            dv["status"]     = "pendente"
            dv["par_banco"]  = ""
            dv["saldo_rest"] = dv["valor"]
            if cb_log:       cb_log("Lendo movimento PIX Maquineta…")
            if cb_progresso: cb_progresso(8)
            db = m.ler_mov_pix(pix)
            self._aviso_sem_vendas = dv.empty           # exibido na thread da UI em _on_concluido

            if cb_log:       cb_log("Passo 1/2 — valor exato (cupons, notas, recibos)…")
            if cb_progresso: cb_progresso(10)
            dv3, db3 = m.conciliar_automatico(dv, db)
            if "origem" in dv3.columns and (dv3["origem"] == "Razão").any():
                if cb_log:       cb_log("Passo 2/2 — lotes do Razão por dia…")
                if cb_progresso: cb_progresso(60)
                dv3, db3 = m.conciliar_razao_por_dia(dv3, db3)
            if cb_progresso: cb_progresso(100)
            return dv3, db3

        self._iniciar_worker(_tarefa)

    def _on_concluido(self, dv, db):
        super()._on_concluido(dv, db)
        if getattr(self, "_aviso_sem_vendas", False):
            self._aviso_sem_vendas = False
            QMessageBox.information(
                self, "Sem vendas PIX Maquineta",
                "Nenhuma venda PIX Maquineta foi encontrada nos documentos selecionados.\n"
                "Confira se são os arquivos do mesmo dia/filial do extrato.")

    def _preencher_tabela_banco(self, df):
        self._tbl_banco.setRowCount(0)
        if df is None or df.empty:
            return
        for orig_idx, row in df.iterrows():
            r = self._tbl_banco.rowCount()
            self._tbl_banco.insertRow(r)
            status = str(row.get("status", ""))
            vals = [
                str(row.get("DT_RECEB", "")),
                str(row.get("HR_RECEB", "")),
                str(row.get("TERMINAL", "")),
                str(row.get("CV", "")),
                str(row.get("TXID", "")),
                _fmt(row.get("VALOR", 0)),
                _fmt(row.get("saldo_rest", 0)),
                _status_label(status),
                str(row.get("par_venda", "")),
            ]
            for c, v in enumerate(vals):
                item = _cell(v, status, negrito=(c == 7))
                item.setData(ROW_INDEX_ROLE, orig_idx)
                self._tbl_banco.setItem(r, c, item)
