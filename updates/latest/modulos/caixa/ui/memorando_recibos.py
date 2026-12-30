"""
ui/memorando_recibos.py — aba Recibos: PDF "Relatório de Recibos" × Razão da conta 1698
"""
from __future__ import annotations

import logging

from PyQt6.QtCore import QThread, pyqtSignal
from PyQt6.QtWidgets import (
    QFileDialog, QFrame, QHBoxLayout, QHeaderView, QLabel, QMessageBox, QProgressBar,
    QScrollArea, QVBoxLayout, QWidget,
)
from theme import COLORS

from ui.memorando_comum import (
    _btn_exec, _btn_limpar, _btn_sec, _campo_ro, _card, _cell, _css, _fmt, _tabela, _tbl_altura,
)

log = logging.getLogger(__name__)
C = COLORS

_SITUACAO = {
    "ok":          "✔ Conta e valor corretos",
    "conta":       "✘ Conta partida errada",
    "valor":       "⚠ Valor diferente do relatório",
    "conta_valor": "✘ Conta e valor errados",
}
_MOTIVO = {
    "verificar":    "Verificar",
    "outra_filial": "Partida em outra filial",
    "nao_recibo":   "Crédito, garantia ou banco",
}


def _aviso(texto: str) -> QLabel:
    lb = QLabel(texto); lb.setWordWrap(True)
    lb.setStyleSheet(f"color:{C['NEGATIVO']};background:{_css(C['NEGATIVO_BG'])};border:none;"
                     "border-radius:6px;padding:8px 10px;font-size:10pt;font-weight:600;")
    return lb


def _tabela_esticando(colunas: list[str], estica: str):
    """Tabela em que só a coluna `estica` ocupa a sobra; as demais mostram o conteúdo inteiro."""
    t = _tabela(colunas, modo="fixo")
    t.horizontalHeader().setSectionResizeMode(colunas.index(estica), QHeaderView.ResizeMode.Stretch)
    return t


class AbaRecibos(QWidget):
    """Relatório de recibos (PDF) × Razão da conta 1698: a conta partida de cada recibo tem
    de bater com a condição de pagamento (dinheiro → 6, cartão → 2157, Pix → 11...)."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._worker = None
        root = QVBoxLayout(self); root.setContentsMargins(12, 10, 12, 8); root.setSpacing(6)

        def _linha(rotulo, placeholder, filtro):
            row = QHBoxLayout(); row.setSpacing(8)
            lbl = QLabel(rotulo); lbl.setFixedWidth(80)
            lbl.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
            campo = _campo_ro(); campo.setPlaceholderText(placeholder)
            btn = _btn_sec("Selecionar...", largura=110)
            btn.clicked.connect(lambda: (
                lambda p: campo.setText(p) if p else None
            )(QFileDialog.getOpenFileName(self, rotulo, filter=filtro)[0]))
            row.addWidget(lbl); row.addWidget(campo); row.addWidget(btn)
            root.addLayout(row)
            return campo

        self._e_pdf = _linha("Recibos (PDF)", "Relatório de recibos (PDF)...", "PDF (*.pdf)")
        self._e_raz = _linha("Razão 1698", "Razão Modelo I da conta 1698 (Excel)...", "Excel (*.xlsx *.xls)")

        br = QHBoxLayout(); br.setSpacing(8)
        self._bex = _btn_exec("▶   Conferir", 130)
        self._blp = _btn_limpar()
        self._lbl_s = QLabel("")
        self._lbl_s.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
        self._bex.clicked.connect(self._calc)
        self._blp.clicked.connect(self._limpar)
        br.addWidget(self._bex); br.addWidget(self._blp); br.addSpacing(16); br.addWidget(self._lbl_s); br.addStretch()
        root.addLayout(br)

        self._pb = QProgressBar(); self._pb.setRange(0, 0); self._pb.setFixedHeight(4); self._pb.hide()
        root.addWidget(self._pb)

        scroll = QScrollArea(); scroll.setWidgetResizable(True)
        scroll.setStyleSheet("border:none;background:transparent;")
        self._inner = QWidget(); self._inner.setStyleSheet("background:transparent;")
        self._inner_lay = QVBoxLayout(self._inner)
        self._inner_lay.setSpacing(10); self._inner_lay.setContentsMargins(0, 4, 4, 4)
        scroll.setWidget(self._inner)
        root.addWidget(scroll, 1)

    def _limpar(self):
        while self._inner_lay.count():
            item = self._inner_lay.takeAt(0)
            if item.widget():
                item.widget().deleteLater()
        self._lbl_s.clear()

    def _calc(self):
        pdf, razao = self._e_pdf.text().strip(), self._e_raz.text().strip()
        if not pdf:
            QMessageBox.warning(self, "Aviso", "Selecione o PDF de recibos."); return
        if not razao:
            QMessageBox.warning(self, "Aviso", "Selecione o Razão da conta 1698."); return
        self._bex.setEnabled(False); self._pb.show(); self._lbl_s.setText("Conferindo...")

        from core.recibos import cruzar_recibos, ler_relatorio

        class W(QThread):
            concluido = pyqtSignal(object); erro = pyqtSignal(str)
            def run(s):
                try:
                    recibos, total_pdf = ler_relatorio(pdf)
                    s.concluido.emit({"recibos": recibos, "total_pdf": total_pdf,
                                      **cruzar_recibos(recibos, razao)})
                except Exception as e:
                    log.exception("Erro em %s", __name__)
                    s.erro.emit(str(e))
        self._worker = W()
        self._worker.concluido.connect(self._ok)
        self._worker.erro.connect(self._err)
        self._worker.start()

    def _ok(self, r):
        self._pb.hide(); self._bex.setEnabled(True)
        self._limpar()
        recibos, linhas = r["recibos"], r["linhas"]
        nao, extras, sem_regra = r["sem_lancamento"], r["so_contabilidade"], r["sem_regra"]
        outras, adiant, total_pdf = r["outras_filiais"], r["adiantamentos"], r["total_pdf"]
        verificar = [x for x in extras if x["motivo"] == "verificar"]
        fora_data = [x for x in linhas if not x["data_ok"]]
        total = sum(x["recebido"] for x in recibos)
        n_ok = sum(1 for l in linhas if l["status"] == "ok")
        n_err = len(linhas) - n_ok
        self._lbl_s.setText("✔ Concluído" if recibos else "Nenhum recibo encontrado no PDF")

        frame, lay = _card("Resumo")
        row_h = QHBoxLayout(); row_h.setSpacing(10)
        for titulo, valor, cor in [
            ("Documentos no PDF",        str(len(recibos)),  C["CIANO"]),
            ("Total recebido",          _fmt(total), C["TEXTO"]),
            ("Corretos",                str(n_ok),          C["POSITIVO"]),
            ("Com divergência",         str(n_err),         C["NEGATIVO"] if n_err else C["TEXTO_SEC"]),
            ("Sem lançamento",          str(len(nao)),      C["NEGATIVO"] if nao else C["TEXTO_SEC"]),
            ("Títulos de outra filial", str(len(outras)),   C["TEXTO_SEC"]),
            ("Adiantamentos",           str(len(adiant)),   C["TEXTO_SEC"]),
            ("Só na Contabilidade",     str(len(extras)),   C["TEXTO_SEC"]),
        ]:
            cell = QFrame()
            cell.setStyleSheet(
                f"QFrame{{background:{C['SURFACE2']};border:1px solid {C['BORDA']};border-radius:8px;}}")
            cl = QVBoxLayout(cell); cl.setContentsMargins(12, 8, 12, 8); cl.setSpacing(2)
            lt = QLabel(titulo)
            lt.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:8pt;background:transparent;border:none;")
            lv = QLabel(valor)
            lv.setStyleSheet(f"color:{cor};font-size:12pt;font-weight:700;"
                             "font-family:Consolas,monospace;background:transparent;border:none;")
            cl.addWidget(lt); cl.addWidget(lv); row_h.addWidget(cell, 1)
        lay.addLayout(row_h)
        avisos = []
        if total_pdf is not None and abs(total - total_pdf) > 0.01:
            avisos.append(f"A soma lida ({_fmt(total)}) difere do total do PDF ({_fmt(total_pdf)}): "
                          "algum recibo não foi lido.")
        if n_err:
            avisos.append(f"{n_err} recibo(s) com conta partida ou valor diferente do esperado.")
        if nao:
            avisos.append(f"{len(nao)} recibo(s) do relatório sem lançamento na conta 1698: "
                          + ", ".join(x["doc"] for x in nao[:10]) + (" ..." if len(nao) > 10 else ""))
        if fora_data:
            avisos.append(f"{len(fora_data)} recibo(s) lançado(s) em data diferente da do recibo: "
                          + ", ".join(x["doc"] for x in fora_data[:10]) + (" ..." if len(fora_data) > 10 else ""))
        if sem_regra:
            avisos.append("Condição sem regra de conta (confira a tabela): "
                          + ", ".join(sorted({x['cond'] for x in sem_regra})))
        for a in avisos:
            lay.addWidget(_aviso("⚠ " + a))
        notas = []
        if outras:
            notas.append(f"{len(outras)} documento(s) ({_fmt(sum(x['recebido'] for x in outras))}) são de títulos de "
                         "outras filiais: a baixa fica no Razão delas e não é conferida aqui.")
        if adiant:
            notas.append(f"{len(adiant)} recibo(s) de adiantamento ({_fmt(sum(x['recebido'] for x in adiant))}) "
                         "vão para a conta 1703 e não passam pela 1698.")
        if extras:
            notas.append(f"{len(extras)} recebimento(s) no Razão sem recibo neste relatório, "
                         f"{len(verificar)} deles a verificar (podem ter sido recebidos em outra loja).")
        for n in notas:
            ln = QLabel("ℹ " + n); ln.setWordWrap(True)
            ln.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
            lay.addWidget(ln)
        self._inner_lay.addWidget(frame)
        if avisos:
            QMessageBox.warning(self, "Recibos — atenção", "\n\n".join(avisos))

        # Recibos conferidos
        frame2, lay2 = _card("Recibos × Contabilidade (conta 1698)")
        tbl = _tabela_esticando(["Data", "Recibo", "Doc.", "Cliente", "Condição", "Valor doc.", "Recebido",
                       "Conta esperada", "Conta lançada", "Crédito", "Situação"], "Cliente")
        for l in sorted(linhas, key=lambda x: (x["status"] == "ok", x["data"], x["doc"])):
            ok = l["status"] == "ok"
            bg = C["POSITIVO_BG"] if ok else C["NEGATIVO_BG"]
            fg = C["POSITIVO"] if ok else C["NEGATIVO"]
            rw = tbl.rowCount(); tbl.insertRow(rw)
            esperada = ", ".join(map(str, l["contas_esperadas"])) or "sem regra"
            for c, v in enumerate([l["data"], l["recibo"], f"{l['doc']}-{l['serie']}", l["cliente"], l["cond"]]):
                tbl.setItem(rw, c, _cell(v, bg=bg, fg=fg))
            tbl.setItem(rw, 5, _cell(_fmt(l["valor_doc"]), dir=True, bg=bg, fg=fg))
            tbl.setItem(rw, 6, _cell(_fmt(l["recebido"]), dir=True, bg=bg, fg=fg))
            tbl.setItem(rw, 7, _cell(esperada, bg=bg, fg=fg))
            tbl.setItem(rw, 8, _cell(", ".join(map(str, l["contas_lancadas"])), bg=bg, fg=fg, bold=not l["conta_ok"]))
            tbl.setItem(rw, 9, _cell(_fmt(l["credito"]), dir=True, bg=bg, fg=fg, bold=not l["valor_ok"]))
            tbl.setItem(rw, 10, _cell(
                _SITUACAO[l["status"]] + ("" if l["data_ok"] else " (outra data)"), bg=bg, fg=fg, bold=True))
        _tbl_altura(tbl)
        lay2.addWidget(tbl)
        self._inner_lay.addWidget(frame2)

        def _lista(titulo, itens, bg, fg):
            fr, ly = _card(titulo)
            t = _tabela_esticando(["Data", "Recibo", "Doc.", "Cliente", "Condição", "Recebido"], "Cliente")
            for n in itens:
                rw = t.rowCount(); t.insertRow(rw)
                doc = f"{n['doc']}-{n['serie']}" if n["doc"] else "Adiantamento"
                for c, v in enumerate([n["data"], n["recibo"], doc, n["cliente"], n["cond"]]):
                    t.setItem(rw, c, _cell(v, bg=bg, fg=fg))
                t.setItem(rw, 5, _cell(_fmt(n["recebido"]), dir=True, bg=bg, fg=fg))
            _tbl_altura(t)
            ly.addWidget(t)
            self._inner_lay.addWidget(fr)

        neutro = (C["SURFACE2"], C["TEXTO"])
        if nao:
            _lista("Recibos sem lançamento na conta 1698", nao, C["NEGATIVO_BG"], C["NEGATIVO"])

        if extras:
            frame4, lay4 = _card("Só na Contabilidade (recebimento sem recibo neste relatório)")
            t4 = _tabela_esticando(["Data", "Seq.", "Doc.", "Histórico", "C. Partida", "Crédito", "Motivo"], "Histórico")
            for l in sorted(extras, key=lambda x: list(_MOTIVO).index(x["motivo"])):
                rw = t4.rowCount(); t4.insertRow(rw)
                bg, fg = neutro
                for c, v in enumerate([l["data"], l["sequencia"], l["doc"], l["historico"], l["conta_partida"]]):
                    t4.setItem(rw, c, _cell(v, bg=bg, fg=fg))
                t4.setItem(rw, 5, _cell(_fmt(l["credito"]), dir=True, bg=bg, fg=fg))
                t4.setItem(rw, 6, _cell(_MOTIVO[l["motivo"]], bg=bg, fg=fg, bold=l["motivo"] == "verificar"))
            _tbl_altura(t4)
            lay4.addWidget(t4)
            self._inner_lay.addWidget(frame4)

        if outras:
            _lista("Títulos de outras filiais (baixa no Razão da filial do título)", outras, *neutro)
        if adiant:
            _lista("Recibos de adiantamento (conta 1703)", adiant, *neutro)
        self._inner_lay.addStretch()

    def _err(self, msg):
        self._pb.hide(); self._bex.setEnabled(True); self._lbl_s.clear()
        QMessageBox.critical(self, "Erro", msg)
