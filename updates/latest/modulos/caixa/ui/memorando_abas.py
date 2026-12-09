"""
ui/memorando_abas.py — abas Memorando, Dinheiro Remetido, GoodCard e Contabilidade
"""
from __future__ import annotations
from PyQt6.QtCore import Qt, QThread, pyqtSignal
from PyQt6.QtWidgets import (
    QFileDialog, QFrame, QHBoxLayout, QLabel, QLineEdit,
    QMessageBox, QProgressBar, QScrollArea, QSizePolicy, QVBoxLayout,
    QWidget, QTextEdit,
)
from core.extratores_pdf import (
    extrair_cabecalho_memorando, tolerancia_do_pdf,
)
from core.helpers import to_iso
from supabase_config import supabase
from theme import COLORS

from core.validacao import TIPOS_PDF, validar_entradas
import logging
log = logging.getLogger(__name__)

C = COLORS
from ui.memorando_workers import DinheiroWorker, MemorandoWorker
from ui.memorando_comum import _btn_exec, _btn_limpar, _btn_sec, _campo_ro, _card, _cell, _css, _fmt, _tabela, _tbl_altura
from ui.memorando_cards import _build_card_prazo, _build_card_receb, _build_card_remessas, _build_card_saidas, _build_card_totais, _build_card_vendas


# ─────────────────────────────────────────────────────────────────────────────
# ABA MEMORANDO
# ─────────────────────────────────────────────────────────────────────────────

def _aviso_acerto_estoque(acerto: dict):
    """Faixa de alerta quando o memorando tem Devolução ou Venda - Acerto de Estoque (None se não tiver)."""
    itens = [(k, v) for k, v in acerto.items() if v]
    if not itens:
        return None
    linhas = "\n".join(f"   • {k} - ACERTO DE ESTOQUE: {_fmt(v)}" for k, v in itens)
    lb = QLabel("⚠ Este memorando tem acerto de estoque:\n" + linhas +
                "\nConfira o lançamento no Razão antes de fechar o caixa.")
    lb.setObjectName("aviso_acerto_estoque")
    lb.setWordWrap(True)
    lb.setStyleSheet(f"color:{C['ALERTA']};background:{_css(C['ALERTA_BG'])};"
                     f"border:1px solid {C['ALERTA']};border-radius:8px;"
                     "padding:10px 12px;font-size:10pt;font-weight:600;")
    return lb


class AbaMemoranado(QWidget):
    memo_state_atualizado = pyqtSignal(dict)

    def __init__(self, parent=None):
        super().__init__(parent)
        self._worker = None

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 8)
        root.setSpacing(6)

        # PDF
        pdf_row = QHBoxLayout(); pdf_row.setSpacing(8)
        lbl_pdf = QLabel("PDF")
        lbl_pdf.setFixedWidth(32)
        lbl_pdf.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
        self._e_pdf = _campo_ro()
        self._e_pdf.setPlaceholderText("Caminho do PDF do memorando...")
        btn_pdf = _btn_sec("Selecionar...", largura=110)
        btn_pdf.clicked.connect(self._sel_pdf)
        pdf_row.addWidget(lbl_pdf); pdf_row.addWidget(self._e_pdf); pdf_row.addWidget(btn_pdf)
        root.addLayout(pdf_row)

        # Loja / Data
        ld_row = QHBoxLayout(); ld_row.setSpacing(10)
        for label, attr, width, ph in [
            ("Loja","_e_loja",90,"ex: 37"),
            ("Data","_e_data",120,"dd/mm/aaaa"),
        ]:
            lbl = QLabel(label)
            lbl.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
            e = QLineEdit(); e.setPlaceholderText(ph); e.setFixedWidth(width)
            setattr(self, attr, e)
            ld_row.addWidget(lbl); ld_row.addWidget(e)
        ld_row.addStretch()
        root.addLayout(ld_row)

        # Botões
        btn_row = QHBoxLayout(); btn_row.setSpacing(8)
        self._btn_exec   = _btn_exec()
        self._btn_limpar = _btn_limpar()
        self._lbl_status = QLabel("")
        self._lbl_status.setStyleSheet(
            f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
        self._btn_exec.clicked.connect(self._executar)
        self._btn_limpar.clicked.connect(self._limpar)
        btn_row.addWidget(self._btn_exec)
        btn_row.addWidget(self._btn_limpar)
        self._btn_cancelar = _btn_sec("✖ Cancelar", 100)
        self._btn_cancelar.hide()
        self._btn_cancelar.clicked.connect(self._cancelar)
        btn_row.addWidget(self._btn_cancelar)
        btn_row.addSpacing(16)
        btn_row.addWidget(self._lbl_status)
        btn_row.addStretch()
        root.addLayout(btn_row)

        # Progress bar
        self._pb = QProgressBar()
        self._pb.setRange(0, 0)
        self._pb.setFixedHeight(4)
        self._pb.hide()
        root.addWidget(self._pb)

        # Scroll de resultados
        self._scroll = QScrollArea()
        self._scroll.setWidgetResizable(True)
        self._scroll.setStyleSheet("border:none;background:transparent;")
        self._scroll.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        self._inner = QWidget()
        self._inner.setStyleSheet("background:transparent;")
        self._inner_lay = QVBoxLayout(self._inner)
        self._inner_lay.setSpacing(12)
        self._inner_lay.setContentsMargins(0, 6, 6, 6)
        self._scroll.setWidget(self._inner)
        root.addWidget(self._scroll, 1)

    # ── Slots ────────────────────────────────────────────────────────────────

    def _sel_pdf(self):
        p, _ = QFileDialog.getOpenFileName(self, "PDF", filter="PDF (*.pdf)")
        if not p: return
        self._e_pdf.setText(p)
        # Novo memorando: loja/data vêm do cabeçalho DESTE PDF (não ficam os do anterior)
        # e o resultado anterior sai de cena, para não ser comparado com a contabilidade.
        loja = data = None
        try:
            loja, data = extrair_cabecalho_memorando(p, tolerancia_do_pdf(p))
        except Exception:
            pass
        self._e_loja.setText(loja or "")
        self._e_data.setText(data or "")
        self._limpar()
        self.memo_state_atualizado.emit({})

    def _executar(self):
        pdf  = self._e_pdf.text().strip()
        loja = self._e_loja.text().strip()
        data = self._e_data.text().strip()
        if not pdf:
            QMessageBox.warning(self, "Aviso", "Selecione o PDF."); return
        msg = validar_entradas((pdf, "PDF do memorando", TIPOS_PDF))
        if msg:
            QMessageBox.warning(self, "Arquivo inválido", msg); return
        if not loja or not data:
            try:
                l, d = extrair_cabecalho_memorando(pdf, tolerancia_do_pdf(pdf))
                if not loja and l: loja = l; self._e_loja.setText(l)
                if not data and d: data = d; self._e_data.setText(d)
            except Exception: pass
        if not loja or not data:
            QMessageBox.warning(self, "Campos", "Informe Loja e Data."); return
        self._btn_exec.setEnabled(False)
        self._pb.show()
        self._lbl_status.setText("Iniciando...")
        self._worker = MemorandoWorker(pdf, loja, data)
        self._worker.status.connect(self._lbl_status.setText)
        self._worker.concluido.connect(self._on_ok)
        self._worker.erro.connect(self._on_err)
        self._worker.cancelado.connect(self._on_cancelado)
        self._btn_cancelar.setEnabled(True)
        self._btn_cancelar.show()
        self._worker.start()

    def _cancelar(self):
        if self._worker is not None and self._worker.isRunning():
            self._btn_cancelar.setEnabled(False)
            self._lbl_status.setText("Cancelando…")
            self._worker.cancelar()

    def _on_cancelado(self):
        self._pb.hide()
        self._btn_cancelar.hide()
        self._btn_exec.setEnabled(True)
        self._lbl_status.setText("Cancelado")

    def _limpar(self):
        while self._inner_lay.count():
            item = self._inner_lay.takeAt(0)
            if item.widget(): item.widget().deleteLater()
        self._lbl_status.clear()

    def _on_ok(self, r):
        self._btn_cancelar.hide()
        self._pb.hide()
        self._btn_exec.setEnabled(True)
        self._lbl_status.setText("✔ Concluído")
        self._limpar()
        aviso = _aviso_acerto_estoque(r.get("acerto_estoque") or {})
        if aviso is not None:
            self._inner_lay.addWidget(aviso)
        # Recebimentos detalhados e Análise de remessas lado a lado (aproveita a largura da tela)
        par = QWidget()
        par_lay = QHBoxLayout(par); par_lay.setContentsMargins(0, 0, 0, 0); par_lay.setSpacing(12)
        par_lay.addWidget(_build_card_receb(r), 1, Qt.AlignmentFlag.AlignTop)
        par_lay.addWidget(_build_card_remessas(r), 1, Qt.AlignmentFlag.AlignTop)
        for card in [
            _build_card_totais(r),
            _build_card_vendas(r),
            par,
            _build_card_saidas(r),
            _build_card_prazo(r),
        ]:
            self._inner_lay.addWidget(card)
        self._inner_lay.addStretch()
        self.memo_state_atualizado.emit(r)

    def _on_err(self, msg):
        self._btn_cancelar.hide()
        self._pb.hide()
        self._btn_exec.setEnabled(True)
        self._lbl_status.setText("✘ Erro")
        QMessageBox.critical(self, "Erro", msg)


# ─────────────────────────────────────────────────────────────────────────────
# ABA DINHEIRO REMETIDO
# ─────────────────────────────────────────────────────────────────────────────

class AbaDinheiroRemetido(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self._worker = None

        root = QVBoxLayout(self); root.setContentsMargins(12,10,12,8); root.setSpacing(6)

        row = QHBoxLayout(); row.setSpacing(8)
        lbl = QLabel("Excel"); lbl.setFixedWidth(42)
        lbl.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
        self._e = _campo_ro(); self._e.setPlaceholderText("Razão Modelo I — Conta 6 (Excel)...")
        btn = _btn_sec("Selecionar...", largura=110)
        btn.clicked.connect(self._sel_excel)
        row.addWidget(lbl); row.addWidget(self._e); row.addWidget(btn)
        root.addLayout(row)

        # Fundo de troco: o que passa dele no saldo anterior também tem de ser remetido
        fr = QHBoxLayout(); fr.setSpacing(8)
        lf = QLabel("Fundo de troco")
        lf.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
        self._e_fundo = QLineEdit(); self._e_fundo.setFixedWidth(120)
        self._e_fundo.setPlaceholderText("ex: 500,00")
        self._e_fundo.setToolTip(
            "Valor que a loja guarda no caixa (conta 6) — o kit troco.\n"
            "Preenchido sozinho com o kit troco da loja; pode ser alterado neste cálculo.\n"
            "O saldo anterior acima dele é somado ao remetido do primeiro dia.\n"
            "Vazio = considera todo o saldo anterior como fundo.")
        self._lbl_fundo = QLabel("")
        self._lbl_fundo.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:8.5pt;background:transparent;border:none;")
        fr.addWidget(lf); fr.addWidget(self._e_fundo); fr.addSpacing(8); fr.addWidget(self._lbl_fundo); fr.addStretch()
        root.addLayout(fr)
        self._filial = ""

        br = QHBoxLayout(); br.setSpacing(8)
        self._bex = _btn_exec()
        self._blp = _btn_limpar()
        self._lbl_s = QLabel("")
        self._lbl_s.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
        self._bex.clicked.connect(self._calc)
        self._blp.clicked.connect(self._limpar)
        br.addWidget(self._bex); br.addWidget(self._blp)
        br.addSpacing(16); br.addWidget(self._lbl_s); br.addStretch()
        root.addLayout(br)

        self._pb = QProgressBar(); self._pb.setRange(0,0); self._pb.setFixedHeight(4); self._pb.hide()
        root.addWidget(self._pb)

        scroll = QScrollArea(); scroll.setWidgetResizable(True)
        scroll.setStyleSheet("border:none;background:transparent;")
        scroll.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        self._inner = QWidget(); self._inner.setStyleSheet("background:transparent;")
        self._inner_lay = QVBoxLayout(self._inner)
        self._inner_lay.setSpacing(10); self._inner_lay.setContentsMargins(0,4,4,4)
        scroll.setWidget(self._inner)
        root.addWidget(scroll, 1)

    def _limpar(self):
        while self._inner_lay.count():
            item = self._inner_lay.takeAt(0)
            if item.widget(): item.widget().deleteLater()
        self._lbl_s.clear()

    @staticmethod
    def _settings():
        from PyQt6.QtCore import QSettings
        return QSettings("Prisma", "Caixa")

    def _sel_excel(self):
        p = QFileDialog.getOpenFileName(self, "Excel", filter="Excel (*.xlsx *.xls)")[0]
        if not p:
            return
        self._e.setText(p)
        self._filial = ""; self._lbl_fundo.clear()
        try:
            from core.calculos_vendas import ler_cabecalho_razao
            cab = ler_cabecalho_razao(p)
        except Exception:
            log.exception("Erro ao ler cabeçalho do Razão")
            return
        self._filial = cab["filial"]
        from core.kit_troco import kit_troco
        kit = kit_troco(self._filial) if self._filial else None
        if kit is not None:                           # tabela oficial do kit troco
            salvo = f"{kit:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        else:                                         # loja fora da tabela: o que o auditor digitou
            salvo = self._settings().value(f"fundo_troco/{self._filial}", "") if self._filial else ""
        self._e_fundo.setText(str(salvo or ""))
        sa = cab["saldo_anterior"]
        info = f"Filial {self._filial or '?'}"
        if sa is not None:
            info += f" · saldo anterior {_fmt(sa)}"
        if kit is not None:
            info += " · fundo = kit troco da loja"
        elif not salvo:
            info += " · loja sem kit troco cadastrado: informe o fundo"
        self._lbl_fundo.setText(info)

    def _calc(self):
        c = self._e.text().strip()
        if not c: QMessageBox.warning(self,"Aviso","Selecione o arquivo Excel."); return
        txt = self._e_fundo.text().strip()
        fundo = None
        if txt:
            from core.helpers import parse_brl_to_float
            t = txt.replace("R$", "").strip()
            if "," not in t and t.count(".") == 1:      # aceita 500.00 também
                t = t.replace(".", ",")
            fundo = parse_brl_to_float(t)
            if self._filial:
                self._settings().setValue(f"fundo_troco/{self._filial}", txt)
        self._bex.setEnabled(False); self._pb.show(); self._lbl_s.setText("Calculando...")
        self._worker = DinheiroWorker(c, fundo)
        self._worker.concluido.connect(self._ok)
        self._worker.erro.connect(self._err)
        self._worker.start()

    def _ok(self, r):
        import pandas as pd
        self._pb.hide(); self._bex.setEnabled(True); self._lbl_s.setText("✔ Concluído")
        self._limpar()

        # Card totais
        frame, lay = _card("Totais do Período")
        row_h = QHBoxLayout(); row_h.setSpacing(10)
        for titulo, valor, cor in [
            ("Total Remetido", r["total_periodo"],          C["CIANO"]),
            ("Sucata",         r["sucata_total"],            C["TEXTO"]),
            ("Total Anterior", r["total_anterior_val"] or 0, C["TEXTO_SEC"]),
            ("Fundo de Troco", r["fundo_troco"] if r.get("fundo_troco") is not None
                               else (r["total_anterior_val"] or 0), C["TEXTO_SEC"]),
            ("Sobra a Remeter", r.get("sobra_anterior") or 0,
                               C["NEGATIVO"] if r.get("sobra_anterior") else C["TEXTO_SEC"]),
            ("Saldo Final",    r["total_saldo_final_val"] or 0, C["TEXTO_SEC"]),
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
                "font-family:Consolas,monospace;background:transparent;border:none;")
            cl.addWidget(lt); cl.addWidget(lv); row_h.addWidget(cell, 1)
        lay.addLayout(row_h)
        if r.get("fundo_troco") is None:
            nota = "Fundo de troco não informado: o saldo anterior inteiro foi tratado como fundo."
        elif r.get("sobra_anterior"):
            nota = (f"Saldo anterior {_fmt(r['total_anterior_val'] or 0)} − fundo {_fmt(r['fundo_troco'])} = "
                    f"{_fmt(r['sobra_anterior'])}, somado ao remetido do primeiro dia.")
        else:
            nota = ""
        if nota:
            ln = QLabel(nota); ln.setWordWrap(True)
            ln.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:8.5pt;background:transparent;border:none;")
            lay.addWidget(ln)
        self._inner_lay.addWidget(frame)

        # Card único: remetido por dia (calculado) × lançamentos "DINHEIRO REMETIDO" no Razão
        frame3, lay3 = _card("Remetido por Dia × Lançamento DINHEIRO REMETIDO")
        status_dr = r.get("status_dr")
        por_dia = r["por_dia"]; linhas_dr = r["linhas_dr"] or []

        esperado_dia: dict = {}
        if not por_dia.empty:
            for _, rowpd in por_dia.iterrows():
                esperado_dia[pd.to_datetime(rowpd["data"]).strftime("%d/%m/%Y")] = float(rowpd["remetido"])

        def _valor_lanc(l):
            return float(l["debito"] if l["debito"] != 0 else l["credito"])

        lanc_por_dia: dict = {}
        for l in linhas_dr:
            lanc_por_dia.setdefault(l["data"], []).append(l)

        def _dkey(d):
            return pd.to_datetime(d, format="%d/%m/%Y", errors="coerce")

        def _aviso(txt, cor, bg):
            lb = QLabel(txt); lb.setWordWrap(True)
            lb.setStyleSheet(f"color:{cor};background:{_css(bg)};border:none;border-radius:6px;"
                             "padding:8px 10px;font-size:10pt;font-weight:600;")
            return lb

        if status_dr == "sem_lancamento":
            lay3.addWidget(_aviso(
                "⚠ Nenhum lançamento 'DINHEIRO REMETIDO' encontrado no período.\n"
                f"👉 Valor a lançar: {_fmt(r.get('valor_ajustado') or 0)}",
                C["NEGATIVO"], C["NEGATIVO_BG"]))
        if status_dr != "sem_lancamento" or esperado_dia:
            t3 = _tabela(["Data","Seq.","Lote","Voucher","C. Partida","D/C","Valor Lançado","Valor Calculado","Status"])
            datas = sorted(set(esperado_dia) | set(lanc_por_dia), key=_dkey)
            for d_fmt in datas:
                calc  = esperado_dia.get(d_fmt)
                lancs = lanc_por_dia.get(d_fmt, [])
                total = sum(_valor_lanc(l) for l in lancs)
                if not lancs:
                    st, ok = "— Sem lançamento", False
                elif calc is None:
                    st, ok = "✘ Sem cálculo", False
                else:
                    ok = round(abs(total), 2) == round(abs(calc), 2)   # valor exato (centavo)
                    st = "✔ OK" if ok else "⚠ Divergente"
                bg = C["POSITIVO_BG"] if ok else C["NEGATIVO_BG"]
                fg = C["POSITIVO"]    if ok else C["NEGATIVO"]
                for l in (lancs or [None]):
                    rw = t3.rowCount(); t3.insertRow(rw)
                    t3.setItem(rw, 0, _cell(d_fmt))
                    if l is None:
                        for c in range(1, 6):
                            t3.setItem(rw, c, _cell(""))
                        t3.setItem(rw, 6, _cell("—", dir=True))
                    else:
                        sinal = "DEB" if l["debito"] != 0 else "CRED"
                        for c, txt in enumerate([l["sequencia"], l["lote"], l["voucher"], l["conta_partida"], sinal], start=1):
                            t3.setItem(rw, c, _cell("" if txt is None else str(txt)))
                        t3.setItem(rw, 6, _cell(_fmt(_valor_lanc(l)), dir=True))
                    t3.setItem(rw, 7, _cell(_fmt(calc) if calc is not None else "—", dir=True))
                    t3.setItem(rw, 8, _cell(st, bg=bg, fg=fg, bold=True))
            _tbl_altura(t3)
            lay3.addWidget(t3)
        if status_dr != "sem_lancamento":
            lanc = float(r.get("valor_lancado_dr") or 0.0)
            if status_dr == "correto":
                lay3.addWidget(_aviso(f"✔ Total lançado {_fmt(lanc)} — confere com o calculado.",
                                      C["POSITIVO"], C["POSITIVO_BG"]))
            else:
                aj = float(r.get("valor_ajustado") or 0.0)
                lay3.addWidget(_aviso(
                    f"✘ Total lançado {_fmt(lanc)}\n"
                    f"Valor correto (ajustado): {_fmt(aj)}\n"
                    f"Diferença: {_fmt(abs(abs(lanc) - abs(aj)))}",
                    C["NEGATIVO"], C["NEGATIVO_BG"]))
        self._inner_lay.addWidget(frame3)
        self._inner_lay.addStretch()

    def _err(self, msg):
        self._pb.hide(); self._bex.setEnabled(True)
        QMessageBox.critical(self,"Erro",msg)


# ─────────────────────────────────────────────────────────────────────────────
# ABA GOODCARD
# ─────────────────────────────────────────────────────────────────────────────

class AbaGoodCard(QWidget):
    """PDF de notas fiscais (COND. GOOD...) × Razão: linhas da nota na contabilidade,
    verde se a conta partida é 1253 (GoodCard), vermelho se for outra."""

    def __init__(self, get_razao=None, parent=None):
        super().__init__(parent)
        self._worker = None
        self._get_razao = get_razao or (lambda: "")   # caminho do Excel carregado na aba Contabilidade
        root = QVBoxLayout(self); root.setContentsMargins(12,10,12,8); root.setSpacing(6)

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

        self._e_pdf   = _linha("Notas (PDF)", "Relatório de venda à vista — notas fiscais (PDF)...", "PDF (*.pdf)")
        self._lbl_razao = QLabel("")
        self._lbl_razao.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
        root.addWidget(self._lbl_razao)

        br = QHBoxLayout(); br.setSpacing(8)
        self._bex = _btn_exec("▶   Conferir", 130)
        self._blp = _btn_limpar()
        self._lbl_s = QLabel("")
        self._lbl_s.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
        self._bex.clicked.connect(self._calc)
        self._blp.clicked.connect(self._limpar)
        br.addWidget(self._bex); br.addWidget(self._blp); br.addSpacing(16); br.addWidget(self._lbl_s); br.addStretch()
        root.addLayout(br)

        self._pb = QProgressBar(); self._pb.setRange(0,0); self._pb.setFixedHeight(4); self._pb.hide()
        root.addWidget(self._pb)

        scroll = QScrollArea(); scroll.setWidgetResizable(True)
        scroll.setStyleSheet("border:none;background:transparent;")
        self._inner = QWidget(); self._inner.setStyleSheet("background:transparent;")
        self._inner_lay = QVBoxLayout(self._inner)
        self._inner_lay.setSpacing(10); self._inner_lay.setContentsMargins(0,4,4,4)
        scroll.setWidget(self._inner)
        root.addWidget(scroll, 1)

    def _limpar(self):
        while self._inner_lay.count():
            item = self._inner_lay.takeAt(0)
            if item.widget(): item.widget().deleteLater()
        self._lbl_s.clear()

    def _calc(self):
        pdf, razao = self._e_pdf.text().strip(), (self._get_razao() or "").strip()
        if not pdf:
            QMessageBox.warning(self, "Aviso", "Selecione o PDF de notas."); return
        if not razao:
            QMessageBox.warning(self, "Aviso", "Selecione o Excel na aba Contabilidade primeiro."); return
        self._lbl_razao.setText(f"Contabilidade: {razao}")
        self._bex.setEnabled(False); self._pb.show(); self._lbl_s.setText("Conferindo...")

        from core.goodcard import cruzar_com_contabilidade, ler_todas_notas
        class W(QThread):
            concluido = pyqtSignal(object); erro = pyqtSignal(str)
            def run(s):
                try:
                    todas = ler_todas_notas(pdf)
                    notas = [n for n in todas if n["cond"].startswith("GOOD")]
                    s.concluido.emit({"notas": notas, **cruzar_com_contabilidade(notas, razao, todas)})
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
        notas, linhas, nao = r["notas"], r["linhas"], r["nao_encontradas"]
        div_val, so_cont = r["divergencias_valor"], r["so_contabilidade"]
        fora = r.get("cartao_fora_do_relatorio") or []
        self._lbl_s.setText("✔ Concluído" if notas else "Nenhuma nota GOOD no PDF")

        n_ok  = sum(1 for l in linhas if l["ok"])
        n_div = len(linhas) - n_ok

        # Totais
        frame, lay = _card("Resumo")
        row_h = QHBoxLayout(); row_h.setSpacing(10)
        for titulo, valor, cor in [
            ("Notas GOOD no PDF",         str(len(notas)),   C["CIANO"]),
            ("Total das notas",           _fmt(sum(n["total"] for n in notas)), C["TEXTO"]),
            ("Linhas na conta 1253",      str(n_ok),         C["POSITIVO"]),
            ("Linhas em outra conta",     str(n_div),        C["NEGATIVO"] if n_div else C["TEXTO_SEC"]),
            ("Notas não encontradas",     str(len(nao)),     C["NEGATIVO"] if nao else C["TEXTO_SEC"]),
            ("Valor diverge do PDF",      str(len(div_val)), C["NEGATIVO"] if div_val else C["TEXTO_SEC"]),
            ("Só na Contabilidade",       str(len(so_cont)), C["NEGATIVO"] if so_cont else C["TEXTO_SEC"]),
            ("Conta 2157 fora do relatório", str(len(fora)),  C["NEGATIVO"] if fora else C["TEXTO_SEC"]),
        ]:
            cell = QFrame()
            cell.setStyleSheet(
                f"QFrame{{background:{C['SURFACE2']};border:1px solid {C['BORDA']};border-radius:8px;}}")
            cl = QVBoxLayout(cell); cl.setContentsMargins(12,8,12,8); cl.setSpacing(2)
            lt = QLabel(titulo)
            lt.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:8pt;background:transparent;border:none;")
            lv = QLabel(valor)
            lv.setStyleSheet(f"color:{cor};font-size:12pt;font-weight:700;"
                             "font-family:Consolas,monospace;background:transparent;border:none;")
            cl.addWidget(lt); cl.addWidget(lv); row_h.addWidget(cell, 1)
        lay.addLayout(row_h)
        if div_val:
            aviso = QLabel("⚠ O valor na Contabilidade não bate com o PDF nas notas:\n" + "\n".join(
                f"• Nota {d['nota']}: PDF {_fmt(d['total'])} × Contabilidade "
                f"crédito {_fmt(d['credito'])} / débito {_fmt(d['debito'])}" for d in div_val))
            aviso.setWordWrap(True)
            aviso.setStyleSheet(f"color:{C['NEGATIVO']};background:{_css(C['NEGATIVO_BG'])};border:none;"
                                "border-radius:6px;padding:8px 10px;font-size:10pt;font-weight:600;")
            lay.addWidget(aviso)
        if so_cont:
            docs = sorted({l["doc"] or "?" for l in so_cont})
            aviso2 = QLabel(f"⚠ {len(so_cont)} lançamento(s) na conta 1253 sem nota GOOD no PDF "
                            f"(doc.: {', '.join(docs)}). Veja a tabela abaixo.")
            aviso2.setWordWrap(True)
            aviso2.setStyleSheet(f"color:{C['NEGATIVO']};background:{_css(C['NEGATIVO_BG'])};border:none;"
                                 "border-radius:6px;padding:8px 10px;font-size:10pt;font-weight:600;")
            lay.addWidget(aviso2)
        if fora:
            notas_f = sorted({l["nota"] for l in fora}, key=lambda x: (len(x), x))
            aviso3 = QLabel(f"⚠ {len(fora)} lançamento(s) na conta 2157 (cartão) com nota que NÃO está no "
                            f"relatório — nota(s): {', '.join(notas_f[:15])}"
                            + (f" e mais {len(notas_f) - 15}" if len(notas_f) > 15 else "")
                            + f". Total: {_fmt(sum(l['credito'] for l in fora))}. Veja a tabela abaixo.")
            aviso3.setWordWrap(True)
            aviso3.setStyleSheet(f"color:{C['NEGATIVO']};background:{_css(C['NEGATIVO_BG'])};border:none;"
                                 "border-radius:6px;padding:8px 10px;font-size:10pt;font-weight:600;")
            lay.addWidget(aviso3)
        self._inner_lay.addWidget(frame)
        avisos = []
        if div_val:
            avisos.append("Valor na Contabilidade diferente do PDF nas notas: "
                          + ", ".join(d["nota"] for d in div_val) + ".")
        if so_cont:
            avisos.append(f"{len(so_cont)} lançamento(s) na conta 1253 estão só na Contabilidade "
                          "(a nota não é GOOD no PDF ou não está nele).")
        if fora:
            avisos.append(f"{len(fora)} lançamento(s) na conta 2157 (cartão) têm nota que não está no "
                          "relatório (qualquer condição: GoodCard, débito ou crédito).")
        if avisos:
            QMessageBox.warning(self, "GoodCard — atenção", "\n\n".join(avisos))

        # Conta 2157 (cartão) com nota que não consta no relatório
        if fora:
            frame5, lay5 = _card("Na Contabilidade (conta 2157) mas fora do relatório")
            t5 = _tabela(["Data","Seq.","Lote","Voucher","Doc.","Nota","Histórico","C. Partida","Débito","Crédito","Situação"])
            for l in fora:
                rw = t5.rowCount(); t5.insertRow(rw)
                for c, v in enumerate([l["data"], l["sequencia"], l["lote"], l["voucher"], l["doc"],
                                       l["nota"], l["historico"], l["conta_partida"]]):
                    t5.setItem(rw, c, _cell(v, bg=C["NEGATIVO_BG"], fg=C["NEGATIVO"]))
                t5.setItem(rw, 8, _cell(_fmt(l["debito"])  if l["debito"]  else "—", dir=True, bg=C["NEGATIVO_BG"], fg=C["NEGATIVO"]))
                t5.setItem(rw, 9, _cell(_fmt(l["credito"]) if l["credito"] else "—", dir=True, bg=C["NEGATIVO_BG"], fg=C["NEGATIVO"]))
                t5.setItem(rw, 10, _cell("Nota não está no relatório", bg=C["NEGATIVO_BG"], fg=C["NEGATIVO"], bold=True))
            _tbl_altura(t5)
            lay5.addWidget(t5)
            self._inner_lay.addWidget(frame5)

        # Lançado na 1253 que não está no PDF como GOOD
        if so_cont:
            frame4, lay4 = _card("Só na Contabilidade (conta 1253 sem nota GOOD no PDF)")
            t4 = _tabela(["Data","Seq.","Lote","Voucher","Doc.","Histórico","C. Partida","Débito","Crédito","Situação no PDF"])
            for l in so_cont:
                rw = t4.rowCount(); t4.insertRow(rw)
                for c, v in enumerate([l["data"], l["sequencia"], l["lote"], l["voucher"], l["doc"],
                                       l["historico"], l["conta_partida"]]):
                    t4.setItem(rw, c, _cell(v, bg=C["NEGATIVO_BG"], fg=C["NEGATIVO"]))
                t4.setItem(rw, 7, _cell(_fmt(l["debito"])  if l["debito"]  else "—", dir=True, bg=C["NEGATIVO_BG"], fg=C["NEGATIVO"]))
                t4.setItem(rw, 8, _cell(_fmt(l["credito"]) if l["credito"] else "—", dir=True, bg=C["NEGATIVO_BG"], fg=C["NEGATIVO"]))
                sit = f"Nota no PDF com cond. {l['cond_pdf']}" if l["cond_pdf"] else "Nota não está no PDF"
                t4.setItem(rw, 9, _cell(sit, bg=C["NEGATIVO_BG"], fg=C["NEGATIVO"], bold=True))
            _tbl_altura(t4)
            lay4.addWidget(t4)
            self._inner_lay.addWidget(frame4)

        # Linhas na contabilidade
        frame2, lay2 = _card("Linhas na Contabilidade")
        tbl = _tabela(["Nota","Valor NF (PDF)","Cliente","Cond.","Data","Seq.","Lote","Voucher","Doc.","Histórico",
                       "C. Partida","Débito","Crédito","Status"])
        for l in sorted(linhas, key=lambda x: (x["nota"], x["sequencia"])):
            bg = C["POSITIVO_BG"] if l["ok"] else C["NEGATIVO_BG"]
            fg = C["POSITIVO"]    if l["ok"] else C["NEGATIVO"]
            rw = tbl.rowCount(); tbl.insertRow(rw)
            vals = [l["nota"], None, l["cliente"], l["cond"], l["data"], l["sequencia"], l["lote"],
                    l["voucher"], l["doc"], l["historico"], l["conta_partida"]]
            for c, v in enumerate(vals):
                if v is not None:
                    tbl.setItem(rw, c, _cell(v, bg=bg, fg=fg))
            vbg = bg if l["valor_ok"] else C["ALERTA"]
            tbl.setItem(rw, 1, _cell(_fmt(l["total_nf"]) + ("" if l["valor_ok"] else "  ⚠"), dir=True,
                                     bg=vbg, fg=fg if l["valor_ok"] else "#000000", bold=not l["valor_ok"]))
            tbl.setItem(rw, 11, _cell(_fmt(l["debito"])  if l["debito"]  else "—", dir=True, bg=bg, fg=fg))
            tbl.setItem(rw, 12, _cell(_fmt(l["credito"]) if l["credito"] else "—", dir=True, bg=bg, fg=fg))
            tbl.setItem(rw, 13, _cell("✔ GoodCard (1253)" if l["ok"] else "✘ Outra conta", bg=bg, fg=fg, bold=True))
        _tbl_altura(tbl)
        lay2.addWidget(tbl)
        self._inner_lay.addWidget(frame2)

        # Notas sem nenhuma linha na contabilidade
        if nao:
            frame3, lay3 = _card("Notas GOOD sem lançamento na Contabilidade")
            t3 = _tabela(["Nota","Cliente","Cond.","Data","Valor"])
            for n in nao:
                rw = t3.rowCount(); t3.insertRow(rw)
                for c, v in enumerate([n["nota"], n["cliente"], n["cond"], n["data"]]):
                    t3.setItem(rw, c, _cell(v, bg=C["NEGATIVO_BG"], fg=C["NEGATIVO"]))
                t3.setItem(rw, 4, _cell(_fmt(n["total"]), dir=True, bg=C["NEGATIVO_BG"], fg=C["NEGATIVO"]))
            _tbl_altura(t3)
            lay3.addWidget(t3)
            self._inner_lay.addWidget(frame3)
        self._inner_lay.addStretch()

    def _err(self, msg):
        self._pb.hide(); self._bex.setEnabled(True); self._lbl_s.clear()
        QMessageBox.critical(self, "Erro", msg)


# ─────────────────────────────────────────────────────────────────────────────
# ABA CONTABILIDADE
# ─────────────────────────────────────────────────────────────────────────────

class AbaContabilidade(QWidget):
    """Razão Modelo I: análise da contabilidade e conciliação com o Memorando."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._worker = None
        self._memo = None            # resultado da aba Memorando (set_memo)
        root = QVBoxLayout(self); root.setContentsMargins(12,10,12,8); root.setSpacing(6)
        row = QHBoxLayout(); row.setSpacing(8)
        lbl = QLabel("Excel"); lbl.setFixedWidth(42)
        lbl.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
        self._e = _campo_ro(); self._e.setPlaceholderText("Razão Modelo I (Excel)...")
        btn = _btn_sec("Selecionar...", largura=110)
        btn.clicked.connect(lambda: (
            lambda p: self._e.setText(p) if p else None
        )(QFileDialog.getOpenFileName(self,"Excel",filter="Excel (*.xlsx *.xls)")[0]))
        row.addWidget(lbl); row.addWidget(self._e); row.addWidget(btn)
        root.addLayout(row)

        br = QHBoxLayout(); br.setSpacing(8)
        self._bex = _btn_exec("▶   Analisar Razão", 180)
        self._bcn = _btn_exec("⇄   Conciliar com Memorando", 260)
        self._blp = _btn_limpar()
        self._pb  = QProgressBar(); self._pb.setRange(0,0); self._pb.setFixedHeight(4); self._pb.hide()
        self._bex.clicked.connect(self._exec)
        self._bcn.clicked.connect(self._conciliar)
        br.addWidget(self._bex); br.addWidget(self._bcn); br.addWidget(self._blp); br.addWidget(self._pb); br.addStretch()
        root.addLayout(br)

        self._lbl_memo = QLabel("")
        self._lbl_memo.setStyleSheet(f"color:{C['TEXTO_SEC']};font-size:9pt;background:transparent;border:none;")
        root.addWidget(self._lbl_memo)
        self.set_memo(None)

        self._saida = QTextEdit(); self._saida.setReadOnly(True)
        self._saida.setStyleSheet(
            f"background:{C['SURFACE2']};color:{C['TEXTO']};"
            "font-family:Consolas,monospace;font-size:9.5pt;"
            f"border:1px solid {C['BORDA']};border-radius:6px;")
        self._blp.clicked.connect(self._saida.clear)
        root.addWidget(self._saida, 1)

    # ── Memorando (vem da aba Memorando) ─────────────────────────────────────
    def set_memo(self, r):
        self._memo = r
        if r:
            self._lbl_memo.setText(f"✔ Memorando carregado — loja {r.get('loja','?')} · {r.get('data','?')}")
        else:
            self._lbl_memo.setText("⚠ Rode primeiro a aba Memorando para gerar a base de comparação.")

    def _fim(self):
        self._pb.hide(); self._bex.setEnabled(True); self._bcn.setEnabled(True)

    def _rodar(self, fn, ao_concluir):
        self._bex.setEnabled(False); self._bcn.setEnabled(False); self._pb.show()
        class W(QThread):
            concluido = pyqtSignal(object); erro = pyqtSignal(str)
            def run(s):
                try: s.concluido.emit(fn())
                except Exception as e:
                    log.exception("Erro em %s", __name__)
                    s.erro.emit(str(e))
        self._worker = W()
        self._worker.concluido.connect(lambda res: (self._fim(), ao_concluir(res)))
        self._worker.erro.connect(lambda m: (self._fim(), QMessageBox.critical(self,"Erro",m)))
        self._worker.start()

    # ── Análise da contabilidade (só o Razão) ────────────────────────────────
    def _exec(self):
        c = self._e.text().strip()
        if not c: QMessageBox.warning(self,"Aviso","Selecione o Excel."); return
        from core.livro_fiscal_logic import analisar_contabil
        self._rodar(lambda: analisar_contabil(c), self._saida.setPlainText)

    # ── Conciliação Memorando × Contabilidade ────────────────────────────────
    def _conciliar(self):
        c = self._e.text().strip()
        if not c: QMessageBox.warning(self,"Aviso","Selecione o Excel."); return
        if not self._memo:
            QMessageBox.warning(self,"Aviso","Rode primeiro a aba Memorando."); return
        from core.conciliacao_memorando import conciliar_memorando_contabilidade, memo_state_de_resultado
        memo = memo_state_de_resultado(self._memo)
        self._rodar(lambda: conciliar_memorando_contabilidade(c, memo), self._mostrar_conciliacao)

    def _mostrar_conciliacao(self, res):
        import html
        cores = {"div": "#ff5c5c", "titulo": C["CIANO"], "ok": "#34d47a"}
        partes = []
        for texto, tag in res["linhas"]:
            cor = cores.get(tag)
            t = html.escape(texto).replace(" ", "&nbsp;") or "&nbsp;"
            partes.append(f'<span style="color:{cor};{"font-weight:600;" if tag=="titulo" else ""}">{t}</span>' if cor else t)
        self._saida.setHtml('<div style="font-family:Consolas,monospace;white-space:pre;">' + "<br>".join(partes) + "</div>")

        if res["alertas"]:
            self._alertar(res["alertas"])

    def _alertar(self, alertas):
        from core.auth import get_current_user
        from core.conciliacao_memorando import registrar_divergencia
        m = self._memo or {}
        usuario = (get_current_user() or {}).get("username")
        for tipo, detalhes in alertas:
            QMessageBox.warning(self, f"Alerta de Divergência — {tipo}",
                                f"⚠️ Diferença identificada ({tipo}).\n\n{detalhes}")
            try:
                registrar_divergencia(supabase, m.get("loja",""), to_iso(m.get("data","")),
                                      tipo, detalhes, usuario)
            except Exception as e:
                log.exception("Erro em %s", __name__)
                log.warning(f"[WARN] divergência não registrada: {e}", exc_info=True)
