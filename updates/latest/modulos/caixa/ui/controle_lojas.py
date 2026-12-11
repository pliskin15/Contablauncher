"""
ui/controle_lojas.py — Controle de Lojas em PyQt6
Planilha interativa com clique para mudar status, observações e resumo.
"""
from __future__ import annotations
import calendar
import copy
from datetime import date, datetime
from PyQt6.QtCore import Qt, QSize, QThread, pyqtSignal
from PyQt6.QtGui import QColor, QCursor
from PyQt6.QtWidgets import (
    QComboBox, QDialog, QFormLayout, QFrame, QHBoxLayout, QHeaderView,
    QInputDialog, QToolButton, QLabel, QLineEdit, QListWidget, QListWidgetItem, QMenu, QMessageBox,
    QPushButton, QScrollArea, QSizePolicy, QSpacerItem, QSplitter,
    QSpinBox, QStackedWidget, QTableWidget, QTableWidgetItem, QTextEdit,
    QVBoxLayout, QWidget,
)
from config import CORES_STATUS, MESES_PTBR, STATUS_OPCOES
from core.controle_logic import (
    eh_perfil_teste, faixa_do_teste, sem_teste,
    agrupar_por_regional, carregar_analise_vales, loja_abre_domingo,
    carregar_lojas, carregar_perfis,
    salvar_perfis, limpar_todos_os_perfis, excluir_perfil,
)
from core.troca_auditor import lojas_que_continuam, pode_trocar_auditor
from core.helpers import normalizar_loja_valor
from theme import COLORS

import logging
log = logging.getLogger(__name__)

C = COLORS
PRAZO_DIAS = 2

# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _btn(texto, perigo=False, largura=None, cor=None):
    b = QPushButton(texto); b.setFixedHeight(34)
    b.setCursor(Qt.CursorShape.PointingHandCursor)
    if perigo: b.setObjectName("btn_perigo")
    if largura: b.setFixedWidth(largura)
    if cor:
        b.setStyleSheet(f"QPushButton{{background:{cor};color:#fff;border:none;border-radius:6px;font-weight:600;}}"
                        f"QPushButton:hover{{background:{cor}cc;}}")
    return b

def _titulo(texto):
    l = QLabel(texto)
    l.setStyleSheet(f"color:{C['CIANO']};font-size:8pt;font-weight:700;letter-spacing:2px;background:transparent;border:none;padding-bottom:6px;")
    return l

def _sep():
    l = QLabel(); l.setFixedHeight(1); l.setStyleSheet(f"background:{C['BORDA']};border:none;"); return l

def _legenda():
    w = QWidget(); w.setStyleSheet("background:transparent;border:none;")
    lay = QHBoxLayout(w); lay.setContentsMargins(0,4,0,6); lay.setSpacing(10)
    lay.addWidget(QLabel("Legenda:"))
    for s in STATUS_OPCOES:
        cor = CORES_STATUS.get(s,"#7f8c8d")
        lbl = QLabel(f"  {s}")
        lbl.setStyleSheet(f"background:{cor};color:#fff;border-radius:4px;padding:2px 6px;font-size:8pt;border:none;")
        lay.addWidget(lbl)
    lay.addStretch(); return w

# ─────────────────────────────────────────────────────────────────────────────
# WORKER
# ─────────────────────────────────────────────────────────────────────────────

class CarregarDadosWorker(QThread):
    concluido = pyqtSignal(list, list, dict)
    erro      = pyqtSignal(str)
    def __init__(self, usuario): super().__init__(); self._u = usuario
    def run(self):
        try: self.concluido.emit(carregar_lojas(), carregar_perfis(self._u, incluir_teste=True), carregar_analise_vales())
        except Exception as e:
            log.exception("Erro em %s", __name__)
            self.erro.emit(str(e))

# ─────────────────────────────────────────────────────────────────────────────
# CÉLULA DE STATUS — clicável com menu de contexto
# ─────────────────────────────────────────────────────────────────────────────

class CelulaStatus(QLabel):
    """Célula colorida da planilha. Clique direito (ou esquerdo) abre menu de status."""

    status_alterado = pyqtSignal(str, str, str)  # (loja_nome, dia_str, novo_status)

    def __init__(self, loja_nome, dia_str, status_inicial, dentro_vigencia, parent=None, faixa=None):
        super().__init__(parent)
        self._loja       = loja_nome
        self._dia        = dia_str
        self._vigencia   = dentro_vigencia
        self._faixa      = faixa          # (ini, fim) da vigência desta loja no perfil
        self._status     = status_inicial
        self.setFixedSize(38, 26)
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.setStyleSheet("font-size:7pt;border:1px solid #1e2333;border-radius:2px;")
        self._aplicar_cor(status_inicial)
        self.setCursor(QCursor(Qt.CursorShape.PointingHandCursor))

    def _aplicar_cor(self, status):
        self._status = status
        if not self._vigencia:
            # dia de outro auditor (troca de auditor): não é deste perfil, não se preenche
            self.setStyleSheet(f"background:{C['BG']};color:{C['TEXTO_DES']};font-size:7pt;"
                               f"border:1px dashed {C['BORDA']};border-radius:2px;")
            self.setText("·")
            ini, fim = self._faixa or (None, None)
            self.setToolTip(f"Dia {self._dia}: a loja {self._loja} é de outro auditor neste dia"
                            + (f" (este perfil responde pelos dias {ini}–{fim})." if ini else "."))
            self.setCursor(QCursor(Qt.CursorShape.ForbiddenCursor))
            return
        cor = CORES_STATUS.get(status, C["SURFACE2"])
        texto = "" if status else normalizar_loja_valor(self._loja)
        self.setStyleSheet(
            f"background:{cor};color:#ffffff;font-size:7pt;"
            "border:1px solid #1e2333;border-radius:2px;")
        self.setText(texto)

    def mousePressEvent(self, event):
        if not self._vigencia:
            QMessageBox.information(self, "Bloqueado", self.toolTip() or
                                    f"Dia {self._dia} está fora da vigência desta loja.")
            return
        menu = QMenu(self)
        menu.setStyleSheet(f"""
            QMenu{{background:{C['SURFACE']};color:{C['TEXTO']};border:1px solid {C['BORDA']};border-radius:6px;padding:4px;}}
            QMenu::item{{padding:6px 20px;border-radius:4px;}}
            QMenu::item:selected{{background:{C['ACENTO']};color:#fff;}}
        """)
        # Limpar opção
        act_limpar = menu.addAction("— Limpar")
        menu.addSeparator()
        for s in STATUS_OPCOES:
            cor = CORES_STATUS.get(s, C["SURFACE2"])
            act = menu.addAction(s)
            act.setData(s)
            # Coloca um quadradinho colorido como ícone visual (via setToolTip)
            act.setToolTip(s)
        menu.addSeparator()
        menu.addAction(act_limpar)

        # Reposiciona as ações com cor
        menu.clear()
        for s in STATUS_OPCOES:
            act = menu.addAction(s)
            act.setData(s)
        menu.addSeparator()
        limpar = menu.addAction("— Limpar")
        limpar.setData("")

        chosen = menu.exec(self.mapToGlobal(event.pos()))
        if chosen:
            novo = chosen.data()
            self._aplicar_cor(novo)
            self.status_alterado.emit(self._loja, self._dia, novo)


# ─────────────────────────────────────────────────────────────────────────────
# PLANILHA DO PERFIL — grade interativa
# ─────────────────────────────────────────────────────────────────────────────

class PlanilhaPerfil(QWidget):
    voltar  = pyqtSignal()
    salvo   = pyqtSignal()

    def __init__(self, perfil, lojas, usuario, perfis, parent=None):
        super().__init__(parent)
        self._perfil  = perfil
        self._lojas   = lojas
        self._usuario = usuario
        self._teste   = eh_perfil_teste(perfil)
        # perfil real nunca disputa loja/vigência com o perfil "teste" (e vice-versa)
        self._perfis  = [perfil] if self._teste else sem_teste(perfis)
        self._celulas: dict[tuple, CelulaStatus] = {}
        self._build()

    def _build(self):
        root = QVBoxLayout(self); root.setContentsMargins(10,10,10,10); root.setSpacing(6)

        # Header
        hdr = QHBoxLayout()
        rotulo = f"{self._perfil.get('nome','')} — {self._perfil.get('mes','')}"
        lbl = QLabel(rotulo)
        lbl.setStyleSheet(f"color:{C['TEXTO']};font-size:12pt;font-weight:700;background:transparent;border:none;")
        bv = _btn("← Voltar", largura=90); bv.setObjectName("btn_secundario"); bv.clicked.connect(self.voltar)
        hdr.addWidget(lbl); hdr.addStretch(); hdr.addWidget(bv)
        root.addLayout(hdr)

        # Abas: status de entrega (planilha de sempre) | fechamento enviado pelas lojas na web
        from PyQt6.QtWidgets import QTabWidget
        self._abas = QTabWidget(); self._abas.setDocumentMode(True)
        self._abas.setStyleSheet(f"QTabBar::tab {{ padding:6px 16px; font-size:9pt; }}"
                                 f"QTabBar::tab:selected {{ color:{C['ACENTO']}; font-weight:700; }}")
        aba_status = QWidget(); status_lay = QVBoxLayout(aba_status)
        status_lay.setContentsMargins(0,6,0,0); status_lay.setSpacing(6)
        self._abas.addTab(aba_status, "Status de entrega")
        self._aba_fechamento = QWidget(); QVBoxLayout(self._aba_fechamento).setContentsMargins(0,6,0,0)
        self._abas.addTab(self._aba_fechamento, "Fechamento das lojas (TESTE)")
        self._abas.currentChanged.connect(self._abrir_aba_fechamento)
        self._faixas: dict[str, tuple[int, int]] = {}
        root.addWidget(self._abas, 1)
        status_lay.addWidget(_legenda())
        status_lay.addWidget(_sep())

        # Dados do mês
        mes_full = self._perfil.get("mes","")
        try:
            mes_nome, ano_str = mes_full.split("/")
            mes_num = MESES_PTBR.index(mes_nome) + 1
            ano     = int(ano_str)
            n_dias  = calendar.monthrange(ano, mes_num)[1]
        except Exception:
            mes_num = 1; ano = datetime.now().year; n_dias = 31

        self._ano = ano; self._mes_num = mes_num; self._n_dias = n_dias

        # Garante planilha inicializada
        lojas = self._perfil.get("lojas") or []
        planilha_dict = {e.get("loja"): e for e in (self._perfil.get("planilha") or [])}
        for ld in lojas:
            nome = ld.get("loja","")
            if nome not in planilha_dict:
                entry = {"loja": nome, "cnpj": ld.get("cnpj",""), "dias": {}, "meta": {}}
                self._perfil.setdefault("planilha",[]).append(entry)
                planilha_dict[nome] = entry
            # pré-preenche domingos
            entry = planilha_dict[nome]
            for d in range(1, n_dias+1):
                if calendar.weekday(ano, mes_num, d) == 6:
                    if not loja_abre_domingo(nome, date(ano, mes_num, d)):
                        entry["dias"].setdefault(str(d), "Domingo")

        # Splitter: grade (esquerda) + painel direito (resumo + observações)
        splitter = QSplitter(Qt.Orientation.Horizontal)

        # ── GRADE ────────────────────────────────────────────────────────────
        grade_scroll = QScrollArea(); grade_scroll.setWidgetResizable(True)
        grade_scroll.setStyleSheet("border:none;background:transparent;")
        grade_w = QWidget(); grade_w.setStyleSheet("background:transparent;")
        grade_lay = QVBoxLayout(grade_w); grade_lay.setContentsMargins(0,0,0,0); grade_lay.setSpacing(0)

        # Header da grade (dias)
        hdr_lay = QHBoxLayout(); hdr_lay.setSpacing(1)
        for txt, w in [("LOJA",90),("CNPJ",60)]:
            lbl = QLabel(txt); lbl.setFixedWidth(w); lbl.setFixedHeight(24)
            lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
            lbl.setStyleSheet(f"background:{C['BG']};color:{C['CIANO']};font-size:7.5pt;font-weight:700;border:1px solid {C['BORDA']};border-radius:0px;")
            hdr_lay.addWidget(lbl)
        for d in range(1, n_dias+1):
            wd = calendar.weekday(ano, mes_num, d)
            cor_hdr = "#1a0a0a" if wd == 6 else C["BG"]
            lbl = QLabel(str(d)); lbl.setFixedSize(38,24)
            lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
            lbl.setStyleSheet(f"background:{cor_hdr};color:{C['TEXTO_SEC']};font-size:7.5pt;font-weight:700;border:1px solid {C['BORDA']};border-radius:0px;")
            hdr_lay.addWidget(lbl)
        hdr_lay.addStretch()
        grade_lay.addLayout(hdr_lay)

        # Linhas de lojas
        for ld in lojas:
            nome  = ld.get("loja","")
            cnpj  = ld.get("cnpj","")[-4:] if ld.get("cnpj") else ""
            entry = planilha_dict.get(nome, {"dias":{},"meta":{}})
            v     = (entry.get("vigencia") or ld.get("vigencia") or {})
            try:
                ini_v = max(1, int(v.get("ini", 1)))
                fim_v = min(n_dias, int(v.get("fim", n_dias)))
            except (TypeError, ValueError):
                ini_v, fim_v = 1, n_dias
            if self._teste:   # no teste, as lojas só contam no período de teste
                ini_v, fim_v = faixa_do_teste(ano, mes_num, n_dias) or (n_dias + 1, n_dias)
            self._faixas[normalizar_loja_valor(nome)] = (ini_v, fim_v)

            row_lay = QHBoxLayout(); row_lay.setSpacing(1)

            lbl_nome = QLabel(str(nome)); lbl_nome.setFixedWidth(90); lbl_nome.setFixedHeight(26)
            lbl_nome.setAlignment(Qt.AlignmentFlag.AlignCenter)
            lbl_nome.setStyleSheet(f"background:{C['SURFACE']};color:{C['TEXTO']};font-size:8pt;border:1px solid {C['BORDA']};border-radius:0px;")
            row_lay.addWidget(lbl_nome)

            lbl_cnpj = QLabel(cnpj); lbl_cnpj.setFixedWidth(60); lbl_cnpj.setFixedHeight(26)
            lbl_cnpj.setAlignment(Qt.AlignmentFlag.AlignCenter)
            lbl_cnpj.setStyleSheet(f"background:{C['SURFACE']};color:{C['TEXTO_SEC']};font-size:7.5pt;border:1px solid {C['BORDA']};border-radius:0px;")
            row_lay.addWidget(lbl_cnpj)

            for d in range(1, n_dias+1):
                dia_str = str(d)
                status  = entry["dias"].get(dia_str,"")
                dentro  = ini_v <= d <= fim_v
                cel = CelulaStatus(nome, dia_str, status, dentro, faixa=(ini_v, fim_v))
                cel.status_alterado.connect(self._on_status_alterado)
                self._celulas[(nome, dia_str)] = cel
                row_lay.addWidget(cel)

            row_lay.addStretch()
            grade_lay.addLayout(row_lay)

        grade_lay.addStretch()
        grade_scroll.setWidget(grade_w)
        splitter.addWidget(grade_scroll)

        # ── PAINEL DIREITO ────────────────────────────────────────────────────
        right = QWidget(); right.setFixedWidth(380)
        rl = QVBoxLayout(right); rl.setContentsMargins(8,0,0,0); rl.setSpacing(8)

        # Resumo — tabs Totais / Por Loja
        from PyQt6.QtWidgets import QTabWidget
        rl.addWidget(_titulo("RESUMO"))
        self._tabs_resumo = QTabWidget()
        self._tabs_resumo.setDocumentMode(True)
        self._tabs_resumo.setStyleSheet(f"""
            QTabBar::tab {{ padding:5px 14px; font-size:8.5pt; }}
            QTabBar::tab:selected {{ color:{C['ACENTO']}; font-weight:700; }}
        """)

        # Tab 1 — Totais por status
        tab_totais = QWidget()
        tl = QVBoxLayout(tab_totais); tl.setContentsMargins(0,4,0,0); tl.setSpacing(0)
        self._tbl_resumo = QTableWidget(0, 2)
        self._tbl_resumo.setHorizontalHeaderLabels(["Status","Qtd"])
        self._tbl_resumo.verticalHeader().setVisible(False)
        self._tbl_resumo.horizontalHeader().setStretchLastSection(True)
        self._tbl_resumo.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self._tbl_resumo.setMaximumHeight(220)
        self._tbl_resumo.setStyleSheet("font-size:9pt;")
        tl.addWidget(self._tbl_resumo)
        self._tabs_resumo.addTab(tab_totais, "Totais")

        # Tab 2 — Por loja
        tab_lojas = QWidget()
        ll = QVBoxLayout(tab_lojas); ll.setContentsMargins(0,4,0,0); ll.setSpacing(0)
        self._tbl_lojas = QTableWidget(0, 4)
        self._tbl_lojas.setHorizontalHeaderLabels(["Loja","Finalizados","Pendentes","Atrasos"])
        self._tbl_lojas.verticalHeader().setVisible(False)
        self._tbl_lojas.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        self._tbl_lojas.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self._tbl_lojas.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self._tbl_lojas.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        self._tbl_lojas.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self._tbl_lojas.setAlternatingRowColors(True)
        self._tbl_lojas.setMaximumHeight(220)
        self._tbl_lojas.setStyleSheet("font-size:9pt;")
        ll.addWidget(self._tbl_lojas)
        self._tabs_resumo.addTab(tab_lojas, "Por Loja")

        rl.addWidget(self._tabs_resumo)
        self._atualizar_resumo()

        rl.addWidget(_sep())

        # Observações
        rl.addWidget(_titulo("OBSERVAÇÕES"))

        # Seletor de loja + input
        lojas_nomes = [l.get("loja","") for l in lojas]
        self._cb_obs_loja = QComboBox(); self._cb_obs_loja.addItems(lojas_nomes)
        rl.addWidget(self._cb_obs_loja)

        self._e_obs = QTextEdit(); self._e_obs.setMaximumHeight(70)
        self._e_obs.setPlaceholderText("Digite a observação...")
        rl.addWidget(self._e_obs)

        btn_add_obs = _btn("Adicionar Observação", cor=C["ACENTO"])
        btn_add_obs.clicked.connect(self._add_observacao)
        rl.addWidget(btn_add_obs)

        # Lista de observações existentes
        self._lista_obs = QListWidget()
        self._lista_obs.setStyleSheet(f"background:{C['SURFACE2']};border:1px solid {C['BORDA']};border-radius:5px;font-size:8.5pt;")
        rl.addWidget(self._lista_obs, 1)
        self._refresh_obs()

        splitter.addWidget(right)
        splitter.setSizes([900, 380])
        status_lay.addWidget(splitter, 1)

        # Botões de ação
        btn_row = QHBoxLayout()
        btn_salvar = _btn("💾 Salvar", cor=C["POSITIVO"])
        btn_salvar.clicked.connect(self._salvar)
        btn_row.addWidget(btn_salvar)

        btn_row.addStretch()
        status_lay.addLayout(btn_row)

        if self._teste:   # perfil de teste: só a relação web × Prisma, sem o controle de entrega do auditor
            self._abas.setTabText(1, "Fechamento das lojas (ambiente de teste)")
            self._abas.setCurrentWidget(self._aba_fechamento)   # faixas já prontas: monta a grade web
            self._abas.setTabVisible(0, False)

    # ── Slots ────────────────────────────────────────────────────────────────

    def _abrir_aba_fechamento(self, indice):
        """A grade do fechamento só é montada (e a web consultada) quando a aba é aberta."""
        if self._abas.widget(indice) is not self._aba_fechamento or getattr(self, "_grade_fech", None):
            return
        from ui.fechamento_web import GradeFechamento
        self._grade_fech = GradeFechamento(self._perfil, self._usuario, self._faixas, self)
        self._aba_fechamento.layout().addWidget(self._grade_fech)

    def mostrar_dia_fechamento(self, fechamento_id):
        """Vai para a aba Fechamento já com o dia aberto (no lugar do calendário)."""
        self._abas.setCurrentWidget(self._aba_fechamento)      # monta a grade, se ainda não montou
        self._grade_fech.abrir_dia(fechamento_id)

    def _on_status_alterado(self, loja_nome, dia_str, novo_status):
        """Atualiza o dict do perfil em memória."""
        planilha = self._perfil.get("planilha") or []
        for entry in planilha:
            if entry.get("loja") == loja_nome:
                entry.setdefault("dias",{})[dia_str] = novo_status
                # Log de meta
                entry.setdefault("meta",{}).setdefault(dia_str,{"logs":[]})["logs"].append({
                    "status": novo_status,
                    "data_hora": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "origem": "manual",
                })
                break
        self._atualizar_resumo()

    def _atualizar_resumo(self):
        planilha = self._perfil.get("planilha") or []

        # ── Tab Totais ────────────────────────────────────────────────────────
        contadores: dict[str,int] = {s:0 for s in STATUS_OPCOES}
        for entry in planilha:
            for v in (entry.get("dias") or {}).values():
                if v in contadores: contadores[v] += 1

        self._tbl_resumo.setRowCount(0)
        for status in STATUS_OPCOES:
            qtd = contadores.get(status, 0)
            if qtd == 0: continue
            r = self._tbl_resumo.rowCount(); self._tbl_resumo.insertRow(r)
            item_s = QTableWidgetItem(status)
            cor = CORES_STATUS.get(status, C["SURFACE2"])
            item_s.setBackground(QColor(cor)); item_s.setForeground(QColor("#ffffff"))
            item_q = QTableWidgetItem(str(qtd))
            item_q.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self._tbl_resumo.setItem(r,0,item_s)
            self._tbl_resumo.setItem(r,1,item_q)

        total = sum(contadores.values())
        r = self._tbl_resumo.rowCount(); self._tbl_resumo.insertRow(r)
        it = QTableWidgetItem("TOTAL")
        it.setForeground(QColor(C["CIANO"])); it.setBackground(QColor(C["SURFACE2"]))
        f = it.font(); f.setBold(True); it.setFont(f)
        itq = QTableWidgetItem(str(total))
        itq.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
        f2 = itq.font(); f2.setBold(True); itq.setFont(f2)
        self._tbl_resumo.setItem(r,0,it); self._tbl_resumo.setItem(r,1,itq)

        # Total de lojas do perfil
        n_lojas = len(self._perfil.get("lojas") or []) or len(planilha)
        r = self._tbl_resumo.rowCount(); self._tbl_resumo.insertRow(r)
        itl = QTableWidgetItem("LOJAS")
        itl.setForeground(QColor(C["CIANO"])); itl.setBackground(QColor(C["SURFACE2"]))
        f3 = itl.font(); f3.setBold(True); itl.setFont(f3)
        itlq = QTableWidgetItem(str(n_lojas))
        itlq.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
        f4 = itlq.font(); f4.setBold(True); itlq.setFont(f4)
        self._tbl_resumo.setItem(r,0,itl); self._tbl_resumo.setItem(r,1,itlq)

        # ── Tab Por Loja ──────────────────────────────────────────────────────
        from datetime import date as _date
        hoje = _date.today()

        self._tbl_lojas.setRowCount(0)
        for entry in sorted(planilha, key=lambda e: str(e.get("loja",""))):
            nome  = str(entry.get("loja",""))
            dias  = entry.get("dias") or {}
            n_fim = sum(1 for v in dias.values() if v == "Finalizado")
            n_dom = sum(1 for v in dias.values() if v == "Domingo")
            # Pendentes = sem status OU status não-finalizado e não-domingo
            n_pend = sum(1 for v in dias.values()
                         if v not in ("Finalizado","Domingo","") and v)
            # Atrasos = dias sem status cujo prazo já passou
            n_atr = 0
            for d_str, v in dias.items():
                if v in ("Finalizado","Domingo") or not v:
                    if not v:  # sem status
                        try:
                            dia_int = int(d_str)
                            data_dia = _date(self._ano, self._mes_num, dia_int)
                            if data_dia < hoje:
                                n_atr += 1
                        except Exception: pass

            r = self._tbl_lojas.rowCount(); self._tbl_lojas.insertRow(r)

            item_nome = QTableWidgetItem(nome)
            item_fim  = QTableWidgetItem(str(n_fim))
            item_pend = QTableWidgetItem(str(n_pend))
            item_atr  = QTableWidgetItem(str(n_atr))

            item_fim.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            item_pend.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            item_atr.setTextAlignment(Qt.AlignmentFlag.AlignCenter)

            if n_atr > 0:
                item_atr.setForeground(QColor(C["NEGATIVO"]))
                f = item_atr.font(); f.setBold(True); item_atr.setFont(f)
            if n_pend > 0:
                item_pend.setForeground(QColor(C["ALERTA"]))
            item_fim.setForeground(QColor(C["POSITIVO"]))

            self._tbl_lojas.setItem(r,0,item_nome)
            self._tbl_lojas.setItem(r,1,item_fim)
            self._tbl_lojas.setItem(r,2,item_pend)
            self._tbl_lojas.setItem(r,3,item_atr)

    def _add_observacao(self):
        loja = self._cb_obs_loja.currentText().strip()
        texto = self._e_obs.toPlainText().strip()
        if not texto: return
        obs = {
            "loja":     loja,
            "texto":    texto,
            "data":     datetime.now().strftime("%d/%m/%Y %H:%M"),
            "usuario":  self._usuario.get("username",""),
        }
        self._perfil.setdefault("observacoes",[]).append(obs)
        self._e_obs.clear()
        self._refresh_obs()

    def _refresh_obs(self):
        self._lista_obs.clear()
        for obs in reversed(self._perfil.get("observacoes") or []):
            txt = f"[{obs.get('data','')}] {obs.get('loja','')} — {obs.get('texto','')}"
            item = QListWidgetItem()
            self._lista_obs.addItem(item)

            w = QWidget(); w.setStyleSheet("background:transparent;border:none;")
            hl = QHBoxLayout(w); hl.setContentsMargins(4,2,4,2); hl.setSpacing(4)
            lbl = QLabel(txt); lbl.setWordWrap(True)
            lbl.setStyleSheet(f"color:{C['TEXTO']};font-size:8.5pt;background:transparent;border:none;")
            hl.addWidget(lbl, 1)
            for simb, tip, cor, fn in [("✏", "Editar observação", C["AZUL"], lambda _=False, o=obs: self._editar_obs(o)),
                                       ("✕", "Excluir observação", C["NEGATIVO"], lambda _=False, o=obs: self._excluir_obs(o))]:
                b = QToolButton(); b.setText(simb); b.setToolTip(tip); b.setFixedSize(24, 24)
                b.setCursor(Qt.CursorShape.PointingHandCursor)
                b.setStyleSheet(f"QToolButton{{color:{cor};background:transparent;border:none;font-size:11pt;font-weight:700;}}"
                                f"QToolButton:hover{{background:{C['SURFACE2']};border-radius:4px;}}")
                b.clicked.connect(fn); hl.addWidget(b, 0, Qt.AlignmentFlag.AlignTop)
            # painel direito tem 380 px fixos: reserva espaço dos 2 botões e calcula a altura do texto quebrado
            largura_txt = 380 - 16 - 24 - 2 * 24 - 24
            altura = max(30, lbl.heightForWidth(largura_txt) + 10)
            item.setSizeHint(QSize(0, altura))
            self._lista_obs.setItemWidget(item, w)

    def _editar_obs(self, obs):
        txt, ok = QInputDialog.getMultiLineText(self, "Editar observação", "Observação:", obs.get("texto", ""))
        txt = txt.strip()
        if ok and txt and txt != obs.get("texto"):
            obs["texto"] = txt
            obs["editado_por"] = self._usuario.get("username", "")
            obs["editado_em"] = datetime.now().strftime("%d/%m/%Y %H:%M")
            self._refresh_obs()

    def _excluir_obs(self, obs):
        if QMessageBox.question(self, "Excluir", "Excluir esta observação?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No) == QMessageBox.StandardButton.Yes:
            self._perfil["observacoes"] = [o for o in (self._perfil.get("observacoes") or []) if o is not obs]
            self._refresh_obs()

    def _salvar(self):
        try:
            salvar_perfis([self._perfil], self._usuario)   # só este perfil — não regrava os dos outros
            QMessageBox.information(self,"Sucesso","Planilha salva com sucesso!")
            self.salvo.emit()
        except Exception as e:
            log.exception("Erro em %s", __name__)
            QMessageBox.critical(self,"Erro",str(e))

# ─────────────────────────────────────────────────────────────────────────────
# DIALOG PERFIL
# ─────────────────────────────────────────────────────────────────────────────

class DialogPerfil(QDialog):
    def __init__(self, lojas, usuario, perfil=None, lojas_sugeridas=None, parent=None):
        super().__init__(parent)
        self._lojas=lojas; self._usuario=usuario; self._perfil=dict(perfil or {})
        self.setWindowTitle("Editar Perfil" if perfil else "Criar Perfil")
        self.setMinimumSize(540,460); self.setModal(True)
        lay=QVBoxLayout(self); lay.setContentsMargins(20,16,20,16); lay.setSpacing(10)
        form=QFormLayout(); form.setSpacing(8)
        self._e_nome=QLineEdit(self._perfil.get("nome",""))
        now=datetime.now(); mes_full=self._perfil.get("mes","")
        self._cb_mes=QComboBox(); self._cb_mes.addItems(MESES_PTBR)
        self._cb_mes.setCurrentText(mes_full.split("/")[0] if "/" in mes_full else MESES_PTBR[now.month-1])
        self._e_ano=QLineEdit(mes_full.split("/")[1] if "/" in mes_full else str(now.year)); self._e_ano.setFixedWidth(70)
        mr=QHBoxLayout(); mr.addWidget(self._cb_mes); mr.addWidget(QLabel("Ano:")); mr.addWidget(self._e_ano)
        form.addRow("Nome:",self._e_nome); form.addRow("Mês:",mr); lay.addLayout(form)
        lay.addWidget(QLabel("Lojas do perfil:"))
        self._lista=QListWidget(); self._lista.setSelectionMode(QListWidget.SelectionMode.MultiSelection)
        # perfil novo: pré-seleciona as lojas do último perfil do usuário
        selecionadas={l.get("loja") for l in (self._perfil.get("lojas") or lojas_sugeridas or [])}
        for reg,lst in agrupar_por_regional(lojas):
            hdr=QListWidgetItem(f"── {reg} ──"); hdr.setFlags(Qt.ItemFlag.NoItemFlags)
            hdr.setForeground(QColor(C["ACENTO"])); self._lista.addItem(hdr)
            for loja in lst:
                nome=loja.get("loja",""); item=QListWidgetItem(nome)
                self._lista.addItem(item)
                if nome in selecionadas: item.setSelected(True)   # só vale depois de estar na lista
        lay.addWidget(self._lista)
        br=QHBoxLayout(); b_ok=_btn("Salvar"); b_can=_btn("Cancelar",True)
        b_ok.clicked.connect(self._salvar); b_can.clicked.connect(self.reject)
        br.addWidget(b_ok); br.addWidget(b_can); lay.addLayout(br)
    def _salvar(self):
        nome=self._e_nome.text().strip(); mes=self._cb_mes.currentText(); ano=self._e_ano.text().strip()
        if not nome: QMessageBox.warning(self,"Aviso","Informe o nome."); return
        if not ano.isdigit(): QMessageBox.warning(self,"Aviso","Ano inválido."); return
        lojas_sel=[]
        for item in self._lista.selectedItems():
            t=item.text()
            if t.startswith("──"): continue
            info=next((l for l in self._lojas if l.get("loja")==t),None)
            lojas_sel.append({"loja":t,"cnpj":(info or {}).get("cnpj",""),"regional":(info or {}).get("regional","")})
        self._perfil.update({"nome":nome,"mes":f"{mes}/{ano}","lojas":lojas_sel,
            "usuario_dono":self._perfil.get("usuario_dono") or self._usuario.get("username","")})
        for k in ("planilha","observacoes","vouchers","avaliacoes"): self._perfil.setdefault(k,[])
        self.accept()
    def get_perfil(self): return self._perfil


# ─────────────────────────────────────────────────────────────────────────────
# PAINEL DE PERFIS
# ─────────────────────────────────────────────────────────────────────────────

class PainelPerfis(QWidget):
    abrir_planilha = pyqtSignal(dict)
    voltar         = pyqtSignal()
    atualizar      = pyqtSignal()

    def __init__(self, perfis, lojas, usuario, parent=None):
        super().__init__(parent); self._perfis=perfis; self._lojas=lojas; self._usuario=usuario; self._build()

    def _build(self):
        root=QVBoxLayout(self); root.setContentsMargins(12,12,12,12); root.setSpacing(8)
        hdr=QHBoxLayout(); hdr.addWidget(_titulo("Painel de Perfis"))
        bv=_btn("← Voltar",largura=90); bv.setObjectName("btn_secundario"); bv.clicked.connect(self.voltar)
        hdr.addStretch(); hdr.addWidget(bv); root.addLayout(hdr); root.addWidget(_sep())
        scroll=QScrollArea(); scroll.setWidgetResizable(True); scroll.setStyleSheet("border:none;background:transparent;")
        inner=QWidget(); inner.setStyleSheet("background:transparent;")
        il=QVBoxLayout(inner); il.setSpacing(6); il.setContentsMargins(0,0,0,0)
        role=self._usuario.get("role",""); username=self._usuario.get("username","")
        filtrados=self._perfis if role=="admin" else [p for p in self._perfis if p.get("usuario_dono","")==username]
        if not filtrados:
            lbl=QLabel("Nenhum perfil encontrado."); lbl.setStyleSheet(f"color:{C['TEXTO_SEC']};background:transparent;border:none;")
            il.addWidget(lbl)
        else:
            for p in filtrados:
                rw=QWidget(); rw.setStyleSheet(f"background:{C['SURFACE']};border:1px solid {C['BORDA']};border-radius:5px;")
                rl=QHBoxLayout(rw); rl.setContentsMargins(10,6,10,6); rl.setSpacing(8)
                rotulo=f"{p.get('nome','Sem Nome')}  ({p.get('mes','')})"
                if eh_perfil_teste(p): rotulo+="  ·  ambiente de teste (fora das contas)"
                ba=QPushButton(rotulo); ba.setFlat(True)
                ba.setStyleSheet(f"color:{C['TEXTO']};font-size:10pt;text-align:left;background:transparent;border:none;")
                ba.clicked.connect(lambda _,pf=p: self.abrir_planilha.emit(pf)); rl.addWidget(ba,1)
                dono=p.get("usuario_dono",""); pode=(role=="admin") or (dono==username)
                for txt,fn,cor in [("Editar",lambda _,pf=p:self._editar(pf),C["AZUL"]),
                                   ("Excluir",lambda _,pf=p:self._excluir(pf),C["NEGATIVO"])]:
                    b=QPushButton(txt); b.setFixedSize(70,30); b.setEnabled(pode); b.setCursor(Qt.CursorShape.PointingHandCursor)
                    b.setStyleSheet(f"background:{cor if pode else C['BORDA']};color:#fff;border:none;border-radius:4px;font-size:9pt;")
                    b.clicked.connect(fn); rl.addWidget(b)
                il.addWidget(rw)
        il.addStretch(); scroll.setWidget(inner); root.addWidget(scroll)
        br=QHBoxLayout(); bc=_btn("Criar Perfil"); bc.clicked.connect(self._criar); br.addWidget(bc)
        if pode_trocar_auditor(self._usuario):
            bq=_btn("⇄ Trocar auditor da loja", cor=C["POSITIVO"]); bq.clicked.connect(self._troca_auditor); br.addWidget(bq)
        if role=="admin":
            bl=_btn("🗑 Limpar TODOS",True); bl.clicked.connect(self._limpar); br.addWidget(bl)
        br.addStretch(); root.addLayout(br)

    def _ultimo_perfil(self):
        """Perfil mais recente (por mês/ano) do usuário logado, ou None."""
        username=self._usuario.get("username","")
        meus=[p for p in self._perfis if p.get("usuario_dono","")==username and "/" in p.get("mes","")]
        def chave(p):
            nome,_,ano=p["mes"].partition("/")
            try: return (int(ano), MESES_PTBR.index(nome)+1)
            except ValueError: return (0,0)
        return max(meus,key=chave,default=None)   # empate: o primeiro (mais novo, lista vem por created_at desc)
    def _criar(self):
        ultimo=self._ultimo_perfil()
        # sugere só as lojas que continuam com o auditor (quem passou a loja adiante não a recebe de volta)
        dlg=DialogPerfil(self._lojas,self._usuario,lojas_sugeridas=lojas_que_continuam(ultimo) if ultimo else None,parent=self)
        if dlg.exec()==QDialog.DialogCode.Accepted:
            novo=dlg.get_perfil(); self._perfis.append(novo); salvar_perfis([novo],self._usuario); self.atualizar.emit()
    def _editar(self,perfil):
        dlg=DialogPerfil(self._lojas,self._usuario,perfil=copy.deepcopy(perfil),parent=self)
        if dlg.exec()==QDialog.DialogCode.Accepted:
            antigo=dict(perfil); perfil.update(dlg.get_perfil())
            try:
                # nome/mês mudou → a chave no banco mudou; apaga a linha antiga para não duplicar
                if (antigo.get("nome"),antigo.get("mes"))!=(perfil.get("nome"),perfil.get("mes")):
                    excluir_perfil(antigo,self._usuario)
                salvar_perfis([perfil],self._usuario)
            except Exception as e:
                log.exception("Erro em %s", __name__)
                QMessageBox.critical(self,"Erro",str(e))
            self.atualizar.emit()
    def _excluir(self,perfil):
        if QMessageBox.question(self,"Excluir",f"Excluir '{perfil.get('nome','')}'?",
            QMessageBox.StandardButton.Yes|QMessageBox.StandardButton.No)==QMessageBox.StandardButton.Yes:
            try: excluir_perfil(perfil,self._usuario)
            except Exception as e:
                log.exception("Erro em %s", __name__)
                QMessageBox.critical(self,"Erro",str(e)); return
            self._perfis[:]=[p for p in self._perfis if p is not perfil]
            self.atualizar.emit()
    def _troca_auditor(self):
        if not pode_trocar_auditor(self._usuario):
            QMessageBox.warning(self,"Acesso negado","Somente administradores, gestores e Evandro."); return
        from ui.troca_auditor import DialogTrocaAuditor
        if DialogTrocaAuditor(self._usuario, parent=self).exec()==QDialog.DialogCode.Accepted:
            self.atualizar.emit()      # recarrega do banco: a troca mexe em perfis de outros auditores
    def _limpar(self):
        if QMessageBox.question(self,"Limpar","Apagar TODOS os perfis?",
            QMessageBox.StandardButton.Yes|QMessageBox.StandardButton.No)==QMessageBox.StandardButton.Yes:
            try: limpar_todos_os_perfis(); self._perfis.clear(); self.atualizar.emit()
            except Exception as e:
                log.exception("Erro em %s", __name__)
                QMessageBox.critical(self,"Erro",str(e))


# ─────────────────────────────────────────────────────────────────────────────
# WIDGET RAIZ
# ─────────────────────────────────────────────────────────────────────────────

class ControleLojaWidget(QWidget):
    voltar = pyqtSignal()

    def __init__(self, usuario, parent=None):
        super().__init__(parent); self._usuario=usuario
        self._lojas=[]; self._perfis=[]; self._vales={}
        lay=QVBoxLayout(self); lay.setContentsMargins(0,0,0,0)
        self._stack=QStackedWidget(); lay.addWidget(self._stack)
        self._tela_painel=QWidget(); self._stack.addWidget(self._tela_painel)   # 0 — abre direto no painel de perfis
        self._tela_plan=QWidget();   self._stack.addWidget(self._tela_plan)     # 1
        self._stack.setCurrentIndex(0)
        self._carregar()

    def _carregar(self):
        self._worker=CarregarDadosWorker(self._usuario)
        self._worker.concluido.connect(self._on_dados)
        self._worker.erro.connect(lambda m: QMessageBox.critical(self,"Erro",m))
        self._worker.start()

    def _on_dados(self,lojas,perfis,vales):
        self._lojas=lojas; self._perfis=perfis; self._vales=vales; self._rebuild()
        pendente, self._dia_pendente = getattr(self, "_dia_pendente", None), None
        if pendente:
            self.abrir_dia_fechamento(*pendente)

    def abrir_dia_fechamento(self, loja, data_iso, fechamento_id):
        """Vindo das novidades: abre o perfil do mês que responde pela loja no dia, aba Fechamento, no dia."""
        if not self._perfis and self._worker.isRunning():
            self._dia_pendente = (loja, data_iso, fechamento_id)   # perfis ainda carregando
            return
        perfil = self._perfil_do_dia(str(loja), data_iso)
        if perfil is None:
            mes = f"{MESES_PTBR[int(data_iso[5:7]) - 1]}/{data_iso[:4]}"
            QMessageBox.information(self, "Fechamento",
                                    f"A loja {loja} não está em nenhum perfil seu de {mes} (no dia {data_iso[8:10]}).")
            return
        self._abrir_plan(perfil)
        self._tela_plan.mostrar_dia_fechamento(fechamento_id)

    def _perfil_do_dia(self, loja, data_iso):
        mes = f"{MESES_PTBR[int(data_iso[5:7]) - 1]}/{data_iso[:4]}"
        dia = int(data_iso[8:10])
        username = self._usuario.get("username", "")
        candidatos = []
        for p in self._perfis:
            if p.get("mes") != mes:
                continue
            if not any(normalizar_loja_valor(l.get("loja", "")) == loja for l in p.get("lojas") or []):
                continue
            ent = next((e for e in p.get("planilha") or [] if normalizar_loja_valor(e.get("loja", "")) == loja), {})
            v = ent.get("vigencia") or {}
            try:
                if not int(v.get("ini", 1)) <= dia <= int(v.get("fim", 31)):
                    continue
            except (TypeError, ValueError):
                pass
            candidatos.append(p)
        candidatos.sort(key=lambda p: p.get("usuario_dono", "") != username)   # os meus primeiro
        return candidatos[0] if candidatos else None

    def _rebuild(self):
        novo=PainelPerfis(self._perfis,self._lojas,self._usuario,self)
        novo.abrir_planilha.connect(self._abrir_plan)
        novo.voltar.connect(self.voltar)
        novo.atualizar.connect(self._carregar)
        na_planilha = self._stack.currentWidget() is self._tela_plan   # não tira o usuário da planilha aberta
        self._stack.removeWidget(self._tela_painel); self._tela_painel.deleteLater()
        self._tela_painel=novo; self._stack.insertWidget(0,self._tela_painel)
        self._stack.setCurrentWidget(self._tela_plan if na_planilha else self._tela_painel)

    def _abrir_plan(self,perfil):
        nova=PlanilhaPerfil(perfil,self._lojas,self._usuario,self._perfis,self)
        nova.voltar.connect(lambda:self._stack.setCurrentIndex(0))
        nova.salvo.connect(self._carregar)
        self._stack.removeWidget(self._tela_plan); self._tela_plan.deleteLater()
        self._tela_plan=nova; self._stack.insertWidget(1,self._tela_plan)
        self._stack.setCurrentIndex(1)