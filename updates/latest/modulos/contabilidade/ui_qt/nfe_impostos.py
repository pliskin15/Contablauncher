"""
ui_qt/nfe_impostos.py — Consulta NF-e – Impostos (vinda do ZMP-Consultas), no padrão das telas do Prisma.

Regras: fiscal/nfe_impostos.py (leitura da nota, TIPI, códigos de vencimento, CD, frete),
fiscal/xml_banco.py (banco compartilhado de XML) e fiscal/tabelas_fiscais.py (tabelas do admin).

Fluxo: abre o XML do disco ou busca pela chave (banco compartilhado e, se não estiver lá, SEFAZ com os
certificados da Consulta CT-e). Toda nota autorizada aberta aqui vai para o banco, e o frete sai dos
CT-es do banco que transportam a nota.
"""
from __future__ import annotations

from pathlib import Path

from PyQt6.QtCore import Qt, pyqtSignal
from PyQt6.QtWidgets import (
    QComboBox, QDialog, QFileDialog, QFrame, QGridLayout, QHBoxLayout, QInputDialog, QLabel, QLineEdit, QMessageBox,
    QPushButton, QScrollArea, QVBoxLayout, QWidget,
)

from compartilhado.conciliacao.tela_comum import _ajustar_colunas, _btn, _cell, _label_secao, _tabela
from fiscal import calculo_st
from fiscal import nfe_impostos as nfe
from fiscal import tabelas_fiscais, xml_banco
from ui_qt.comum import DIREITA, Indicador, Tarefa, abrir_no_windows, cabecalho, rotulo, texto_mudo

CENTRO = Qt.AlignmentFlag.AlignCenter
NEUTRO = "ignorado"          # o StatusRowDelegate pinta de "pendente" (vermelho) a célula sem status


def _v(v: float) -> str:
    return nfe.brl(v) if v else "—"


def _usuario() -> dict:
    try:
        from core import auth
        return auth.usuario_publico()
    except Exception:                                # noqa: BLE001
        return {}


class _Card(QFrame):
    def __init__(self, titulo: str, parent=None):
        super().__init__(parent)
        self.setObjectName("card")
        self.lay = QVBoxLayout(self)
        self.lay.setContentsMargins(16, 12, 16, 12)
        self.lay.setSpacing(8)
        self.titulo = _label_secao(titulo)
        self.lay.addWidget(self.titulo)


class TelaNfeImpostos(QWidget):
    voltar = pyqtSignal()
    _status = pyqtSignal(str)

    def __init__(self, cliente=None, usuario: dict | None = None, parent=None):
        super().__init__(parent)
        self._cliente = cliente                      # Supabase (testes passam um falso)
        self.usuario = usuario if usuario is not None else _usuario()
        self.tabelas: dict = {}
        self.nfe: dict | None = None
        self.ctes: list[dict] = []
        self.frete: str | None = None
        self.cte_frete: dict | None = None
        self.xml: bytes | None = None                # XML da nota mostrada (para o DANFE)
        self.st_uf = "AM"                            # ICMS ST: estado e MVA escolhidos (ficam entre as notas)
        self.st_mva = calculo_st.MVA_PADRAO
        self._tarefas: list[Tarefa] = []
        self._status.connect(lambda m: self.lbl_status.setText(m))
        self._montar()
        self.carregar_tabelas()

    @property
    def admin(self) -> bool:
        return self.usuario.get("role") == "admin"

    @property
    def tipi(self):
        return (self.tabelas.get("tipi") or {}).get("payload")

    @property
    def codigos(self):
        return (self.tabelas.get("codigos_vencimento") or {}).get("payload")

    @property
    def cds(self):
        return (self.tabelas.get("cds") or {}).get("payload")

    # ── tarefas em segundo plano ──
    def _rodar(self, fn, pronto, falhou=None) -> Tarefa:
        t = Tarefa(fn, self)
        t.pronto.connect(pronto)
        t.falhou.connect(falhou or (lambda m: self.lbl_status.setText(f"Erro: {m}")))
        t.finished.connect(lambda t=t: self._tarefas.remove(t) if t in self._tarefas else None)
        self._tarefas.append(t)
        t.start()
        return t

    # ── layout ──
    def _montar(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(10)
        raiz.addLayout(cabecalho("Consulta NF-e – Impostos",
                                 "Itens, ICMS, desonerado, TIPI, totais, duplicatas e o frete pelo CT-e", self.voltar.emit))

        busca = QHBoxLayout()
        self.chave = QLineEdit()
        self.chave.setPlaceholderText("Cole a chave de acesso da NF-e (44 dígitos) ou abra o XML")
        self.chave.setFixedHeight(38)
        self.chave.setClearButtonEnabled(True)
        f = self.chave.font()
        f.setFamily("Consolas")
        f.setPointSize(11)
        self.chave.setFont(f)
        self.chave.returnPressed.connect(self.buscar)
        busca.addWidget(self.chave, 1)
        for txt, fn, sec, larg in (("Buscar", self.buscar, False, 100), ("Abrir XML…", self.abrir_xml, True, 110),
                                   ("Importar XMLs…", self.importar_xmls, True, 130),
                                   ("Exportar Excel", self.exportar, True, 120), ("DANFE", self.abrir_danfe, True, 80),
                                   ("DACTE", self.abrir_dacte, True, 80)):
            b = _btn(txt, largura=larg)
            if sec:
                b.setObjectName("btn_secundario")
            b.clicked.connect(fn)
            busca.addWidget(b)
            if txt in ("Exportar Excel", "DANFE", "DACTE"):
                setattr(self, {"Exportar Excel": "btn_exportar", "DANFE": "btn_danfe", "DACTE": "btn_dacte"}[txt], b)
                b.setEnabled(False)
            if txt == "DANFE":
                b.setToolTip("DANFE da nota em PDF (gerado neste PC, a partir do XML)")
            if txt == "DACTE":
                b.setToolTip("DACTE do CT-e que define o frete desta nota, em PDF")
            if txt == "Importar XMLs…":
                b.setToolTip("Vários XMLs ou um ZIP de NF-e e CT-e para o banco compartilhado")
        if self.admin:
            bt = _btn("Tabelas…", largura=90)
            bt.setObjectName("btn_secundario")
            bt.setToolTip("TIPI, códigos de vencimento e CDs (para todos os usuários)")
            bt.clicked.connect(self.dialogo_tabelas)
            busca.addWidget(bt)
        raiz.addLayout(busca)

        linha = QHBoxLayout()
        self.lbl_status = texto_mudo()
        linha.addWidget(self.lbl_status, 1)
        self.lbl_tabelas = texto_mudo()
        linha.addWidget(self.lbl_tabelas)
        raiz.addLayout(linha)

        self.rolagem = QScrollArea()
        self.rolagem.setWidgetResizable(True)
        self.rolagem.setFrameShape(QFrame.Shape.NoFrame)
        self.conteudo = QWidget()
        self.lay = QVBoxLayout(self.conteudo)
        self.lay.setContentsMargins(0, 0, 0, 0)
        self.lay.setSpacing(10)
        self.rolagem.setWidget(self.conteudo)
        raiz.addWidget(self.rolagem, 1)
        self._mensagem("Cole a chave e clique em Buscar, ou abra o XML da NF-e.\n\n"
                       "As notas abertas aqui ficam no banco compartilhado de XML, junto com os CT-e "
                       "baixados pela Consulta CT-e.")

    def _limpar(self) -> None:
        while self.lay.count():
            it = self.lay.takeAt(0)
            if it.widget() is not None:
                it.widget().setParent(None)
            elif it.layout() is not None:
                QWidget().setLayout(it.layout())

    def _mensagem(self, texto: str, alerta: bool = False) -> None:
        self._limpar()
        lb = QLabel(texto)
        lb.setWordWrap(True)
        lb.setObjectName("valor_negativo" if alerta else "tela_sub")
        lb.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.lay.addWidget(lb)
        self.lay.addStretch(1)

    # ── tabelas do admin ──
    def carregar_tabelas(self) -> None:
        def ok(t):
            self.tabelas = t
            r = tabelas_fiscais.resumo(t)
            self.lbl_tabelas.setText(f"TIPI: {r['tipi']}  ·  Códigos: {r['codigos_vencimento']}")
            if self.nfe:
                self.mostrar(self.nfe)
        self._rodar(lambda: tabelas_fiscais.carregar(self._cliente), ok,
                    lambda m: self.lbl_tabelas.setText("Tabelas fiscais indisponíveis (rode tools/supabase_xml_fiscal.sql)"))

    def dialogo_tabelas(self) -> None:
        dlg = QDialog(self)
        dlg.setWindowTitle("Tabelas fiscais — Prisma")
        dlg.resize(620, 280)
        lay = QVBoxLayout(dlg)
        lay.setContentsMargins(24, 20, 24, 18)
        t = QLabel("Tabelas fiscais")
        t.setObjectName("tela_titulo")
        lay.addWidget(t)
        lay.addWidget(texto_mudo("Importadas aqui valem para todos os usuários. Planilha .xlsx, .xls ou .csv."))
        grade = QGridLayout()
        r = tabelas_fiscais.resumo(self.tabelas)
        for i, (tipo, nome, formato) in enumerate((
                ("tipi", "TIPI (alíquota de IPI)", "Planilha da Receita: NCM na coluna A, EX na B, alíquota na D"),
                ("codigos_vencimento", "Códigos de vencimento", "Coluna A = código, coluna B = dias (ex.: 30/60/90)"),
                ("cds", "CDs", "Coluna A = CD, coluna B = CNPJ"))):
            caixa = QVBoxLayout()
            caixa.addWidget(rotulo(nome))
            caixa.addWidget(texto_mudo(f"{r[tipo]}\n{formato}"))
            grade.addLayout(caixa, i, 0)
            b = _btn("Importar…", largura=110)
            b.clicked.connect(lambda _=False, tp=tipo: self._importar_tabela(tp, dlg))
            grade.addWidget(b, i, 1)
        lay.addLayout(grade)
        fechar = QPushButton("Fechar")
        fechar.setObjectName("btn_secundario")
        fechar.clicked.connect(dlg.accept)
        lay.addWidget(fechar, 0, Qt.AlignmentFlag.AlignRight)
        dlg.exec()

    def _importar_tabela(self, tipo: str, dlg: QDialog) -> None:
        caminho, _ = QFileDialog.getOpenFileName(self, "Planilha", "", "Planilha (*.xlsx *.xls *.csv)")
        if not caminho:
            return
        try:
            conteudo = tabelas_fiscais.importar(tipo, caminho, self.usuario.get("username", ""), self._cliente)
        except Exception as e:                       # noqa: BLE001
            QMessageBox.critical(dlg, "Tabelas fiscais", f"Não foi possível importar:\n{e}")
            return
        QMessageBox.information(dlg, "Tabelas fiscais", f"Tabela importada para todos: {len(conteudo)} linhas.")
        dlg.accept()
        self.carregar_tabelas()

    # ── abrir / buscar ──
    def abrir_xml(self) -> None:
        caminho, _ = QFileDialog.getOpenFileName(self, "XML da NF-e", "", "XML (*.xml);;Todos (*.*)")
        if caminho:
            self.abrir_arquivo(caminho)

    def abrir_arquivo(self, caminho: str) -> None:
        conteudo = Path(caminho).read_bytes()
        try:
            d = nfe.ler_nfe(conteudo)
        except nfe.NFeErro as e:
            self._mensagem(str(e), alerta=True)
            return
        self.chave.setText(d["chave"])
        self.xml = conteudo
        self.mostrar(d)
        self._guardar_no_banco(conteudo)

    def _guardar_no_banco(self, xml: bytes) -> None:
        """A nota aberta do disco vai para o banco (se for válida e autorizada)."""
        try:
            doc = xml_banco.ler_documento(xml)
        except xml_banco.DocumentoRecusado as e:
            self.lbl_status.setText(f"Não foi para o banco de XML: {e}.")
            return
        usuario = self.usuario.get("username", "")
        self._rodar(lambda: xml_banco.gravar([doc], usuario, self._cliente),
                    lambda r: self.lbl_status.setText("Nota salva no banco de XML." if r["salvos"]
                                                      else "Nota já estava no banco de XML."))

    def buscar(self) -> None:
        from cte import consulta
        try:
            chave, _ = consulta.analisar_chave(self.chave.text(), esperado="nfe")
        except ValueError as e:
            self._mensagem(str(e), alerta=True)
            return
        if chave[20:22] != "55":
            self._mensagem("Esta chave é de NFC-e (modelo 65). A consulta é para NF-e modelo 55.", alerta=True)
            return
        self._mensagem("Procurando no banco de XML…")

        def achou(xml):
            if xml is None:
                self._sem_no_banco(chave)
                return
            try:
                self.mostrar(nfe.ler_nfe(xml), xml)
            except nfe.NFeErro as e:
                self._mensagem(str(e), alerta=True)
        self._rodar(lambda: xml_banco.obter_xml(chave, self._cliente), achou,
                    lambda m: self._mensagem(f"Banco de XML indisponível: {m}", alerta=True))

    def _sem_no_banco(self, chave: str) -> None:
        self._limpar()
        lb = texto_mudo("Esta NF-e ainda não está no banco de XML.\n\nPosso buscá-la na SEFAZ com os "
                        "certificados cadastrados na Consulta CT-e (o XML completo só vem se uma empresa do "
                        "grupo for parte da nota). Ou abra o XML do disco.")
        self.lay.addWidget(lb)
        b = _btn("Buscar na SEFAZ", largura=160)
        b.clicked.connect(lambda: self.buscar_sefaz(chave))
        h = QHBoxLayout()
        h.addWidget(b)
        h.addStretch(1)
        self.lay.addLayout(h)
        self.lay.addStretch(1)

    def _senha(self, cert: dict) -> str | None:
        from cte import dados
        senha = dados.senha_salva(cert["cnpj"])
        erro = None
        while True:
            if not senha:
                msg = (f"{erro}\n\n" if erro else "") + f"Senha do certificado de {cert.get('nome', '')}:"
                senha, ok = QInputDialog.getText(self, "Senha do certificado", msg, QLineEdit.EchoMode.Password)
                if not ok or not senha:
                    return None
            try:
                dados.ler_certificado(cert["arquivo"], senha)
                return senha
            except dados.CertificadoErro as e:
                erro, senha = str(e), None

    def buscar_sefaz(self, chave: str) -> None:
        from cte import consulta, dados
        certs = [(c, s) for c in consulta.ativos(dados.carregar_config()["certificados"]) if (s := self._senha(c))]
        if not certs:
            self._mensagem("Nenhum certificado liberado. Cadastre os certificados na Consulta CT-e.", alerta=True)
            return
        self._mensagem("Consultando a SEFAZ…")
        cache = xml_banco.cache_padrao(self.usuario.get("username", ""))

        def rodar():
            dados.consultar_nfe(chave, certs, cache, progresso=self._status.emit)
            xml = cache.obter_nfe(chave)
            if hasattr(cache, "enviar_pendentes"):
                cache.enviar_pendentes()
            return xml

        def ok(xml):
            self.lbl_status.setText("NF-e baixada da SEFAZ e salva no banco de XML.")
            self.mostrar(nfe.ler_nfe(xml), xml)
        self._rodar(rodar, ok, lambda m: self._mensagem(m, alerta=True))

    # ── importar vários ──
    def importar_xmls(self) -> None:
        caminhos, _ = QFileDialog.getOpenFileNames(self, "XMLs de NF-e e CT-e", "", "XML ou ZIP (*.xml *.zip)")
        if not caminhos:
            return
        usuario = self.usuario.get("username", "")
        self.lbl_status.setText(f"Importando {len(caminhos)} arquivo(s)…")

        def ok(r):
            msg = f"{r['salvos']} XML salvo(s) no banco · {r['repetidos']} já existiam · {r['vinculos']} vínculo(s) CT-e × NF-e"
            self.lbl_status.setText(msg)
            if r["recusados"]:
                lista = "\n".join(f"• {a}: {m}" for a, m in r["recusados"][:15])
                mais = f"\n… e mais {len(r['recusados']) - 15}" if len(r["recusados"]) > 15 else ""
                QMessageBox.warning(self, "Importar XMLs", f"{msg}\n\n{len(r['recusados'])} arquivo(s) recusado(s):\n"
                                    f"{lista}{mais}")
            if self.nfe:
                self._buscar_frete(self.nfe["chave"])
        self._rodar(lambda: xml_banco.importar_arquivos(caminhos, usuario, self._cliente, self._status.emit), ok,
                    lambda m: QMessageBox.critical(self, "Importar XMLs", m))

    # ── exibição ──
    def mostrar(self, d: dict, xml: bytes | None = None) -> None:
        if xml is not None:
            self.xml = xml
        if not self.nfe or self.nfe["chave"] != d["chave"]:
            self.ctes, self.frete, self.cte_frete = [], None, None
            self.st_uf = calculo_st.regra_padrao(d["destinatario"]["uf"]).uf
            self._buscar_frete(d["chave"])
        self.nfe = d
        self.btn_exportar.setEnabled(True)
        self.btn_danfe.setEnabled(self.xml is not None)
        self.btn_dacte.setEnabled(bool(self.cte_frete and self.cte_frete.get("xml")))
        self._limpar()

        kpis = QHBoxLayout()
        cd = nfe.cd_da_nota(d, self.cds)
        for rot, val, ruim in (("Nota fiscal", d["numero"].zfill(9), False), ("Série", d["serie"], False),
                               ("Emissão", nfe.data_br(d["data_emissao"]), False),
                               ("Valor total", "R$ " + nfe.brl(d["totais"]["v_nf"]), False),
                               ("CD", cd or "Não identificado", cd is None)):
            k = Indicador(rot)
            k.definir(val, ruim=ruim)
            kpis.addWidget(k)
        self.lay.addLayout(kpis)

        info = _Card("Nota")
        g = QGridLayout()
        g.setHorizontalSpacing(28)
        cancelada = d["status"] not in ("100", "150", "")
        self.lbl_frete = QLabel()
        self.lbl_frete.setObjectName("grupo_titulo")
        self.lbl_notas_cte = QLabel()
        self.lbl_notas_cte.setObjectName("grupo_titulo")
        campos = (
            (0, 0, "Emitente", f"{d['emitente']['nome']}\n{d['emitente']['cnpj']}  {d['emitente']['uf']}", 2),
            (0, 2, "Destinatário", f"{d['destinatario']['nome']}\n{d['destinatario']['cnpj']}  {d['destinatario']['uf']}", 2),
            (1, 0, "Natureza da operação", d["natureza"], 2),
            (1, 2, "Situação", "Autorizada" if not cancelada else (f"{d['status']} {d['motivo']}" if d["status"]
                                                                  else "Sem protocolo no XML"), 1),
            (1, 3, "Transportadora (na nota)", d["transportadora"] or "—", 1),
            (2, 0, "Chave de acesso", d["chave"], 4),
        )
        for lin, col, tit, val, span in campos:
            cx = QVBoxLayout()
            cx.addWidget(rotulo(tit))
            v = QLabel(val or "—")
            v.setWordWrap(True)
            v.setObjectName("valor_negativo" if tit == "Situação" and cancelada else "grupo_titulo")
            v.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            cx.addWidget(v)
            g.addLayout(cx, lin, col, 1, span)
        for col, (tit, lb) in zip((4, 5), (("Tipo de frete (CT-e)", self.lbl_frete),
                                          ("Notas no mesmo CT-e", self.lbl_notas_cte))):
            cx = QVBoxLayout()
            cx.addWidget(rotulo(tit))
            cx.addWidget(lb)
            g.addLayout(cx, 0, col)
        info.lay.addLayout(g)
        self.lay.addWidget(info)
        self._mostrar_frete()

        if d["conferencia"]:
            av = _Card("Conferência soma dos itens × totais da nota")
            for txt in d["conferencia"]:
                lb = QLabel("• " + txt)
                lb.setObjectName("valor_negativo")
                av.lay.addWidget(lb)
            self.lay.addWidget(av)

        meio = QHBoxLayout()
        meio.setSpacing(10)
        meio.addWidget(self._card_itens(d), 3)
        lado = QVBoxLayout()
        lado.addWidget(self._card_resumo(d))
        lado.addWidget(self._card_totais(d))
        lado.addStretch(1)
        meio.addLayout(lado, 2)
        self.lay.addLayout(meio)
        self.lay.addWidget(self._card_duplicatas(d))
        self.lay.addWidget(self._card_st())
        self.lay.addStretch(1)

    # ── ICMS ST ──
    def _card_st(self) -> _Card:
        c = _Card("ICMS ST a recolher — memória de cálculo por alíquota")
        linha = QHBoxLayout()
        linha.addWidget(rotulo("Estado (UF)"))
        self.cmb_uf = QComboBox()
        for r in calculo_st.REGRAS:
            self.cmb_uf.addItem(f"{r.uf} — {r.nome}", r.uf)
        self.cmb_uf.setCurrentIndex(self.cmb_uf.findData(self.st_uf))
        self.cmb_uf.currentIndexChanged.connect(self._recalcular_st)
        linha.addWidget(self.cmb_uf)
        linha.addSpacing(16)
        linha.addWidget(rotulo("MVA original (%)"))
        self.txt_mva = QLineEdit(nfe.brl(self.st_mva))
        self.txt_mva.setFixedWidth(90)
        self.txt_mva.editingFinished.connect(self._recalcular_st)
        linha.addWidget(self.txt_mva)
        linha.addSpacing(16)
        self.lbl_regra_st = texto_mudo()
        linha.addWidget(self.lbl_regra_st, 1)
        c.lay.addLayout(linha)
        self.tab_st = _tabela(["Campo"])
        c.lay.addWidget(self.tab_st)
        self._recalcular_st()
        return c

    def dados_st(self) -> dict | None:
        """Cálculo atual (para a tela e o Excel); None sem nota."""
        if not self.nfe:
            return None
        regra = calculo_st.POR_UF[self.st_uf]
        colunas = calculo_st.calcular(self.nfe["itens"], regra, self.st_mva)
        return {"regra": regra, "mva": self.st_mva, "colunas": colunas, "total": calculo_st.total(colunas)}

    def _recalcular_st(self, *_):
        self.st_uf = self.cmb_uf.currentData() or self.st_uf
        try:
            self.st_mva = calculo_st.ler_mva(self.txt_mva.text())
            self.txt_mva.setStyleSheet("")
        except ValueError:
            self.txt_mva.setStyleSheet("border: 1px solid #d9534f;")
            self.lbl_regra_st.setText("MVA inválido: use número, ex.: 71,78")
            return
        st = self.dados_st()
        self.lbl_regra_st.setText(st["regra"].descricao)
        cols, tot = st["colunas"], st["total"]
        t = self.tab_st
        t.clear()
        cab = ["Campo"] + [("sem ICMS" if c["aliquota"] == 0 else f"{c['aliquota']:g}%".replace(".", ","))
                           + f" ({c['itens']} itens)" for c in cols] + ["Total"]
        t.setColumnCount(len(cab))
        t.setHorizontalHeaderLabels(cab)
        t.setRowCount(len(calculo_st.LINHAS))
        for i, (rot, k, somavel, pct, dest) in enumerate(calculo_st.LINHAS):
            st_cor = "conciliado" if dest else NEUTRO
            t.setItem(i, 0, _cell(rot, st_cor, negrito=dest))
            for j, col in enumerate(cols + [tot]):
                if j == len(cols) and not (somavel or k == "indice"):
                    v = ""
                elif pct:
                    v = nfe.brl(col[k]) + "%"
                else:
                    v = nfe.brl(col[k])
                t.setItem(i, j + 1, _cell(v, st_cor, negrito=dest, alinhamento=DIREITA))
        _ajustar_colunas(t, largura_max=200)
        t.horizontalHeader().setStretchLastSection(False)       # o Total fica junto das alíquotas
        t.setFixedHeight(8 + 30 * (len(calculo_st.LINHAS) + 1))

    def _card_itens(self, d: dict) -> _Card:
        c = _Card(f"Itens da nota ({len(d['itens'])})")
        t = _tabela(["Item", "ICMS %", "Desonerado", "Tabela TIPI", "NCM", "O/CST", "CFOP", "Descrição"])
        t.setRowCount(len(d["itens"]))
        aprox = 0
        for i, it in enumerate(d["itens"]):
            a = nfe.buscar_aliquota(self.tipi, it["ncm"])
            aprox += bool(a and not a["exato"])
            p = "—" if it["p_icms"] is None else f"{it['p_icms']:.2f}".replace(".", ",")
            vals = [(it["item"], CENTRO, None), (p, DIREITA, "conciliado" if nfe._quatro(it["p_icms"]) else None),
                    (_v(it["v_icms_deson"]), DIREITA, None),
                    (nfe.texto_aliquota(a) if self.tipi else "—", DIREITA,
                     "parcial" if it["ipi_destacado"] or (a and not a["exato"]) else None),
                    (it["ncm"], None, None), (it["cst"], CENTRO, None), (it["cfop"], CENTRO, None),
                    (it["descricao"], None, None)]
            for col, (v, al, st) in enumerate(vals):
                cel = _cell(v or "—", st or NEUTRO, negrito=bool(st), alinhamento=al)   # sem status = vermelho
                if col == 3 and it["ipi_destacado"]:
                    cel.setToolTip(f"IPI destacado na nota: {it['p_ipi']:.2f}%")
                t.setItem(i, col, cel)
        _ajustar_colunas(t, largura_max=420)
        t.setMinimumHeight(min(560, 34 + 30 * max(len(d["itens"]), 3)))
        c.lay.addWidget(t)
        dica = "Em amarelo na TIPI: IPI destacado na nota (passe o mouse) ou alíquota só do grupo do NCM."
        if not self.tipi:
            dica = "Sem tabela TIPI importada (o admin importa em Tabelas…)."
        elif aprox:
            dica += f" {aprox} item(ns) com NCM fora da TIPI: alíquota do grupo, confira."
        c.lay.addWidget(texto_mudo(dica))
        return c

    def _tabela_valores(self, linhas: list[tuple[str, str, bool]]):
        t = _tabela(["", "Valor"])
        t.horizontalHeader().setVisible(False)
        t.setRowCount(len(linhas))
        for i, (r, v, dest) in enumerate(linhas):
            t.setItem(i, 0, _cell(r, "conciliado" if dest else NEUTRO, negrito=dest))
            t.setItem(i, 1, _cell(v, "conciliado" if dest else NEUTRO, negrito=dest, alinhamento=DIREITA))
        _ajustar_colunas(t, largura_max=260)
        t.setFixedHeight(8 + 30 * len(linhas))
        return t

    def _card_resumo(self, d: dict) -> _Card:
        r = d["resumo"]
        c = _Card("Resumo por alíquota")
        linhas = [("Base de cálculo — 4%", _v(r["base_4"]), True), ("Desonerado — 4%", _v(r["deson_4"]), True),
                  ("Base de cálculo — demais", _v(r["base_demais"]), False),
                  ("Desonerado — demais", _v(r["deson_demais"]), False)]
        for g in r["por_aliquota"]:
            nome = "sem ICMS" if g["aliquota"] is None else f"{g['aliquota']:g}%".replace(".", ",")
            linhas.append((f"Base {nome} ({g['itens']} itens)", _v(g["base"]), False))
        c.lay.addWidget(self._tabela_valores(linhas))
        return c

    def _card_totais(self, d: dict) -> _Card:
        t = d["totais"]
        c = _Card("Totais da nota")
        linhas = [(r, _v(t[k]), k == "v_nf") for r, k in (
            ("Base de cálculo ICMS", "v_bc"), ("Valor do ICMS", "v_icms"), ("ICMS desonerado", "v_icms_deson"),
            ("Base de cálculo ICMS ST", "v_bc_st"), ("Valor do ICMS ST", "v_st"), ("Frete", "v_frete"),
            ("Seguro", "v_seg"), ("Descontos", "v_desc"), ("Outras despesas", "v_outro"), ("Valor do IPI", "v_ipi"),
            ("Valor do PIS", "v_pis"), ("Valor da COFINS", "v_cofins"), ("Valor do PIS-ST", "v_pis_st"),
            ("Valor da COFINS-ST", "v_cofins_st"), ("Valor dos produtos", "v_prod"), ("Valor total da nota", "v_nf"))]
        c.lay.addWidget(self._tabela_valores(linhas))
        return c

    def _card_duplicatas(self, d: dict) -> _Card:
        c = _Card(f"Duplicatas ({len(d['duplicatas'])})")
        if not d["duplicatas"]:
            c.lay.addWidget(texto_mudo("Nenhuma duplicata informada nesta nota."))
            return c
        dias = [x["dias"] for x in d["duplicatas"]]
        prazo = "/".join("-" if x is None else str(x) for x in dias)
        cod = nfe.buscar_codigo(self.codigos, dias)
        if not self.codigos:
            txt, ruim = "Código de vencimento: planilha de códigos não importada (admin, em Tabelas…)", True
        elif cod is None:
            txt, ruim = f"Código de vencimento: nenhum para {prazo} dias", True
        else:
            txt = f"Código de vencimento: {cod['codigo']} — {cod['descricao']}"
            ruim = cod["aproximado"]
            if ruim:
                txt += f"   (APROXIMADO: a nota tem {prazo} dias)"
        lb = QLabel(txt)
        lb.setObjectName("valor_negativo" if ruim else "grupo_titulo")
        lb.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        c.lay.addWidget(lb)
        t = _tabela(["Duplicata", "Vencimento", "Valor", "Dias após emissão"])
        t.setRowCount(len(d["duplicatas"]))
        for i, x in enumerate(d["duplicatas"]):
            for col, (v, al) in enumerate(((x["numero"], None), (nfe.data_br(x["vencimento"]), CENTRO),
                                           (_v(x["valor"]), DIREITA), ("—" if x["dias"] is None else str(x["dias"]), CENTRO))):
                t.setItem(i, col, _cell(v, NEUTRO, alinhamento=al))
        _ajustar_colunas(t)
        t.setFixedHeight(min(320, 36 + 30 * len(d["duplicatas"])))
        c.lay.addWidget(t)
        return c

    # ── frete pelo CT-e ──
    def _buscar_frete(self, chave: str) -> None:
        if hasattr(self, "lbl_frete"):
            self.lbl_frete.setText("Buscando CT-e…")

        def ok(r):
            if not self.nfe or self.nfe["chave"] != chave:
                return
            self.ctes = r["ctes"]
            self.frete, self.cte_frete = xml_banco.frete_da_nfe(self.ctes)
            self._mostrar_frete()

        def falhou(m):
            if hasattr(self, "lbl_frete"):
                self.lbl_frete.setText("Não foi possível consultar o CT-e")
        self._rodar(lambda: xml_banco.consultar(chave, self._cliente), ok, falhou)

    def _mostrar_frete(self) -> None:
        if not hasattr(self, "lbl_frete"):
            return
        try:
            self.lbl_frete.text()
        except RuntimeError:                         # rótulo já destruído (tela redesenhada)
            return
        if self.cte_frete:
            self.lbl_frete.setText(f"{self.frete or '—'}\nCT-e nº {self.cte_frete['numero']}"
                                   + (f" (+{len(self.ctes) - 1} CT-e)" if len(self.ctes) > 1 else ""))
            self.lbl_frete.setObjectName("valor_negativo" if self.frete == "FOB" else "grupo_titulo")
            self.lbl_notas_cte.setText(f"{len(self.cte_frete.get('notas', []))} nota(s)")
            self.btn_dacte.setEnabled(bool(self.cte_frete.get("xml")))
        elif not self.ctes and self.lbl_frete.text() != "Buscando CT-e…":
            self.lbl_frete.setText("Sem CT-e no banco")
            self.lbl_notas_cte.setText("—")
        self.lbl_frete.style().unpolish(self.lbl_frete)
        self.lbl_frete.style().polish(self.lbl_frete)

    # ── DANFE / DACTE (fiscal/documentos_pdf.py) ──
    def _abrir_pdf(self, gerar, xml, tipo: str, numero: str, serie: str) -> None:
        from fiscal import documentos_pdf
        caminho = str(Path(documentos_pdf.pasta_temporaria()) / documentos_pdf.nome_arquivo(tipo, numero, serie))
        try:
            gerar(xml, caminho)
        except Exception as e:                       # noqa: BLE001
            QMessageBox.critical(self, tipo, f"Não foi possível gerar o {tipo}:\n{e}")
            return
        self.lbl_status.setText(f"{tipo} gerado: {caminho}")
        abrir_no_windows(self, caminho, tipo)

    def abrir_danfe(self) -> None:
        from fiscal import documentos_pdf
        if self.nfe and self.xml:
            self._abrir_pdf(documentos_pdf.gerar_danfe, self.xml, "DANFE", self.nfe["numero"], self.nfe["serie"])

    def abrir_dacte(self) -> None:
        from fiscal import documentos_pdf
        c = self.cte_frete
        if c and c.get("xml"):
            self._abrir_pdf(documentos_pdf.gerar_dacte, c["xml"].encode("utf-8"), "DACTE", c["numero"], c["serie"])

    # ── exportar ──
    def exportar(self) -> None:
        if not self.nfe:
            return
        caminho, _ = QFileDialog.getSaveFileName(self, "Exportar", f"NFe-{self.nfe['numero'] or 'nota'}.xlsx",
                                                 "Excel (*.xlsx)")
        if not caminho:
            return
        try:
            nfe.exportar_excel(self.nfe, caminho, self.tipi, self.codigos, nfe.cd_da_nota(self.nfe, self.cds), self.frete,
                               st=self.dados_st())
        except OSError as e:
            QMessageBox.critical(self, "Exportar", f"Não foi possível salvar (o arquivo está aberto?):\n{e}")
            return
        abrir_no_windows(self, caminho, "Exportar")
