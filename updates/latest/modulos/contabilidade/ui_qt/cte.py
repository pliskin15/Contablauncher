"""
ui_qt/cte.py — Consulta CT-e em PyQt6, no padrão das telas do Prisma.

Regras: cte/dados.py (certificados, Distribuição DF-e da SEFAZ, cache local, extração do XML) e
cte/consulta.py (chave, certificados das notas, transportadora de cada NF-e) — as mesmas da tela antiga.
Mudanças de uso: um só campo de chave (CT-e ou NF-e, a tela reconhece pelo modelo), o CT-e em blocos de
campos, as notas vinculadas em tabela com a transportadora de cada NF-e chegando aos poucos (divergentes
em vermelho), copiar chaves por botão, menu ou Ctrl+C, e a sincronização sem travar a tela.
"""
from __future__ import annotations

from typing import Callable

from lxml import etree
from PyQt6.QtCore import Qt, QTimer, pyqtSignal
from PyQt6.QtGui import QAction, QKeySequence, QShortcut
from PyQt6.QtWidgets import (
    QApplication, QDialog, QFileDialog, QFrame, QGridLayout, QGroupBox, QHBoxLayout, QInputDialog, QLabel,
    QLineEdit, QMenu, QMessageBox, QPlainTextEdit, QPushButton, QStackedWidget, QVBoxLayout, QWidget,
)

from compartilhado.conciliacao.tela_comum import _ajustar_colunas, _btn, _cell, _label_secao, _tabela
from cte import consulta, dados
from ui_qt.comum import Tarefa, cabecalho, rotulo, texto_mudo

pf = dados.formatar_cnpj


def _brl(v: str) -> str:
    return "R$ " + dados.formatar_valor(v) if v else "—"


class Campos(QFrame):
    """Bloco de campos em grade: rótulo pequeno em cima, valor em negrito embaixo."""

    def __init__(self, titulo: str, parent=None):
        super().__init__(parent)
        self.setObjectName("card")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 12, 16, 12)
        lay.setSpacing(8)
        lay.addWidget(_label_secao(titulo))
        self.grade = QGridLayout()
        self.grade.setHorizontalSpacing(28)
        self.grade.setVerticalSpacing(10)
        for col in range(6):                         # colunas iguais: nomes longos não quebram à toa
            self.grade.setColumnStretch(col, 1)
        lay.addLayout(self.grade)

    def campo(self, linha: int, coluna: int, titulo: str, valor: str, chip: str | None = None, span: int = 1):
        caixa = QVBoxLayout()
        caixa.setSpacing(2)
        caixa.addWidget(rotulo(titulo))
        v = QLabel(valor or "—")
        v.setWordWrap(True)
        v.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        if chip:
            v.setObjectName(f"chip_{chip}")
            h = QHBoxLayout()
            h.addWidget(v)
            h.addStretch(1)
            caixa.addLayout(h)
        else:
            v.setObjectName("grupo_titulo")
            caixa.addWidget(v)
        self.grade.addLayout(caixa, linha, coluna, 1, span)


class TelaCte(QWidget):
    voltar = pyqtSignal()
    _status = pyqtSignal(str)
    _nota = pyqtSignal(int, int, str, bool)          # token, índice, texto, diverge

    def __init__(self, cache=None, pedir_senha: Callable | None = None, parent=None):
        super().__init__(parent)
        self.cache = cache if cache is not None else dados.Cache()
        self._pedir_senha = pedir_senha or self._dialogo_senha
        self.senhas: dict[str, str] = {}             # senhas digitadas nesta sessão
        self._tarefa: Tarefa | None = None          # sincronização / NF-e
        self._tarefa_notas: Tarefa | None = None
        self._tarefas_extra: list[Tarefa] = []
        self._token = 0
        self._cte: dict | None = None
        self.notas_divergentes: set[int] = set()
        self._status.connect(lambda m: self.lbl_status.setText(m))
        self._nota.connect(self._ao_nota)
        self._montar()
        self.atualizar_certificados()

    # ── layout ──
    def _montar(self) -> None:
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(10)
        raiz.addLayout(cabecalho("Consulta CT-e", "Conhecimento, frete, partes, CFOP e as notas vinculadas — "
                                 "e a transportadora declarada em cada NF-e", self.voltar.emit))

        self.grp_cert = QGroupBox("Certificados")
        self.grp_cert.setCheckable(True)
        self.grp_cert.setToolTip("Desmarque para recolher a lista (os botões continuam à mão)")
        gl = QVBoxLayout(self.grp_cert)
        gl.setContentsMargins(14, 16, 14, 12)
        gl.setSpacing(8)
        self.tab_cert = _tabela(["Empresa", "CNPJ", "Estab.", "Validade", "Situação", "Última atualização"])
        self.tab_cert.setMaximumHeight(150)
        gl.addWidget(self.tab_cert)
        lc = QHBoxLayout()
        for txt, fn in (("Adicionar certificado", self.adicionar_cert), ("Remover", self.remover_cert),
                        ("Estabelecimentos…", self.editar_estabelecimentos)):
            b = _btn(txt)
            b.setObjectName("btn_secundario")
            b.clicked.connect(fn)
            lc.addWidget(b)
        self.lbl_status = texto_mudo()
        lc.addWidget(self.lbl_status, 1)
        self.lbl_cache = texto_mudo()
        lc.addWidget(self.lbl_cache)
        self.btn_atualizar = _btn("Atualizar CT-e da SEFAZ", largura=200)
        self.btn_atualizar.clicked.connect(self.atualizar_todos)
        lc.addWidget(self.btn_atualizar)
        gl.addLayout(lc)
        self.grp_cert.toggled.connect(self._alternar_lista)
        raiz.addWidget(self.grp_cert)

        busca = QHBoxLayout()
        self.chave = QLineEdit()
        self.chave.setPlaceholderText("Cole a chave de acesso de 44 dígitos — CT-e ou NF-e")
        self.chave.setFixedHeight(38)
        self.chave.setClearButtonEnabled(True)
        f = self.chave.font()
        f.setFamily("Consolas")
        f.setPointSize(11)
        self.chave.setFont(f)
        self.chave.returnPressed.connect(self.buscar)
        busca.addWidget(self.chave, 1)
        b = _btn("Buscar", largura=110)
        b.clicked.connect(self.buscar)
        busca.addWidget(b)
        bx = _btn("Abrir XML…", largura=110)
        bx.setObjectName("btn_secundario")
        bx.clicked.connect(self.abrir_xml)
        busca.addWidget(bx)
        raiz.addLayout(busca)

        self.pilha = QStackedWidget()
        self.pag_msg = QWidget()
        pm = QVBoxLayout(self.pag_msg)
        pm.setContentsMargins(4, 12, 4, 4)
        self.lbl_msg = QLabel()
        self.lbl_msg.setWordWrap(True)
        self.lbl_msg.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)
        self.lbl_msg.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        pm.addWidget(self.lbl_msg)
        pm.addStretch(1)
        self.pag_cte = QWidget()
        self.lay_cte = QVBoxLayout(self.pag_cte)
        self.lay_cte.setContentsMargins(0, 0, 0, 0)
        self.lay_cte.setSpacing(10)
        self.pag_nfe = QWidget()
        self.lay_nfe = QVBoxLayout(self.pag_nfe)
        self.lay_nfe.setContentsMargins(0, 0, 0, 0)
        for p in (self.pag_msg, self.pag_cte, self.pag_nfe):
            self.pilha.addWidget(p)
        raiz.addWidget(self.pilha, 1)

        # notas vinculadas (fica na página do CT-e; montada uma vez)
        self.box_notas = QFrame()
        self.box_notas.setObjectName("card")
        nl = QVBoxLayout(self.box_notas)
        nl.setContentsMargins(16, 12, 16, 12)
        nl.setSpacing(6)
        topo = QHBoxLayout()
        self.lbl_notas = _label_secao("Notas vinculadas")
        topo.addWidget(self.lbl_notas)
        topo.addWidget(texto_mudo("Em vermelho: transportadora da NF-e diferente do fornecedor do CT-e"), 1)
        for txt, todas in (("Copiar chave", False), ("Copiar todas as chaves", True)):
            bb = _btn(txt)
            bb.setObjectName("btn_secundario")
            bb.clicked.connect(lambda _=False, t=todas: self.copiar_chaves(todas=t))
            topo.addWidget(bb)
        nl.addLayout(topo)
        self.tab_notas = _tabela(["Nota", "Série", "Transportadora da nota (NF-e)", "Chave de acesso"], multisel=True)
        self.tab_notas.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.tab_notas.customContextMenuRequested.connect(self._menu_notas)
        self.tab_notas.itemDoubleClicked.connect(lambda *_: self.copiar_chaves())
        self.tab_notas.setToolTip("Duplo clique, Ctrl+C ou botão direito: copiar a chave da NF-e")
        QShortcut(QKeySequence.StandardKey.Copy, self.tab_notas, activated=self.copiar_chaves)
        nl.addWidget(self.tab_notas, 1)
        self.lbl_copia = texto_mudo()
        nl.addWidget(self.lbl_copia)

        self._mensagem("Cole a chave de 44 dígitos e clique em Buscar.")

    # ── certificados ──
    def _certificados(self) -> list[dict]:
        return dados.carregar_config()["certificados"]

    def atualizar_certificados(self) -> None:
        cfg = dados.carregar_config()
        certs = cfg["certificados"]
        t = self.tab_cert
        t.setRowCount(len(certs))
        for i, c in enumerate(certs):
            venc = bool(c.get("vencido"))
            sit = "VENCIDO" if venc else c.get("situacao", "")
            st = "pendente" if venc or (sit and not sit.startswith(("ok", "não testado"))) else "conciliado"
            vals = [c["nome"], pf(c["cnpj"]), str(len(dados.estabelecimentos_de(c))), consulta.validade_br(c.get("validade", "")),
                    sit, c.get("ultima_sync") or "—"]
            for col, v in enumerate(vals):
                it = _cell(v, st, negrito=(col == 4))
                if col == 0:
                    it.setData(Qt.ItemDataRole.UserRole + 9, c["cnpj"])
                t.setItem(i, col, it)
        _ajustar_colunas(t, largura_max=360)
        self.grp_cert.setTitle(f"Certificados ({len(certs)})")
        recolhido = cfg.get("ui", {}).get("certs_recolhido", False)
        self.grp_cert.blockSignals(True)
        self.grp_cert.setChecked(not recolhido)
        self.grp_cert.blockSignals(False)
        self.tab_cert.setVisible(not recolhido)
        try:
            self.lbl_cache.setText(f"{self.cache.total()} CT-e no cache local"
                                   + (" · banco compartilhado ligado" if self._compartilhado() else ""))
        except Exception:                            # noqa: BLE001
            self.lbl_cache.setText("")

    def _compartilhado(self) -> bool:
        return hasattr(self.cache, "enviar_pendentes")

    def _alternar_lista(self, aberto: bool) -> None:
        self.tab_cert.setVisible(aberto)
        cfg = dados.carregar_config()
        cfg.setdefault("ui", {})["certs_recolhido"] = not aberto
        dados.salvar_config(cfg)

    def _cert_selecionado(self) -> dict | None:
        linhas = self.tab_cert.selectionModel().selectedRows() if self.tab_cert.selectionModel() else []
        if not linhas:
            return None
        cnpj = self.tab_cert.item(linhas[0].row(), 0).data(Qt.ItemDataRole.UserRole + 9)
        return next((c for c in self._certificados() if c["cnpj"] == cnpj), None)

    def _dialogo_senha(self, cert: dict, erro: str | None = None) -> str | None:
        msg = (f"{erro}\n\n" if erro else "") + f"Senha do certificado de {cert.get('nome', '')}:"
        senha, ok = QInputDialog.getText(self, "Senha do certificado", msg, QLineEdit.EchoMode.Password)
        return senha if ok and senha else None

    def _senha_de(self, cert: dict) -> str | None:
        senha = self.senhas.get(cert["cnpj"]) or dados.senha_salva(cert["cnpj"])
        erro = None
        while True:
            if not senha:
                senha = self._pedir_senha(cert, erro)
                if not senha:
                    return None
            try:
                dados.ler_certificado(cert["arquivo"], senha)
            except dados.CertificadoErro as e:
                erro, senha = str(e), None
                continue
            self.senhas[cert["cnpj"]] = senha
            return senha

    def _liberados(self, certs: list[dict]) -> list[tuple[dict, str]]:
        out = []
        for c in consulta.ativos(certs):
            s = self._senha_de(c)
            if s:
                out.append((c, s))
        return out

    def adicionar_cert(self) -> None:
        pfx, _ = QFileDialog.getOpenFileName(self, "Certificado digital (.pfx / .p12)", "",
                                             "Certificado (*.pfx *.p12);;Todos (*.*)")
        if not pfx:
            return
        senha = self._pedir_senha({"nome": pfx.split("/")[-1]})
        if not senha:
            return
        lembrar = bool(dados.keyring) and QMessageBox.question(
            self, "Lembrar senha", "Guardar a senha no Gerenciador de Credenciais do Windows,\n"
            "para não precisar digitar de novo?") == QMessageBox.StandardButton.Yes
        try:
            cert = dados.adicionar_certificado(pfx, senha, lembrar)
        except dados.CertificadoErro as e:
            QMessageBox.critical(self, "Certificado", str(e))
            return
        self.senhas[cert["cnpj"]] = senha
        self.atualizar_certificados()
        self._sincronizar([cert])                    # já testa o certificado e baixa os CT-e

    def remover_cert(self) -> None:
        c = self._cert_selecionado()
        if not c:
            QMessageBox.information(self, "Remover", "Selecione um certificado na lista.")
            return
        if QMessageBox.question(self, "Remover", f"Remover o certificado de {c['nome']} do app?\n"
                                "(Os CT-e já baixados continuam no cache.)") == QMessageBox.StandardButton.Yes:
            dados.remover_certificado(c["cnpj"])
            self.senhas.pop(c["cnpj"], None)
            self.atualizar_certificados()

    def editar_estabelecimentos(self) -> None:
        c = self._cert_selecionado()
        if not c:
            QMessageBox.information(self, "Estabelecimentos", "Selecione um certificado na lista.")
            return
        dlg = QDialog(self)
        dlg.setWindowTitle("Estabelecimentos do certificado — Prisma")
        dlg.resize(500, 540)
        lay = QVBoxLayout(dlg)
        lay.setContentsMargins(24, 20, 24, 18)
        t = QLabel("Estabelecimentos")
        t.setObjectName("tela_titulo")
        lay.addWidget(t)
        lay.addWidget(texto_mudo(f"{c['nome']}\n\nUm CNPJ por linha (pode colar a coluna do Excel). Só são aceitos "
                                 f"CNPJs da mesma raiz ({c['cnpj'][:8]}). O CNPJ do próprio certificado sempre é consultado."))
        txt = QPlainTextEdit("\n".join(pf(x) for x in dados.estabelecimentos_de(c)))
        lay.addWidget(txt, 1)
        rod = QHBoxLayout()
        rod.addStretch(1)
        cancelar = QPushButton("Cancelar")
        cancelar.setObjectName("btn_secundario")
        cancelar.clicked.connect(dlg.reject)
        salvar = QPushButton("Salvar")
        salvar.setDefault(True)
        salvar.clicked.connect(dlg.accept)
        rod.addWidget(cancelar)
        rod.addWidget(salvar)
        lay.addLayout(rod)
        if not dlg.exec():
            return
        linhas = [x for x in txt.toPlainText().splitlines() if x.strip()]
        aceitos, recusados = dados.definir_estabelecimentos(c["cnpj"], linhas)
        self.atualizar_certificados()
        msg = f"{len(aceitos)} estabelecimento(s) cadastrado(s)."
        if recusados:
            msg += (f"\n\n{len(recusados)} linha(s) recusada(s) (CNPJ inválido ou de outra raiz):\n"
                    + "\n".join(recusados[:8]) + ("\n…" if len(recusados) > 8 else ""))
        msg += "\n\nClique em “Atualizar CT-e da SEFAZ” para baixar os documentos deles."
        QMessageBox.information(self, "Estabelecimentos", msg)

    # ── sincronização ──
    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def atualizar_todos(self) -> None:
        certs = self._certificados()
        if not certs:
            QMessageBox.information(self, "Atualizar", "Adicione um certificado primeiro.")
            return
        self._sincronizar(certs)

    def _sincronizar(self, certs: list[dict]) -> None:
        if self.ocupado():
            return
        trabalho = self._liberados(certs)
        if not trabalho:
            return

        def rodar():
            total = 0
            for cert, senha in trabalho:
                total += dados.sincronizar(cert, senha, self.cache, progresso=self._status.emit)["novos"]
            if hasattr(self.cache, "enviar_pendentes"):      # banco compartilhado de XML (fiscal/xml_banco.py)
                self.cache.enviar_pendentes(progresso=self._status.emit)
            return total

        self.btn_atualizar.setEnabled(False)
        self.btn_atualizar.setText("Atualizando…")
        t = Tarefa(rodar, self)
        t.pronto.connect(lambda n: self.lbl_status.setText(
            f"Concluído: {n} CT-e novo(s)." + (f" Atenção: {self.cache.erro}" if getattr(self.cache, "erro", "") else "")))
        t.falhou.connect(lambda m: QMessageBox.critical(self, "Atualizar CT-e", m))
        t.finished.connect(self._fim_sync)
        self._tarefa = t
        t.start()

    def _fim_sync(self) -> None:
        self._tarefa = None
        self.btn_atualizar.setEnabled(True)
        self.btn_atualizar.setText("Atualizar CT-e da SEFAZ")
        QTimer.singleShot(0, self.atualizar_certificados)

    # ── busca ──
    def _mensagem(self, texto: str, alerta: bool = False) -> None:
        self.lbl_msg.setText(texto)
        self.lbl_msg.setObjectName("valor_negativo" if alerta else "tela_sub")
        self.lbl_msg.style().unpolish(self.lbl_msg)
        self.lbl_msg.style().polish(self.lbl_msg)
        self.pilha.setCurrentWidget(self.pag_msg)

    def buscar(self) -> None:
        try:
            chave, tipo = consulta.analisar_chave(self.chave.text())
        except ValueError as e:
            self._mensagem(str(e), alerta=True)
            return
        if tipo == "nfe":
            self.consultar_nfe(chave)
            return
        xml = self.cache.obter(chave)
        if xml is None:
            info = dados.decodificar_chave(chave)
            onde = "no cache deste PC nem no banco compartilhado" if self._compartilhado() else "no cache"
            self._mensagem(f"CT-e não encontrado {onde}.\n\n"
                           f"Pela chave: CT-e nº {info['numero']}, série {info['serie']}, UF {info['uf']}, emissão "
                           f"{info['emissao_aamm']}, emitente {pf(info['cnpj_emitente'])}.\n\n"
                           "Clique em “Atualizar CT-e da SEFAZ” e busque de novo. Se continuar sem aparecer, nenhum "
                           "certificado cadastrado é parte deste CT-e (ou ele tem mais de ~3 meses).", alerta=True)
            return
        self.mostrar_cte(dados.extrair_dados(etree.fromstring(xml)))

    def abrir_xml(self) -> None:
        caminho, _ = QFileDialog.getOpenFileName(self, "XML do CT-e", "", "XML (*.xml);;Todos (*.*)")
        if not caminho:
            return
        try:
            raiz = etree.parse(caminho).getroot()
            d = dados.extrair_dados(raiz)
            self._xml_aberto, self._xml_aberto_chave = etree.tostring(raiz), d["chave"]
            self.mostrar_cte(d)
        except Exception as e:                       # noqa: BLE001
            self._mensagem(f"Não consegui ler esse XML como CT-e: {e}", alerta=True)
            return
        if self._compartilhado():                    # o CT-e aberto do disco também vai para o banco
            from fiscal import xml_banco
            try:
                doc = xml_banco.ler_documento(open(caminho, "rb").read())
            except xml_banco.DocumentoRecusado as e:
                self.lbl_status.setText(f"Não foi para o banco de XML: {e}.")
                return
            t = Tarefa(lambda: xml_banco.gravar([doc], self.cache.usuario, self.cache.sb), self)
            t.pronto.connect(lambda r: self.lbl_status.setText(
                "CT-e salvo no banco de XML." if r["salvos"] else "CT-e já estava no banco de XML."))
            t.falhou.connect(lambda m: self.lbl_status.setText(f"Banco de XML indisponível: {m}"))
            t.finished.connect(lambda: self._tarefas_extra.remove(t) if t in self._tarefas_extra else None)
            self._tarefas_extra.append(t)
            t.start()

    @staticmethod
    def _limpar(lay) -> None:
        while lay.count():
            it = lay.takeAt(0)
            if it.widget() is not None:
                it.widget().setParent(None)

    def mostrar_cte(self, d: dict) -> None:
        self._cte = d
        self._limpar(self.lay_cte)
        cancelado = d["status"] not in ("100", "")
        c = Campos("Conhecimento de transporte")
        c.campo(0, 0, "Conhecimento", d["numero"])
        c.campo(0, 1, "Série", d["serie"])
        c.campo(0, 2, "Data de emissão", dados.formatar_data(d["data"]))
        c.campo(0, 3, "Valor do serviço", _brl(d["valor"]))
        c.campo(0, 4, "Frete", d["frete"] or "—", chip="ruim" if d["frete"] == "FOB" else ("ok" if d["frete"] else "neutro"))
        c.campo(0, 5, "Situação", "Autorizado" if not cancelado else f"{d['status']} {d['motivo']}",
                chip="ruim" if cancelado else "ok")
        c.campo(1, 0, "Fornecedor (transportadora)", f"{d['emitente']['nome']}\n{pf(d['emitente']['doc'])}", span=2)
        c.campo(1, 2, "Remetente", d["remetente"]["nome"], span=2)
        c.campo(1, 4, "Destinatário", d["destinatario"]["nome"], span=2)
        c.campo(2, 0, "Tomador do serviço", f"{consulta.rotulo_tomador(d['tomador_tipo'])} — {d['tomador']['nome']}\n"
                f"{pf(d['tomador']['doc'])}", span=2)
        c.campo(2, 2, "CFOP / Natureza", f"{d['cfop']} — {d['natureza']}", span=2)
        c.campo(2, 4, "Origem → Destino", f"{d['origem']}  →  {d['destino']}", span=2)
        c.campo(3, 0, "Chave de acesso", d["chave"], span=6)
        self.lay_cte.addWidget(c)
        bp = QHBoxLayout()
        bd = _btn("DACTE em PDF", largura=140)
        bd.setObjectName("btn_secundario")
        bd.setToolTip("Gera o DACTE deste CT-e a partir do XML (neste PC)")
        bd.clicked.connect(lambda: self.abrir_dacte(d))
        bp.addWidget(bd)
        bp.addStretch(1)
        caixa = QWidget()
        caixa.setLayout(bp)
        self.lay_cte.addWidget(caixa)
        self.lay_cte.addWidget(self.box_notas, 1)
        self.box_notas.show()

        t = self.tab_notas
        self.notas_divergentes = set()
        self.lbl_notas.setText(f"Notas vinculadas ({len(d['notas'])})")
        t.setRowCount(len(d["notas"]))
        for i, n in enumerate(d["notas"]):
            self._linha_nota(i, n, "consultando…", "ignorado")
        _ajustar_colunas(t, largura_max=420)
        self.lbl_copia.setText("")
        self.pilha.setCurrentWidget(self.pag_cte)
        self._consultar_notas(d)

    def _linha_nota(self, i: int, n: dict, texto: str, st: str) -> None:
        for col, v in enumerate([n["nota"], n["serie"], texto, n["chave"]]):
            self.tab_notas.setItem(i, col, _cell(v, st, negrito=(col == 2 and st == "pendente")))

    def _consultar_notas(self, d: dict) -> None:
        self._token += 1
        token = self._token
        if not d["notas"]:
            return
        certs = self._liberados(consulta.certificados_das_notas(d, self._certificados()))
        if not certs:
            for i, n in enumerate(d["notas"]):
                self._linha_nota(i, n, "— (libere a senha de um certificado)", "ignorado")
            return
        notas, emit = list(d["notas"]), d["emitente"]["doc"]

        def rodar():
            limite = False
            for i, n in enumerate(notas):
                if token != self._token:
                    return
                texto, diverge, limite = consulta.transportadora_da_nota(n["chave"], certs, self.cache, emit, limite)
                self._nota.emit(token, i, texto, diverge)

        t = Tarefa(rodar, self)
        t.finished.connect(lambda: setattr(self, "_tarefa_notas", None))
        self._tarefa_notas = t
        t.start()

    def _ao_nota(self, token: int, i: int, texto: str, diverge: bool) -> None:
        if token != self._token or not self._cte or i >= len(self._cte["notas"]):
            return
        if diverge:
            self.notas_divergentes.add(i)
        st = "pendente" if diverge else ("conciliado" if not texto.startswith("—") else "ignorado")
        self._linha_nota(i, self._cte["notas"][i], texto, st)
        _ajustar_colunas(self.tab_notas, largura_max=420)

    # ── copiar ──
    def copiar_chaves(self, todas: bool = False) -> None:
        if not self._cte:
            return
        if todas:
            chaves = [n["chave"] for n in self._cte["notas"]]
        else:
            linhas = sorted({ix.row() for ix in self.tab_notas.selectedIndexes()})
            chaves = [self._cte["notas"][r]["chave"] for r in linhas]
        if not chaves:
            self.lbl_copia.setText("Selecione uma nota na tabela.")
            return
        QApplication.clipboard().setText("\n".join(chaves))
        self.lbl_copia.setText("Chave copiada." if len(chaves) == 1 else f"{len(chaves)} chaves copiadas.")

    def _menu_notas(self, pos) -> None:
        if self.tab_notas.itemAt(pos) is None:
            return
        m = QMenu(self)
        for txt, fn in (("Copiar chave da NF-e", lambda: self.copiar_chaves()),
                        ("Copiar todas as chaves", lambda: self.copiar_chaves(todas=True)),
                        ("Copiar transportadora da nota", self._copiar_transp)):
            a = QAction(txt, m)
            a.triggered.connect(fn)
            m.addAction(a)
        m.exec(self.tab_notas.viewport().mapToGlobal(pos))

    def _copiar_transp(self) -> None:
        r = self.tab_notas.currentRow()
        if r >= 0 and self.tab_notas.item(r, 2):
            QApplication.clipboard().setText(self.tab_notas.item(r, 2).text())
            self.lbl_copia.setText("Transportadora copiada.")

    # ── NF-e ──
    def consultar_nfe(self, chave: str) -> None:
        if self.ocupado():
            return
        certs = self._liberados(self._certificados())
        if not certs:
            self._mensagem("Adicione (e libere a senha de) ao menos um certificado para consultar a NF-e.", alerta=True)
            return
        self._mensagem("Consultando a SEFAZ…")
        t = Tarefa(lambda: dados.consultar_nfe(chave, certs, self.cache, progresso=self._status.emit), self)
        t.pronto.connect(self.mostrar_nfe)
        t.falhou.connect(lambda m: self._mensagem(m if "certificados" in m or "resumo" in m
                                                  else f"Erro ao consultar a NF-e: {m}", alerta=True))
        t.finished.connect(lambda: setattr(self, "_tarefa", None))
        self._tarefa = t
        t.start()

    def mostrar_nfe(self, d: dict) -> None:
        self._limpar(self.lay_nfe)
        t = d["transportadora"]
        nome = (f"{t['nome']}\n{pf(t['doc'])}" if t["doc"] else t["nome"]) if t["nome"] else "Não informada na nota"
        c = Campos("NF-e · transportadora da nota")
        c.campo(0, 0, "Transportadora", nome, chip=None if t["nome"] else "ruim", span=3)
        c.campo(0, 3, "Frete (modalidade)", d["mod_frete_txt"] or "—", chip="ruim" if d["mod_frete"] == "1" else "ok", span=2)
        c.campo(1, 0, "Município / UF", t["municipio"])
        c.campo(1, 1, "IE da transportadora", t["ie"])
        c.campo(1, 2, "Veículo", d["veiculo"])
        c.campo(1, 3, "Volumes", str(d["volumes"]) if d["volumes"] else "—")
        c.campo(1, 4, "Peso bruto (kg)", f"{d['peso_bruto']:,.3f}".replace(",", "X").replace(".", ",").replace("X", ".")
                if d["peso_bruto"] else "—")
        c.campo(2, 0, "Nota", d["numero"])
        c.campo(2, 1, "Série", d["serie"])
        c.campo(2, 2, "Data de emissão", dados.formatar_data(d["data"]))
        c.campo(2, 3, "Valor da nota", _brl(d["valor"]), span=2)
        c.campo(3, 0, "Emitente", f"{d['emitente']['nome']}\n{pf(d['emitente']['doc'])}", span=2)
        c.campo(3, 2, "Destinatário", f"{d['destinatario']['nome']}\n{pf(d['destinatario']['doc'])}", span=2)
        cancelada = d["status"] not in ("100", "")
        c.campo(3, 4, "Situação", "Autorizada" if not cancelada else f"{d['status']} {d['motivo']}",
                chip="ruim" if cancelada else "ok")
        c.campo(4, 0, "Chave de acesso", d["chave"], span=5)
        self.lay_nfe.addWidget(c)
        bd = _btn("DANFE em PDF", largura=140)
        bd.setObjectName("btn_secundario")
        bd.clicked.connect(lambda: self.abrir_danfe(d))
        self.lay_nfe.addWidget(bd, 0, Qt.AlignmentFlag.AlignLeft)
        if self._compartilhado():
            self.lbl_ctes_nfe = texto_mudo("Procurando no banco os CT-e que transportam esta nota…")
            self.lay_nfe.addWidget(self.lbl_ctes_nfe)
            self._ctes_da_nfe(d["chave"])
        self.lay_nfe.addStretch(1)
        self.pilha.setCurrentWidget(self.pag_nfe)

    # ── DANFE / DACTE (fiscal/documentos_pdf.py) ──
    def _gerar_pdf(self, gerar, xml, tipo: str, numero: str, serie: str) -> None:
        import os
        from fiscal import documentos_pdf
        if not xml:
            QMessageBox.information(self, tipo, "O XML deste documento não está disponível neste PC.")
            return
        caminho = os.path.join(documentos_pdf.pasta_temporaria(), documentos_pdf.nome_arquivo(tipo, numero, serie))
        try:
            gerar(xml, caminho)
        except Exception as e:                       # noqa: BLE001
            QMessageBox.critical(self, tipo, f"Não foi possível gerar o {tipo}:\n{e}")
            return
        self.lbl_status.setText(f"{tipo} gerado: {caminho}")
        try:
            os.startfile(caminho)
        except (AttributeError, OSError) as e:
            QMessageBox.warning(self, tipo, f"PDF gerado em {caminho}, mas não abriu: {e}")

    def abrir_dacte(self, d: dict) -> None:
        from fiscal import documentos_pdf
        xml = self._xml_aberto if getattr(self, "_xml_aberto_chave", None) == d["chave"] else self.cache.obter(d["chave"])
        self._gerar_pdf(documentos_pdf.gerar_dacte, xml, "DACTE", d["numero"], d["serie"])

    def abrir_danfe(self, d: dict) -> None:
        from fiscal import documentos_pdf
        self._gerar_pdf(documentos_pdf.gerar_danfe, self.cache.obter_nfe(d["chave"]), "DANFE", d["numero"], d["serie"])

    def _ctes_da_nfe(self, chave: str) -> None:
        """CT-e do banco compartilhado que levam a NF-e (frete FOB > CIF > Terceiro)."""
        from fiscal import xml_banco

        def ok(r):
            try:
                lb = self.lbl_ctes_nfe
                lb.text()
            except (AttributeError, RuntimeError):
                return
            ctes = r["ctes"]
            if not ctes:
                lb.setText("Nenhum CT-e do banco compartilhado transporta esta nota.")
                return
            frete, cte = xml_banco.frete_da_nfe(ctes)
            linhas = [f"Frete pelo CT-e: {frete or '—'}  (CT-e nº {cte['numero']} de {cte['emitente']})"]
            for c in ctes:
                linhas.append(f"• CT-e nº {c['numero']} · {c['frete'] or '—'} · {len(c['notas'])} nota(s) · {c['chave']}")
            lb.setText("\n".join(linhas))
            lb.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)

        t = Tarefa(lambda: xml_banco.consultar(chave, self.cache.sb), self)
        t.pronto.connect(ok)
        t.falhou.connect(lambda m: getattr(self, "lbl_ctes_nfe", None) and self.lbl_ctes_nfe.setText(
            f"Banco compartilhado indisponível: {m}"))
        t.finished.connect(lambda: self._tarefas_extra.remove(t) if t in self._tarefas_extra else None)
        self._tarefas_extra.append(t)
        t.start()
