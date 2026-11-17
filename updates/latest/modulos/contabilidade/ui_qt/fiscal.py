"""
ui_qt/fiscal.py — Central Fiscal em PyQt6, no padrão das telas do Prisma.

As mesmas ferramentas do painel antigo, agora num menu lateral (regras nos módulos fiscal/* e
conferencia_regras.py; o que cada ferramenta registra no histórico está em fiscal/resultados.py):
    Dashboard SF1 · Legado x Protheus · Compara TES · Contas de despesas · Devolução · Conversor CSV ·
    Gerador C170 · Escrituração EFD · Corrigir 0200 · Extra Apuração C195/C197 · Histórico
Cada ferramenta mostra o resultado na própria tela: mensagem, pendências gravadas no histórico e o botão
para abrir o arquivo gerado.
"""
from __future__ import annotations

import os
from pathlib import Path

from PyQt6.QtCore import QRectF, Qt, QTimer, pyqtSignal
from PyQt6.QtGui import QColor, QFont, QPainter
from PyQt6.QtWidgets import (
    QAbstractItemView, QCheckBox, QComboBox, QDialog, QFileDialog, QFrame, QGridLayout, QHBoxLayout,
    QLabel, QLineEdit, QListWidget, QMessageBox, QPlainTextEdit, QPushButton, QStackedWidget, QVBoxLayout, QWidget,
)

from compartilhado.conciliacao.tela_base import SeletorArquivo
from compartilhado.conciliacao.tela_comum import _ajustar_colunas, _btn, _cell, _label_secao, _tabela
from fiscal import c170, devolucao, efd, historico, resultados, sf1
from fiscal.leitura import destino_seguro
from plataforma.ui.estilo import COLORS
from ui_qt.comum import Indicador, Tarefa, abrir_no_windows, cabecalho, rotulo, texto_mudo

XLS = "Excel (*.xlsx *.xls);;Todos (*.*)"


# ─────────────────────────────────────────────────────────────────────────────
# Base das ferramentas
# ─────────────────────────────────────────────────────────────────────────────
class Ferramenta(QWidget):
    def __init__(self, titulo: str, descricao: str, parent=None):
        super().__init__(parent)
        self._tarefa: Tarefa | None = None
        self._botoes: list[QPushButton] = []
        self._arquivo_gerado = ""
        self.lay = QVBoxLayout(self)
        self.lay.setContentsMargins(0, 0, 0, 0)
        self.lay.setSpacing(8)
        t = QLabel(titulo)
        t.setObjectName("tela_titulo")
        t.setStyleSheet("font-size: 14pt;")
        self.lay.addWidget(t)
        self.lay.addWidget(texto_mudo(descricao))

    # widgets
    def arquivo(self, rot: str, filtro: str, dica: str = "") -> SeletorArquivo:
        s = SeletorArquivo(rot, filtro)
        if dica:
            s._campo.setPlaceholderText(dica)
        self.lay.addWidget(s)
        return s

    def botao(self, texto: str, fn, secundario=False, largura=None) -> QPushButton:
        b = _btn(texto, largura=largura)
        if secundario:
            b.setObjectName("btn_secundario")
        b.clicked.connect(fn)
        self._botoes.append(b)
        return b

    def area_resultado(self) -> None:
        """Mensagem + pendências + abrir arquivo (aparece ao terminar)."""
        self.lbl_status = texto_mudo()
        self.lay.addWidget(self.lbl_status)
        self.res = QFrame()
        self.res.setObjectName("card")
        rl = QVBoxLayout(self.res)
        rl.setContentsMargins(14, 10, 14, 10)
        topo = QHBoxLayout()
        self.lbl_res = QLabel()
        self.lbl_res.setObjectName("grupo_titulo")
        self.lbl_res.setWordWrap(True)
        self.lbl_res.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        topo.addWidget(self.lbl_res, 1)
        self.btn_abrir = _btn("Abrir arquivo", largura=120)
        self.btn_abrir.setObjectName("btn_secundario")
        self.btn_abrir.clicked.connect(lambda: abrir_no_windows(self, self._arquivo_gerado, "Central Fiscal"))
        topo.addWidget(self.btn_abrir, 0, Qt.AlignmentFlag.AlignTop)
        rl.addLayout(topo)
        self.lbl_pend = rotulo("Pendências registradas no histórico")
        rl.addWidget(self.lbl_pend)
        self.lst_pend = QListWidget()
        rl.addWidget(self.lst_pend, 1)
        self.res.hide()
        self.lay.addWidget(self.res, 1)

    # execução
    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def rodar(self, trabalho, concluir, mensagem: str) -> None:
        for b in self._botoes:
            b.setEnabled(False)
        self.lbl_status.setText(mensagem)
        t = Tarefa(trabalho, self)
        t.pronto.connect(concluir)
        t.falhou.connect(self._falhou)
        t.finished.connect(self._fim)
        self._tarefa = t
        t.start()

    def _fim(self) -> None:
        self._tarefa = None
        for b in self._botoes:
            b.setEnabled(True)

    def _falhou(self, msg: str) -> None:
        self.lbl_status.setText("Não foi possível concluir.")
        if "Permission denied" in msg or "Errno 13" in msg:
            msg = "Não foi possível gravar o arquivo. Ele está aberto no Excel?\n\n" + msg
        QMessageBox.critical(self, "Central Fiscal", msg)

    def destino(self, nome: str, entradas: list, filtro="Excel (*.xlsx)") -> str | None:
        base = next((os.path.dirname(e) for e in entradas if e), "")
        p, _ = QFileDialog.getSaveFileName(self, "Salvar", os.path.join(base, nome), filtro)
        if not p:
            return None
        try:
            destino_seguro(p, entradas)
        except ValueError as e:
            QMessageBox.critical(self, "Destino", str(e))
            return None
        return p

    def concluido(self, modulo: str, caminho: str, mensagem: str, metricas: dict | None = None) -> None:
        """Mostra o resultado e grava no histórico (falha no histórico não afeta o relatório)."""
        self._arquivo_gerado = caminho
        self.lbl_status.setText(f"Salvo em: {caminho}")
        try:
            historico.registrar(modulo, caminho, mensagem, **(metricas or {"total": 0}))
        except Exception as e:                       # noqa: BLE001
            QMessageBox.warning(self, "Histórico", f"Relatório salvo, mas o histórico não foi atualizado: {e}")
        self.lbl_res.setText(mensagem)
        pend = (metricas or {}).get("pendencias") or []
        self.lst_pend.clear()
        self.lst_pend.addItems(pend if pend else ["Nenhuma pendência."])
        self.lbl_pend.setText(f"Pendências registradas no histórico ({len(pend)})")
        self.btn_abrir.setVisible(os.path.exists(caminho))
        self.res.show()


# ─────────────────────────────────────────────────────────────────────────────
# Compara TES
# ─────────────────────────────────────────────────────────────────────────────
class PainelTES(Ferramenta):
    def __init__(self, parent=None):
        super().__init__("Compara TES", "Compara o cadastro de TES da filial de referência com outras filiais (mesmo "
                         "prefixo e demais). Nenhuma configuração é alterada.", parent)
        from fiscal.tes import CAMPOS
        self.base = None
        self.arq = self.arquivo("Cadastro de TES", XLS, "Cadastro de TES exportado do Protheus")
        self.arq._campo.textChanged.connect(self._carregar)
        linha = QHBoxLayout()
        linha.addWidget(rotulo("Filial de referência"))
        self.cb_ref = QComboBox()
        self.cb_ref.setMinimumWidth(140)
        self.cb_ref.currentTextChanged.connect(self._alvos)
        linha.addWidget(self.cb_ref)
        linha.addStretch(1)
        self.lay.addLayout(linha)
        meio = QHBoxLayout()
        self.lista = QListWidget()
        self.lista.setSelectionMode(QAbstractItemView.SelectionMode.MultiSelection)
        self.lista.setMaximumHeight(170)
        meio.addWidget(self.lista, 1)
        marc = QVBoxLayout()
        for txt, modo in (("Todas", "todas"), ("Mesmo prefixo", "mesmo"), ("Outros prefixos", "outros")):
            b = self.botao(txt, lambda _=False, m=modo: self._marcar(m), secundario=True)
            marc.addWidget(b)
        marc.addStretch(1)
        meio.addLayout(marc)
        self.lay.addWidget(rotulo("Filiais para comparar"))
        self.lay.addLayout(meio)
        c = texto_mudo("Campos comparados: " + "; ".join(CAMPOS))
        c.setStyleSheet("font-size: 8pt;")
        self.lay.addWidget(c)
        ac = QHBoxLayout()
        ac.addStretch(1)
        ac.addWidget(self.botao("Comparar TES e gerar Excel", self.executar, largura=220))
        self.lay.addLayout(ac)
        self.area_resultado()
        self.lbl_status.setText("Selecione o cadastro de TES para carregar as filiais.")

    def _carregar(self, caminho: str) -> None:
        if not caminho.strip():
            return
        from fiscal.tes import carregar
        self.base = None
        self.lista.clear()
        self.cb_ref.clear()
        self.rodar(lambda: carregar(caminho), self._carregado, "Lendo o cadastro de TES…")

    def _carregado(self, base) -> None:
        self.base = base
        filiais = sorted(base["filiais"])
        self.cb_ref.blockSignals(True)
        self.cb_ref.addItems(filiais)
        self.cb_ref.setCurrentText("01AM" if "01AM" in filiais else filiais[0])
        self.cb_ref.blockSignals(False)
        self._alvos()
        self.lbl_status.setText(f"{sum(len(x) for x in base['filiais'].values())} TES carregadas em {len(filiais)} filiais. "
                                "Escolha a referência e as filiais comparadas.")

    def _alvos(self, *_):
        if not self.base:
            return
        self.lista.clear()
        self.lista.addItems([f for f in sorted(self.base["filiais"]) if f != self.cb_ref.currentText()])
        self._marcar("todas")

    def _marcar(self, modo: str) -> None:
        pre = self.cb_ref.currentText()[:2]
        for i in range(self.lista.count()):
            igual = self.lista.item(i).text()[:2] == pre
            self.lista.item(i).setSelected(modo == "todas" or (modo == "mesmo" and igual) or (modo == "outros" and not igual))

    def executar(self) -> None:
        from fiscal.tes import comparar_tes, exportar
        if not self.base:
            QMessageBox.critical(self, "Cadastro", "Selecione e carregue a planilha de TES.")
            return
        alvos = [i.text() for i in self.lista.selectedItems()]
        if not alvos:
            QMessageBox.critical(self, "Filiais", "Selecione ao menos uma filial para comparar.")
            return
        destino = self.destino("Resultado_compara_TES.xlsx", [self.arq.texto()])
        if not destino:
            return
        base, ref = self.base, self.cb_ref.currentText()

        def trabalho():
            d = comparar_tes(base, ref, alvos)
            exportar(d, destino)
            return d

        self.rodar(trabalho, lambda d: self.concluido("Compara TES", destino, *resultados.resumo_tes(d, alvos, ref)),
                   "Comparando os cadastros e gerando o Excel…")


# ─────────────────────────────────────────────────────────────────────────────
# Contas de despesas · Devolução · Conversor CSV
# ─────────────────────────────────────────────────────────────────────────────
class PainelDespesas(Ferramenta):
    def __init__(self, parent=None):
        super().__init__("Valida contas de despesas", "Triagem da conta cadastrada pela relação entre a descrição do "
                         "produto (SB1) e a descrição da conta. CONTA CORRETA = relação reconhecida; REVER CONTA = sem "
                         "relação suficiente. As contas não são alteradas.", parent)
        self.sb1 = self.arquivo("Cadastro SB1", XLS, "Cod Prod For / Descricao / Cta Despesa")
        self.contas = self.arquivo("Controle de contas", XLS, "Controle de contas de despesas")
        ac = QHBoxLayout()
        ac.addStretch(1)
        ac.addWidget(self.botao("Validar contas e gerar Excel", self.executar, largura=220))
        self.lay.addLayout(ac)
        self.area_resultado()
        self.lbl_status.setText("Selecione os dois arquivos.")

    def executar(self) -> None:
        from fiscal.despesas import exportar, validar
        entradas = [self.sb1.texto(), self.contas.texto()]
        if not all(entradas):
            QMessageBox.critical(self, "Arquivos", "Selecione o SB1 e o controle de contas.")
            return
        destino = self.destino("Resultado_contas_despesas.xlsx", entradas)
        if not destino:
            return

        def trabalho():
            d = validar(*entradas)
            exportar(d, destino)
            return d

        self.rodar(trabalho, lambda d: self.concluido("Contas de despesas", destino, *resultados.resumo_despesas(d)),
                   "Validando descrições e contas…")


class PainelDevolucao(Ferramenta):
    def __init__(self, parent=None):
        super().__init__("Análise de Devolução", "Compara o XML da NF-e original com o da devolução (itens, impostos, "
                         "referência e pagamento). Na devolução parcial, os valores são conferidos pela proporção das "
                         "quantidades. Não substitui a validação tributária.", parent)
        self.origem = self.arquivo("XML original", "NF-e XML (*.xml)", "XML da nota original")
        self.dev = self.arquivo("XML devolução", "NF-e XML (*.xml)", "XML da nota de devolução")
        ac = QHBoxLayout()
        ac.addStretch(1)
        ac.addWidget(self.botao("Analisar e gerar Excel + TXT ao fornecedor", self.executar, largura=300))
        self.lay.addLayout(ac)
        self.area_resultado()
        self.lbl_status.setText("Selecione os dois XMLs.")

    def executar(self) -> None:
        o, d = self.origem.texto(), self.dev.texto()
        if not o or not d:
            QMessageBox.critical(self, "XML", "Selecione os dois arquivos.")
            return
        destino = self.destino("Analise_de_Devolucao.xlsx", [o, d])
        if not destino:
            return

        def trabalho():
            m = devolucao.exportar(o, d, destino)
            txt = devolucao.exportar_texto(o, d, str(Path(destino).with_suffix(".txt")))
            return m, txt

        self.rodar(trabalho, lambda r: self.concluido("Análise de Devolução", destino, *resultados.resumo_devolucao(*r)),
                   "Analisando documentos…")


class PainelConversor(Ferramenta):
    def __init__(self, parent=None):
        super().__init__("Conversor de CSV (Monitor de CT-e)", "Converte o CSV em colunas no Excel, preservando chaves e "
                         "CNPJs como texto (zeros à esquerda), confere o conteúdo salvo e valida o dígito verificador "
                         "das chaves.", parent)
        self.csv = self.arquivo("Arquivo CSV", "CSV (*.csv)", "CSV do Monitor de CT-e")
        ac = QHBoxLayout()
        ac.addStretch(1)
        ac.addWidget(self.botao("Converter CSV e gerar Excel", self.executar, largura=220))
        self.lay.addLayout(ac)
        self.area_resultado()
        self.lbl_status.setText("Selecione o CSV para começar.")

    def executar(self) -> None:
        from fiscal.monitor_cte import converter
        origem = self.csv.texto()
        if not origem:
            QMessageBox.critical(self, "Arquivo", "Selecione um arquivo CSV.")
            return
        destino = self.destino(Path(origem).stem + "_em_colunas.xlsx", [origem])
        if not destino:
            return
        self.rodar(lambda: converter(origem, destino),
                   lambda r: self.concluido("Conversor de CSV", destino, *resultados.resumo_conversor(*r)),
                   "Convertendo o CSV e conferindo os dados…")


# ─────────────────────────────────────────────────────────────────────────────
# Corrigir 0200 · Extra Apuração C195/C197
# ─────────────────────────────────────────────────────────────────────────────
class PainelCorrigir0200(Ferramenta):
    def __init__(self, parent=None):
        super().__init__("Corrigir 0200", "Remove os hífens do campo 4 (código do item) dos registros |0200| da EFD. "
                         "O restante do arquivo — demais linhas, quebras de linha e codificação — fica igual, e o "
                         "original é preservado.", parent)
        self.efd = self.arquivo("EFD (TXT)", "Texto (*.txt);;Todos (*.*)", "TXT da EFD ICMS/IPI")
        ac = QHBoxLayout()
        ac.addStretch(1)
        ac.addWidget(self.botao("Conferir", self.conferir, secundario=True, largura=110))
        ac.addWidget(self.botao("Gerar TXT corrigido", self.executar, largura=180))
        self.lay.addLayout(ac)
        self.tab = _tabela(["Linha", "Antes", "Depois", "Registro"])
        self.tab.hide()
        self.lay.addWidget(self.tab, 1)
        self.area_resultado()
        self.lbl_status.setText("Selecione o TXT da EFD.")

    def conferir(self) -> None:
        from fiscal import corrigir_0200
        origem = self.efd.texto()
        if not origem:
            QMessageBox.critical(self, "Arquivo", "Selecione o TXT da EFD.")
            return
        self.rodar(lambda: corrigir_0200.alteracoes(origem), self._conferido, "Lendo os registros 0200…")

    def _conferido(self, r) -> None:
        dados, mudancas = r
        t = self.tab
        t.setRowCount(len(mudancas))
        for i, (n, antes, depois, linha) in enumerate(mudancas):
            for c, v in enumerate((n, antes, depois, linha)):
                t.setItem(i, c, _cell(v, "parcial" if c == 2 else "ignorado"))
        _ajustar_colunas(t, largura_max=520)
        t.setVisible(bool(mudancas))
        self.lbl_status.setText(f"{dados['registros_0200']} registro(s) 0200 · {dados['registros_corrigidos']} com "
                                "hífen no código do item (veja abaixo)." if mudancas else
                                f"{dados['registros_0200']} registro(s) 0200 · nenhum com hífen no campo 4.")

    def executar(self) -> None:
        from fiscal import corrigir_0200
        origem = self.efd.texto()
        if not origem:
            QMessageBox.critical(self, "Arquivo", "Selecione o TXT da EFD.")
            return
        destino = self.destino(Path(origem).stem + "_0200_corrigido.txt", [origem], "Texto (*.txt)")
        if not destino:
            return
        if os.path.exists(destino):
            QMessageBox.critical(self, "Destino", "Já existe um arquivo com esse nome. Escolha outro nome.")
            return

        def concluir(d):
            msg = (f"{d['registros_corrigidos']} de {d['registros_0200']} registro(s) 0200 corrigido(s). "
                   f"Codificação preservada ({d['codificacao']}).")
            self.concluido("Corrigir 0200", destino, msg, {"total": d["registros_0200"],
                                                           "conformes": d["registros_0200"] - d["registros_corrigidos"],
                                                           "revisao": d["registros_corrigidos"]})
        self.rodar(lambda: corrigir_0200.gerar(origem, destino), concluir, "Gerando o TXT corrigido…")


class PainelExtraApuracao(Ferramenta):
    COLS = [("chave", "Chave"), ("nota", "Nota"), ("ajuste", "Ajuste (dif. não declarada)"),
            ("total_tabela", "Total tabela"), ("total_efd", "Total EFD (C100)"), ("status", "Status"),
            ("alerta", "Alerta")]

    def __init__(self, parent=None):
        super().__init__("Extra Apuração C195/C197", "Inclui 0460 ANTEC, C195 e C197 por nota a partir da tabela de "
                         "notas (CHAVE DE ACESSO, VALOR TOTAL DA NOTA FISCAL e DIFERENÇA NÃO DECLARADA) e recalcula "
                         "0990, C990, 9900, 9990 e 9999. Não recalcula o bloco E. A assinatura antiga é retirada: "
                         "valide e assine novamente no PVA.", parent)
        self.efd = self.arquivo("EFD (TXT)", "Texto (*.txt);;Todos (*.*)", "TXT da EFD ICMS/IPI")
        self.tabela = self.arquivo("Notas e valores", "Planilha (*.xlsx *.csv);;Todos (*.*)",
                                   "XLSX (primeira aba) ou CSV com as três colunas")
        linha = QHBoxLayout()
        linha.addWidget(texto_mudo("Código de ajuste do C197 (confira a aplicação à UF e ao período)"))
        self.codigo = QLineEdit("AP70000200")
        self.codigo.setFixedWidth(140)
        linha.addWidget(self.codigo)
        linha.addStretch(1)
        linha.addWidget(self.botao("Conferir notas e valores", self.conferir, secundario=True, largura=200))
        linha.addWidget(self.botao("Gerar EFD ajustada + conferência CSV", self.executar, largura=280))
        self.lay.addLayout(linha)
        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {"notas": Indicador("Notas na tabela"), "incluir": Indicador("A incluir"),
                    "total": Indicador("Total dos ajustes"), "fora": Indicador("Não localizadas / bloqueios")}
        for i in self.ind.values():
            kp.addWidget(i, 1)
        self.lay.addLayout(kp)
        self.tab = _tabela([t for _, t in self.COLS])
        self.lay.addWidget(self.tab, 1)
        self.area_resultado()
        self.lbl_status.setText("Selecione a EFD e a tabela de notas e confira antes de gerar.")

    def _entradas(self):
        efd_, tab = self.efd.texto(), self.tabela.texto()
        if not efd_ or not tab:
            QMessageBox.critical(self, "Arquivos", "Selecione a EFD e a tabela de notas.")
            return None
        return efd_, tab, self.codigo.text().strip().upper()

    def conferir(self) -> None:
        from fiscal import extra_apuracao
        e = self._entradas()
        if e:
            self.rodar(lambda: extra_apuracao.analisar(*e), self._mostrar, "Conferindo notas e valores…")

    def _mostrar(self, dados) -> None:
        rel = dados["relatorio"]
        t = self.tab
        t.setRowCount(len(rel))
        cor = {"INCLUIR": "conciliado", "JÁ EXISTENTE": "ignorado", "SEM VALOR DE AJUSTE": "ignorado",
               "NÃO LOCALIZADA": "parcial"}
        for i, r in enumerate(rel):
            st = cor.get(r["status"], "pendente")
            for c, (k, _) in enumerate(self.COLS):
                t.setItem(i, c, _cell(r.get(k, ""), st if k == "status" else ("parcial" if k == "alerta" and r.get(k)
                                                                              else "ignorado"),
                                      negrito=k == "status"))
        _ajustar_colunas(t, largura_max=420)                 # a chave tem 44 dígitos
        fora = sum(1 for r in rel if r["status"] not in ("INCLUIR", "JÁ EXISTENTE", "SEM VALOR DE AJUSTE"))
        self.ind["notas"].definir(len(rel))
        self.ind["incluir"].definir(dados["incluidas"])
        self.ind["total"].definir("R$ " + format(dados["total"], ",.2f").replace(",", "X").replace(".", ",")
                                  .replace("X", "."))
        self.ind["fora"].definir(fora, ruim=dados["bloqueado"])
        self.lbl_status.setText("Há duplicidades ou conflitos que impedem a geração (status em vermelho)."
                                if dados["bloqueado"] else
                                f"Conferência concluída — {dados['incluidas']} nota(s) a incluir.")
        return dados

    def executar(self) -> None:
        from fiscal import extra_apuracao
        e = self._entradas()
        if not e:
            return
        destino = self.destino(Path(e[0]).stem + "_ajustada.txt", [e[0], e[1]], "Texto (*.txt)")
        if not destino:
            return

        def concluir(dados):
            self._mostrar(dados)
            pend = [f"{r['nota'] or r['chave']}: {r['status']}" + (f" — {r['alerta']}" if r["alerta"] else "")
                    for r in dados["relatorio"] if r["status"] != "INCLUIR" or r["alerta"]]
            total = format(dados["total"], ",.2f").replace(",", "X").replace(".", ",").replace("X", ".")
            self.concluido("Extra Apuração C195/C197", destino,
                           f"{dados['incluidas']} nota(s) ajustada(s), total R$ {total}. Conferência salva ao lado "
                           "do TXT (_conferencia.csv). Valide e assine no PVA.",
                           {"total": len(dados["relatorio"]), "conformes": dados["incluidas"],
                            "revisao": len(pend), "pendencias": pend})
        self.rodar(lambda: extra_apuracao.gerar(*e[:2], destino, e[2]), concluir, "Gerando a EFD ajustada…")


# ─────────────────────────────────────────────────────────────────────────────
# Gerador C170 · Escrituração EFD (gerar, revisar/editar, salvar)
# ─────────────────────────────────────────────────────────────────────────────
class _Editor(QPlainTextEdit):
    def __init__(self):
        super().__init__()
        self.setLineWrapMode(QPlainTextEdit.LineWrapMode.NoWrap)
        f = QFont("Consolas")
        f.setPointSize(10)
        self.setFont(f)
        self.setPlaceholderText("Os registros gerados aparecem aqui para revisão e edição.")


class PainelC170(Ferramenta):
    def __init__(self, parent=None):
        super().__init__("Gerador C170", "Gera os registros C170 a partir do CSV da SEFAZ. Revise ou edite as linhas antes "
                         "de salvar o TXT.", parent)
        self.gerada = None
        self.csv = self.arquivo("CSV da SEFAZ", "CSV (*.csv)")
        g = QHBoxLayout()
        self.cst, self.cfop, self.ex = QLineEdit(), QLineEdit(), QLineEdit()
        for ed, rot, ph, w in ((self.cst, "CST padrão", "3 dígitos", 110), (self.cfop, "CFOP padrão", "4 dígitos", 110),
                               (self.ex, "Exceções por item", "5=210/2652; 8=060/1403", 0)):
            g.addWidget(rotulo(rot))
            ed.setPlaceholderText(ph)
            ed.setFixedHeight(32)
            if w:
                ed.setFixedWidth(w)
            g.addWidget(ed, 0 if w else 1)
        self.lay.addLayout(g)
        ac = QHBoxLayout()
        self.lbl_status = texto_mudo("Selecione o CSV e informe CST e CFOP.")
        ac.addWidget(self.lbl_status, 1)
        ac.addWidget(self.botao("Salvar TXT editado", self.salvar, secundario=True))
        ac.addWidget(self.botao("Gerar / visualizar", self.gerar))
        self.lay.addLayout(ac)
        self.texto = _Editor()
        self.lay.addWidget(self.texto, 1)
        self.lay.addWidget(texto_mudo("TXT somente com C170. Confira C100, C190, cadastros e valide no PVA."))

    def _config(self):
        return self.csv.texto(), self.cst.text().strip(), self.cfop.text().strip(), self.ex.text()

    def gerar(self) -> None:
        origem, cst, cfop, ex = self._config()
        if self.texto.toPlainText().strip() and QMessageBox.question(
                self, "Gerar visualização", "Gerar novamente substitui o conteúdo atual, inclusive edições. Continuar?") \
                != QMessageBox.StandardButton.Yes:
            return
        try:
            if not origem:
                raise ValueError("Selecione o CSV da SEFAZ.")
            linhas = c170.preparar(origem, cst, cfop, ex)
        except Exception as e:                       # noqa: BLE001
            QMessageBox.critical(self, "Gerador C170", str(e))
            return
        self.texto.setPlainText("\n".join(linhas))
        self.gerada = self._config()
        self.lbl_status.setText(f"{len(linhas)} linhas geradas. Revise, edite se necessário e salve.")

    def salvar(self) -> None:
        if self.gerada is None:
            QMessageBox.critical(self, "Gerador C170", "Gere a visualização primeiro.")
            return
        if self._config() != self.gerada:
            QMessageBox.critical(self, "Gerador C170", "O CSV ou os critérios mudaram após gerar. Gere novamente antes de salvar.")
            return
        texto = self.texto.toPlainText()
        try:
            c170.validar_linhas(texto)
        except Exception as e:                       # noqa: BLE001
            QMessageBox.critical(self, "Revisar linhas", str(e))
            return
        destino = self.destino("Registros_C170.txt", [self.csv.texto()], "Texto (*.txt)")
        if destino:
            self.rodar(lambda: c170.salvar_texto(texto, destino),
                       lambda n: self.lbl_status.setText(f"{n} linhas salvas em {destino}. Confira C100, C190 e PVA."),
                       "Salvando TXT…")


class PainelEFD(Ferramenta):
    MOV = ["0 - Sim", "1 - Não"]
    PG = ["0 - À vista", "1 - A prazo", "2 - Outros", "9 - Sem pagamento"]
    FRETE = ["0 - Emitente", "1 - Destinatário", "2 - Terceiros", "3 - Próprio emitente", "4 - Próprio destinatário",
             "9 - Sem frete"]

    def __init__(self, parent=None):
        super().__init__("Escrituração EFD", "Entrada de NF-e modelo 55: gera os registros 0200, C100, C170 e C190 a "
                         "partir do XML para revisão. Não é uma EFD completa — valide no PVA.", parent)
        self.gerada = None
        self.xml = self.arquivo("XML da NF-e", "XML (*.xml)")
        self.xml._campo.textChanged.connect(self._sugerir)
        g = QGridLayout()
        g.setHorizontalSpacing(10)
        self.ed = {}
        for i, (k, rot, ph) in enumerate((("data", "Entrada", "DDMMAAAA"), ("part", "Participante 0150", ""),
                                          ("tipo", "Tipo item", ""), ("cst", "CST ICMS", ""), ("cfop", "CFOP", ""),
                                          ("aliq", "Alíq. C190", ""))):
            e = QLineEdit()
            e.setPlaceholderText(ph)
            e.setFixedHeight(32)
            self.ed[k] = e
            g.addWidget(rotulo(rot), 0, i)
            g.addWidget(e, 1, i)
        self.cb = {}
        for i, (k, rot, vals) in enumerate((("mov", "Movimentação física", self.MOV), ("pg", "Pagamento C100", self.PG),
                                            ("frete", "Frete C100", self.FRETE))):
            c = QComboBox()
            c.addItem("")
            c.addItems(vals)
            self.cb[k] = c
            g.addWidget(rotulo(rot), 2, i * 2, 1, 2)
            g.addWidget(c, 3, i * 2, 1, 2)
        self.ed["ex"] = QLineEdit()
        self.ed["ex"].setPlaceholderText("Exceções por item (ex.: 5=210/2652)")
        self.ed["ex"].setFixedHeight(32)
        g.addWidget(self.ed["ex"], 4, 0, 1, 6)
        self.lay.addLayout(g)
        self.aceito = QCheckBox("Confirmo o modelo sem crédito de ICMS, ST e IPI: bases e impostos serão preenchidos com zero.")
        self.lay.addWidget(self.aceito)
        ac = QHBoxLayout()
        self.lbl_status = texto_mudo("Informe os campos e selecione o XML.")
        ac.addWidget(self.lbl_status, 1)
        ac.addWidget(self.botao("Salvar TXT revisado", self.salvar, secundario=True))
        ac.addWidget(self.botao("Gerar registros / visualizar", self.gerar))
        self.lay.addLayout(ac)
        self.texto = _Editor()
        self.lay.addWidget(self.texto, 1)

    def _sugerir(self, caminho: str) -> None:
        if caminho and not self.ed["part"].text():
            self.ed["part"].setText(resultados.sugerir_participante(caminho))

    def _config(self):
        return (self.xml.texto(), *(e.text().strip() for e in self.ed.values()),
                *(c.currentText() for c in self.cb.values()), self.aceito.isChecked())

    def gerar(self) -> None:
        if self.texto.toPlainText().strip() and QMessageBox.question(
                self, "Gerar novamente", "A visualização atual e suas edições serão substituídas. Continuar?") \
                != QMessageBox.StandardButton.Yes:
            return
        e, c = self.ed, self.cb
        try:
            if not self.xml.texto():
                raise ValueError("Selecione o XML da NF-e.")
            if not self.aceito.isChecked():
                raise ValueError("Confirme o modelo de preenchimento sem crédito antes de gerar.")
            if not (c["mov"].currentText() and c["pg"].currentText() and c["frete"].currentText()):
                raise ValueError("Selecione movimentação física, pagamento e frete.")
            registros, info = efd.gerar(self.xml.texto(), e["data"].text().strip(), e["part"].text().strip(),
                                        e["tipo"].text().strip(), e["cst"].text().strip(), e["cfop"].text().strip(),
                                        e["aliq"].text().strip(), c["mov"].currentText()[0], e["ex"].text(),
                                        c["pg"].currentText()[0], c["frete"].currentText()[0])
        except Exception as ex:                      # noqa: BLE001
            QMessageBox.critical(self, "Escrituração EFD", str(ex))
            return
        self.texto.setPlainText("\n".join(registros))
        self.gerada = self._config()
        self.lbl_status.setText(f"{info['itens']} itens, {info['cadastros']} cadastros; NF R$ {info['documento']}; "
                                f"ICMS desonerado R$ {info['icms_deson']}. Confira e edite os registros.")

    def salvar(self) -> None:
        if self.gerada is None:
            QMessageBox.critical(self, "Escrituração EFD", "Gere os registros primeiro.")
            return
        if self._config() != self.gerada:
            QMessageBox.critical(self, "Escrituração EFD", "Os parâmetros mudaram. Gere novamente antes de salvar.")
            return
        texto = self.texto.toPlainText()
        destino = self.destino("Escrituracao_EFD_registros.txt", [self.xml.texto()], "Texto (*.txt)")
        if destino:
            self.rodar(lambda: efd.salvar(texto, destino),
                       lambda n: self.lbl_status.setText(f"{n} registros salvos em {destino}. Revise o enquadramento "
                                                         "fiscal e valide no PVA."), "Salvando TXT…")


# ─────────────────────────────────────────────────────────────────────────────
# Dashboard SF1
# ─────────────────────────────────────────────────────────────────────────────
class Barras(QWidget):
    """Gráfico de barras simples, nas cores do tema; clicar numa barra emite o índice."""
    clicada = pyqtSignal(int)

    def __init__(self, titulo: str, rotulo_x=lambda k: k, parent=None):
        super().__init__(parent)
        self.titulo, self.rotulo_x = titulo, rotulo_x
        self.dados: list[tuple[str, int]] = []
        self.marcada: int | None = None
        self.setMinimumHeight(170)
        self.setCursor(Qt.CursorShape.PointingHandCursor)

    def definir(self, dados) -> None:
        self.dados, self.marcada = list(dados), None
        self.update()

    def _area(self):
        return QRectF(12, 46, max(10, self.width() - 24), max(10, self.height() - 72))   # espaço para os números

    def paintEvent(self, _ev):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setPen(QColor(COLORS["TEXTO"]))
        f = p.font()
        f.setBold(True)
        p.setFont(f)
        p.drawText(12, 18, self.titulo)
        f.setBold(False)
        f.setPointSize(8)
        p.setFont(f)
        a = self._area()
        if not self.dados:
            p.setPen(QColor(COLORS["TEXTO_DES"]))
            p.drawText(a, Qt.AlignmentFlag.AlignCenter, "Sem dados no filtro")
            return
        maior = max(v for _, v in self.dados) or 1
        n = len(self.dados)
        larg = a.width() / n
        mostra_rotulo = max(1, round(n / 16))
        for i, (k, v) in enumerate(self.dados):
            h = a.height() * v / maior
            x = a.left() + i * larg + larg * 0.15
            cor = COLORS["ACENTO"] if self.marcada in (None, i) else COLORS["BORDA2"]
            p.fillRect(QRectF(x, a.bottom() - h, larg * 0.7, h), QColor(cor))
            p.setPen(QColor(COLORS["TEXTO_SEC"]))
            if n <= 12 and v:
                p.drawText(QRectF(x - 10, a.bottom() - h - 14, larg * 0.7 + 20, 12), Qt.AlignmentFlag.AlignCenter, str(v))
            if i % mostra_rotulo == 0:
                p.drawText(QRectF(x - 14, a.bottom() + 4, larg * 0.7 + 28, 14), Qt.AlignmentFlag.AlignCenter,
                           self.rotulo_x(k))

    def mousePressEvent(self, ev):
        if not self.dados:
            return
        a = self._area()
        i = int((ev.position().x() - a.left()) / (a.width() / len(self.dados)))
        if 0 <= i < len(self.dados):
            self.marcada = i
            self.update()
            self.clicada.emit(i)


class PainelSF1(Ferramenta):
    def __init__(self, parent=None):
        super().__init__("Dashboard SF1 — Classificações", "Importe a exportação SF1 (CSV) para acompanhar as notas por "
                         "dia, filial e responsável. O autor da classificação só aparece quando vem informado no CSV.", parent)
        self.mapa: dict[str, int] = {}
        self.dia = None
        f = QHBoxLayout()
        f.setSpacing(6)
        self.cb_arq, self.cb_mes, self.cb_resp, self.cb_fil, self.cb_esp = (QComboBox() for _ in range(5))
        for rot, cb, w in (("Arquivo importado", self.cb_arq, 320), ("Mês/ano", self.cb_mes, 110),
                           ("Responsável", self.cb_resp, 140), ("Filial", self.cb_fil, 100), ("Espécie", self.cb_esp, 90)):
            f.addWidget(rotulo(rot))
            cb.setMinimumWidth(w)
            f.addWidget(cb)
        f.addStretch(1)
        self.lay.addLayout(f)
        self.cb_arq.currentIndexChanged.connect(self._ajustar)
        self.cb_resp.currentIndexChanged.connect(self._ajustar)
        for cb in (self.cb_mes, self.cb_fil, self.cb_esp):
            cb.currentIndexChanged.connect(self.atualizar)
        ac = QHBoxLayout()
        self.lbl_status = texto_mudo("Importe ou selecione um arquivo SF1.")
        ac.addWidget(self.lbl_status, 1)
        ac.addWidget(self.botao("Filiais e responsáveis", self.responsaveis, secundario=True))
        ac.addWidget(self.botao("Exportar CSV filtrado", self.exportar, secundario=True))
        ac.addWidget(self.botao("Importar CSV SF1", self.importar))
        self.lay.addLayout(ac)
        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {"total": Indicador("Notas"), "filiais": Indicador("Filiais"), "especies": Indicador("Espécies"),
                    "invalidos": Indicador("Sem data/hora")}
        for w in self.ind.values():
            kp.addWidget(w, 1)
        self.lay.addLayout(kp)
        gr = QHBoxLayout()
        self.g_dias = Barras("Notas por dia — clique para detalhar", lambda d: d[8:10])
        self.g_fil = Barras("Notas por filial (top 10)", lambda f: f[-3:])
        for g in (self.g_dias, self.g_fil):
            box = QFrame()
            box.setObjectName("card")
            bl = QVBoxLayout(box)
            bl.setContentsMargins(4, 4, 4, 4)
            bl.addWidget(g)
            gr.addWidget(box, 1)
        self.g_dias.clicada.connect(self._clique_dia)
        self.lay.addLayout(gr)
        self.lbl_horas = texto_mudo()
        self.lay.addWidget(self.lbl_horas)
        self.tabela = _tabela(["Filial", "Número", "Série", "Dt. Receb.", "Hora", "Espécie", "Chave NF-e", "Responsável",
                               "Classificado por (CSV)", "44 dígitos?"])
        self.lay.addWidget(self.tabela, 1)
        QTimer.singleShot(0, self.recarregar)

    def _id(self):
        return self.mapa.get(self.cb_arq.currentText())

    def _filtro(self):
        return dict(filial=self.cb_fil.currentText() or "Todas", especie=self.cb_esp.currentText() or "Todas",
                    mes=self.cb_mes.currentText() or "Todos", responsavel=self.cb_resp.currentText() or "Todos")

    def recarregar(self, selecionar=None) -> None:
        try:
            regs = sf1.importacoes()
            resp = sorted({r[1] for r in sf1.cadastro_responsaveis()})
        except Exception as e:                       # noqa: BLE001
            self.lbl_status.setText(f"Banco do SF1 indisponível: {e}")
            return
        self.mapa = {f"{r[0]} | {r[1]} | {r[2]} | {r[3]:,} notas".replace(",", "."): r[0] for r in regs}
        atual = self.cb_arq.currentText()
        for cb in (self.cb_arq, self.cb_resp):
            cb.blockSignals(True)
        self.cb_arq.clear()
        self.cb_arq.addItems(list(self.mapa))
        if selecionar is not None:
            self.cb_arq.setCurrentText(next((k for k, v in self.mapa.items() if v == selecionar), ""))
        elif atual in self.mapa:
            self.cb_arq.setCurrentText(atual)
        r_atual = self.cb_resp.currentText()
        self.cb_resp.clear()
        self.cb_resp.addItems(["Todos", *resp])
        self.cb_resp.setCurrentText(r_atual if r_atual in resp else "Todos")
        for cb in (self.cb_arq, self.cb_resp):
            cb.blockSignals(False)
        self._ajustar()

    def _ajustar(self, *_):
        ident = self._id()
        if not ident:
            return
        filiais, especies, meses = sf1.filtros(ident, self.cb_resp.currentText() or "Todos")
        for cb, vals, padrao in ((self.cb_fil, filiais, "Todas"), (self.cb_esp, especies, "Todas"), (self.cb_mes, meses, "Todos")):
            atual = cb.currentText()
            cb.blockSignals(True)
            cb.clear()
            cb.addItems([padrao, *vals])
            cb.setCurrentText(atual if atual in vals else padrao)
            cb.blockSignals(False)
        self.atualizar()

    def atualizar(self, *_):
        ident = self._id()
        if not ident:
            return
        r = sf1.resumo(ident, **self._filtro())
        self.lbl_status.setText(f"{r['total']:,} notas no filtro. Responsável: {self.cb_resp.currentText()}.".replace(",", "."))
        for k, v in (("total", r["total"]), ("filiais", len(r["por_filial"])), ("especies", len(r["por_especie"])),
                     ("invalidos", r["sem_data_hora"])):
            self.ind[k].definir(f"{v:,}".replace(",", "."), ruim=(k == "invalidos" and v > 0))
        self.lbl_horas.setText(resultados.principais_horarios(r["por_hora"]))
        self.dia = None
        self.g_dias.definir(resultados.dias_do_grafico(dict(r["por_dia"]), self.cb_mes.currentText()))
        self.g_fil.definir(r["por_filial"][:10])
        self._preencher()

    def _clique_dia(self, i: int) -> None:
        dia, q = self.g_dias.dados[i]
        self.dia = dia
        self.lbl_status.setText(f"Dia {dia[8:10]}/{dia[5:7]}/{dia[:4]}: {q:,} notas".replace(",", "."))
        self._preencher()

    def _preencher(self) -> None:
        linhas = sf1.notas(self._id(), dia=self.dia, limite=500, **self._filtro())
        t = self.tabela
        t.setRowCount(len(linhas))
        for i, row in enumerate(linhas):
            ok = bool(row[-1])
            for c, v in enumerate([*row[:-1], "Sim" if ok else "Verificar"]):
                t.setItem(i, c, _cell("" if v is None else str(v), "conciliado" if ok else "pendente", negrito=(c == 9)))
        _ajustar_colunas(t, largura_max=340)

    def importar(self) -> None:
        caminho, _ = QFileDialog.getOpenFileName(self, "Exportação SF1", "", "CSV (*.csv)")
        if not caminho:
            return

        def concluir(r):
            ident, total, invalidos = r
            self.recarregar(selecionar=ident)
            ignoradas = sf1.estatisticas_importacao(ident)[2]
            self.lbl_status.setText(f"Importação concluída: {total} notas; {invalidos} sem data/hora válida; "
                                    f"{ignoradas} linhas de outras filiais ignoradas.")
            try:
                historico.registrar("Dashboard SF1", caminho, f"{total} notas importadas", total=total,
                                    conformes=total - invalidos, divergencias=invalidos)
            except Exception:                        # noqa: BLE001
                pass

        self.rodar(lambda: sf1.importar(caminho), concluir, "Importando SF1 para o banco local…")

    def exportar(self) -> None:
        ident = self._id()
        if not ident:
            QMessageBox.warning(self, "SF1", "Importe ou selecione um arquivo.")
            return
        destino = self.destino("Relatorio_SF1_Filtrado.csv", [], "CSV (*.csv)")
        if destino:
            sf1.exportar_csv(destino, ident, **self._filtro())
            self.lbl_status.setText(f"Relatório exportado com todos os registros filtrados: {destino}")

    def responsaveis(self) -> None:
        dlg = QDialog(self)
        dlg.setWindowTitle("Filiais e responsáveis — Prisma")
        dlg.resize(420, 500)
        lay = QVBoxLayout(dlg)
        lay.setContentsMargins(20, 16, 20, 16)
        lay.addWidget(texto_mudo("Vínculo por filial; não comprova autoria da classificação."))
        t = _tabela(["Filial", "Responsável"])
        regs = sf1.cadastro_responsaveis()
        t.setRowCount(len(regs))
        for i, (f, r) in enumerate(regs):
            t.setItem(i, 0, _cell(str(f), "ignorado"))
            t.setItem(i, 1, _cell(str(r), "ignorado"))
        _ajustar_colunas(t)
        lay.addWidget(t, 1)
        b = QPushButton("Fechar")
        b.clicked.connect(dlg.accept)
        lay.addWidget(b, 0, Qt.AlignmentFlag.AlignRight)
        dlg.exec()


# ─────────────────────────────────────────────────────────────────────────────
# Histórico e pendências
# ─────────────────────────────────────────────────────────────────────────────
class PainelHistorico(Ferramenta):
    def __init__(self, parent=None):
        super().__init__("Histórico e pendências", "Execuções das ferramentas fiscais e acompanhamento das correções. "
                         "Os dados ficam neste computador.", parent)
        f = QHBoxLayout()
        self.cb_per = QComboBox()
        self.cb_per.addItems(["Todos", "30 dias", "90 dias"])
        self.cb_fil = QComboBox()
        self.cb_fil.addItem("Todas")
        for rot, cb in (("Período", self.cb_per), ("Filial", self.cb_fil)):
            f.addWidget(rotulo(rot))
            cb.setMinimumWidth(130)
            cb.currentIndexChanged.connect(self.atualizar)
            f.addWidget(cb)
        f.addStretch(1)
        f.addWidget(self.botao("Exportar CSV", self.exportar, secundario=True))
        f.addWidget(self.botao("Atualizar", self.atualizar, secundario=True))
        self.lay.addLayout(f)
        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {"execucoes": Indicador("Execuções"), "analisados": Indicador("Analisados"),
                    "conformes": Indicador("Conformes"), "divergencias": Indicador("Divergências"),
                    "alertas": Indicador("Alertas"), "abertas": Indicador("Pendências abertas")}
        for w in self.ind.values():
            kp.addWidget(w, 1)
        self.lay.addLayout(kp)
        self.lay.addWidget(_label_secao("Execuções"))
        self.t_exec = _tabela(["Data", "Módulo", "Filial", "Analisados", "Divergências", "Relatório"])
        self.lay.addWidget(self.t_exec, 1)
        self.lay.addWidget(_label_secao("Pendências"))
        self.t_pend = _tabela(["ID", "Módulo", "Filial", "Status", "Observação", "Descrição"])
        self.lay.addWidget(self.t_pend, 1)
        ed = QHBoxLayout()
        self.cb_status = QComboBox()
        self.cb_status.addItems(list(historico.STATUS))
        self.cb_status.setCurrentText("Em análise")
        self.nota = QLineEdit()
        self.nota.setPlaceholderText("Observação")
        self.nota.setFixedHeight(34)
        ed.addWidget(rotulo("Pendência selecionada"))
        ed.addWidget(self.cb_status)
        ed.addWidget(self.nota, 1)
        ed.addWidget(self.botao("Atualizar pendência", self.salvar))
        self.lay.addLayout(ed)
        self._pend: list = []

    def atualizar(self, *_):
        try:
            filiais = ["Todas", *historico.filiais()]
            atual = self.cb_fil.currentText()
            self.cb_fil.blockSignals(True)
            self.cb_fil.clear()
            self.cb_fil.addItems(filiais)
            self.cb_fil.setCurrentText(atual if atual in filiais else "Todas")
            self.cb_fil.blockSignals(False)
            per, fil = self.cb_per.currentText(), self.cb_fil.currentText()
            dados, self._pend = historico.listar(per, fil), historico.pendencias(per, fil)
        except Exception as e:                       # noqa: BLE001
            QMessageBox.critical(self, "Histórico", str(e))
            return
        m = resultados.metricas_historico(dados, self._pend)
        for k, w in self.ind.items():
            w.definir(f"{m[k]:,}".replace(",", "."), ruim=(k in ("divergencias", "abertas") and m[k] > 0))
        t = self.t_exec
        t.setRowCount(len(dados))
        for i, r in enumerate(dados):
            st = "pendente" if r[8] else "conciliado"
            for c, v in enumerate([r[1], r[2], r[5], r[6], r[8], Path(r[3] or "").name]):
                t.setItem(i, c, _cell(str(v), st))
        _ajustar_colunas(t, largura_max=360)
        t = self.t_pend
        t.setRowCount(len(self._pend))
        cor = {"Aberta": "pendente", "Em análise": "parcial", "Corrigida": "conciliado", "Descartada": "ignorado"}
        for i, r in enumerate(self._pend):
            for c, v in enumerate([r[0], r[1], r[3], r[4], r[5] or "", r[2]]):
                it = _cell(str(v), cor.get(r[4], "pendente"), negrito=(c == 3))
                if c == 5:
                    it.setToolTip(str(v))
                t.setItem(i, c, it)
        _ajustar_colunas(t, largura_max=360)

    def salvar(self) -> None:
        linhas = self.t_pend.selectionModel().selectedRows()
        if not linhas:
            QMessageBox.information(self, "Pendência", "Selecione uma pendência.")
            return
        historico.atualizar(int(self._pend[linhas[0].row()][0]), self.cb_status.currentText(), self.nota.text())
        self.nota.clear()
        self.atualizar()

    def exportar(self) -> None:
        destino = self.destino("Historico_Fiscal.csv", [], "CSV (*.csv)")
        if destino:
            resultados.exportar_historico_csv(historico.listar(self.cb_per.currentText(), self.cb_fil.currentText()), destino)
            QMessageBox.information(self, "Exportação", "Histórico exportado.")


# ─────────────────────────────────────────────────────────────────────────────
# Tela
# ─────────────────────────────────────────────────────────────────────────────
class TelaCentralFiscal(QWidget):
    voltar = pyqtSignal()
    FERRAMENTAS = ["Dashboard SF1", "Legado x Protheus", "Compara TES", "Contas de despesas", "Devolução",
                   "Conversor CSV", "Gerador C170", "Escrituração EFD", "Corrigir 0200",
                   "Extra Apuração C195/C197", "Histórico"]

    def __init__(self, parent=None):
        super().__init__(parent)
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(10)
        raiz.addLayout(cabecalho("Central Fiscal", "SF1, Legado x Protheus, TES, contas de despesas, devolução, "
                                 "conversor do Monitor de CT-e, C170, EFD, 0200, C195/C197 e histórico", self.voltar.emit))
        corpo = QHBoxLayout()
        corpo.setSpacing(16)
        self.menu = QListWidget()
        self.menu.setFixedWidth(210)
        self.menu.addItems(self.FERRAMENTAS)
        self.menu.setObjectName("menu_lateral")
        corpo.addWidget(self.menu)
        self.pilha = QStackedWidget()
        self.paineis: dict[str, QWidget] = {}
        corpo.addWidget(self.pilha, 1)
        raiz.addLayout(corpo, 1)
        self.menu.currentRowChanged.connect(self._abrir)
        self.menu.setCurrentRow(0)

    def _painel(self, nome: str) -> QWidget:
        if nome not in self.paineis:                 # cada ferramenta é montada na primeira vez que é aberta
            if nome == "Legado x Protheus":
                from ui_qt.conferencia import TelaConferencia
                p = TelaConferencia(embutida=True)
            else:
                p = {"Dashboard SF1": PainelSF1, "Compara TES": PainelTES, "Contas de despesas": PainelDespesas,
                     "Devolução": PainelDevolucao, "Conversor CSV": PainelConversor, "Gerador C170": PainelC170,
                     "Escrituração EFD": PainelEFD, "Corrigir 0200": PainelCorrigir0200,
                     "Extra Apuração C195/C197": PainelExtraApuracao, "Histórico": PainelHistorico}[nome]()
            self.paineis[nome] = p
            self.pilha.addWidget(p)
        return self.paineis[nome]

    def _abrir(self, linha: int) -> None:
        if linha < 0:
            return
        nome = self.FERRAMENTAS[linha]
        p = self._painel(nome)
        self.pilha.setCurrentWidget(p)
        if nome == "Histórico":
            p.atualizar()                            # reflete as execuções feitas nas outras ferramentas

    def abrir(self, nome: str) -> QWidget:
        self.menu.setCurrentRow(self.FERRAMENTAS.index(nome))
        return self.paineis[nome]
