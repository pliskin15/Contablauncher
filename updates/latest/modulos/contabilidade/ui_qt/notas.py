"""
ui_qt/notas.py — Notas Fiscais em PyQt6, no padrão das telas do Prisma.

Duas ferramentas, como no painel antigo (agora em guias internas):
    Pendentes  — notas da tabela de comparação que não estão na base (notas/regras_pendentes.py)
    Em atraso  — autorizadas com 60 a 90 dias de emissão: planilha reduzida e envio por e-mail
                 (notas/regras_atraso.py)
A tela passa a mostrar o resultado em tabela (com busca), além de exportar/gerar a planilha.
"""
from __future__ import annotations

import os
from typing import Callable

from PyQt6.QtCore import QTimer, pyqtSignal
from PyQt6.QtWidgets import (
    QFileDialog, QFrame, QGroupBox, QHBoxLayout, QLabel, QLineEdit, QMessageBox, QTabWidget, QVBoxLayout, QWidget,
)

from compartilhado.conciliacao.tela_base import SeletorArquivo
from compartilhado.conciliacao.tela_comum import _ajustar_colunas, _btn, _cell, _label_secao, _tabela
from notas import regras_atraso as ra
from notas import regras_pendentes as rp
from ui_qt.comum import DIREITA, Indicador, Tarefa, abrir_no_windows, brl, cabecalho, rotulo, texto_mudo


def _txt(v) -> str:
    if v is None or (isinstance(v, float) and v != v):
        return ""
    if hasattr(v, "strftime"):
        return v.strftime("%d/%m/%Y")
    return str(v)


def _num(v):
    try:
        return float(str(v).replace(",", ".")) if not isinstance(v, (int, float)) else float(v)
    except (TypeError, ValueError):
        return None


# ─────────────────────────────────────────────────────────────────────────────
# Pendentes
# ─────────────────────────────────────────────────────────────────────────────
class PainelPendentes(QWidget):
    def __init__(self, comparar: Callable | None = None, parent=None):
        super().__init__(parent)
        self._comparar = comparar or rp.comparar_tabelas
        self._tarefa: Tarefa | None = None
        self.res: dict | None = None
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(0, 12, 0, 0)
        raiz.setSpacing(10)
        grp = QGroupBox("Tabelas")
        gl = QVBoxLayout(grp)
        gl.setContentsMargins(14, 16, 14, 12)
        gl.setSpacing(6)
        self.arq_base = SeletorArquivo("Base", "Planilhas (*.csv *.xlsx *.xls);;Todos (*.*)")
        self.arq_base._campo.setPlaceholderText("Tabela base (CSV ou Excel) — colunas NOTA / SERIE / EMISSAO")
        self.arq_comp = SeletorArquivo("Comparação", "Excel (*.xlsx *.xls);;Todos (*.*)")
        self.arq_comp._campo.setPlaceholderText("Tabela de comparação (Excel) — Num NF / Série NF / Data Emissão")
        for a in (self.arq_base, self.arq_comp):
            a._campo.textChanged.connect(self._atualizar_botoes)
            gl.addWidget(a)
        ac = QHBoxLayout()
        self.lbl_status = texto_mudo("Mostra as notas da comparação que não estão na base (número + série + emissão).")
        ac.addWidget(self.lbl_status, 1)
        self.btn_exportar = _btn("Exportar Excel", largura=130)
        self.btn_exportar.setObjectName("btn_secundario")
        self.btn_exportar.clicked.connect(self.exportar)
        self.btn_comparar = _btn("Comparar", largura=120)
        self.btn_comparar.clicked.connect(self.comparar)
        ac.addWidget(self.btn_exportar)
        ac.addWidget(self.btn_comparar)
        gl.addLayout(ac)
        raiz.addWidget(grp)
        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {"base": Indicador("Registros na base"), "comp": Indicador("Na comparação"),
                    "match": Indicador("Encontradas na base"), "novos": Indicador("Só na comparação")}
        for w in self.ind.values():
            kp.addWidget(w, 1)
        raiz.addLayout(kp)
        fl = QHBoxLayout()
        fl.addWidget(_label_secao("Notas pendentes"))
        fl.addStretch(1)
        self.busca = QLineEdit()
        self.busca.setPlaceholderText("Buscar número, chave ou emitente…")
        self.busca.setClearButtonEnabled(True)
        self.busca.setFixedHeight(34)
        self.busca.setMinimumWidth(280)
        self.busca.textChanged.connect(self._preencher)
        fl.addWidget(self.busca)
        raiz.addLayout(fl)
        self.tabela = _tabela(rp.COLUNAS)
        raiz.addWidget(self.tabela, 1)
        self._atualizar_botoes()

    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def _atualizar_botoes(self, *_):
        self.btn_comparar.setEnabled(bool(self.arq_base.texto() and self.arq_comp.texto()) and not self.ocupado())
        self.btn_exportar.setEnabled(bool(self.res and self.res["total_novos"]))

    def comparar(self) -> None:
        if not self.btn_comparar.isEnabled():
            return
        b, c = self.arq_base.texto(), self.arq_comp.texto()
        self.btn_comparar.setText("Comparando…")
        t = Tarefa(lambda: self._comparar(b, c), self)
        t.pronto.connect(self._pronto)
        t.falhou.connect(lambda m: (self.lbl_status.setText("Erro na comparação."),
                                    QMessageBox.critical(self, "Notas pendentes", m)))
        t.finished.connect(self._fim)
        self._tarefa = t
        t.start()
        self._atualizar_botoes()

    def _fim(self) -> None:
        self.btn_comparar.setText("Comparar")
        self._tarefa = None
        QTimer.singleShot(0, self._atualizar_botoes)

    def _pronto(self, r: dict) -> None:
        self.res = r
        for k, chave in (("base", "total_base"), ("comp", "total_comp"), ("match", "total_match"), ("novos", "total_novos")):
            self.ind[k].definir(f"{r[chave]:,}".replace(",", "."), ruim=(k == "novos" and r[chave] > 0))
        self._preencher()
        self.lbl_status.setText("Nenhuma divergência encontrada." if not r["total_novos"] else
                                f"{r['total_novos']} nota(s) estão só na tabela de comparação.")

    def _preencher(self, *_):
        if not self.res:
            return
        df = self.res["resultado"]
        termo = self.busca.text().strip().lower()
        linhas = [row for row in df.to_dict("records")
                  if not termo or termo in " ".join(_txt(row.get(c)) for c in rp.COLUNAS).lower()]
        t = self.tabela
        t.setRowCount(len(linhas))
        for i, row in enumerate(linhas):
            for c, col in enumerate(rp.COLUNAS):
                v = row.get(col)
                if col == "Vlr Total NF" and _num(v) is not None:
                    t.setItem(i, c, _cell(brl(_num(v)), "pendente", alinhamento=DIREITA))
                else:
                    t.setItem(i, c, _cell(_txt(v), "pendente"))
        _ajustar_colunas(t, largura_max=380)
        self._atualizar_botoes()

    def exportar(self) -> None:
        if not (self.res and self.res["total_novos"]):
            return
        sug = os.path.join(os.path.dirname(self.arq_comp.texto()), "apenas_na_segunda_tabela.xlsx")
        p, _ = QFileDialog.getSaveFileName(self, "Salvar resultado", sug, "Excel (*.xlsx)")
        if not p:
            return
        try:
            self.res["resultado"].to_excel(p, index=False)
        except PermissionError:
            QMessageBox.critical(self, "Exportar", "Não foi possível gravar. O arquivo está aberto no Excel?")
            return
        self.lbl_status.setText(f"Arquivo salvo em {p}")


# ─────────────────────────────────────────────────────────────────────────────
# Em atraso
# ─────────────────────────────────────────────────────────────────────────────
class PainelAtraso(QWidget):
    _log = pyqtSignal(str)
    COLS = ["FILIAL", "DESC FORNECEDOR", "NOTA", "SERIE", "VALOR LIQUIDO", "EMISSAO", "DIAS EM ATRASO", "CFOP",
            "NATUREZA OPERAÇÃO", "CHAVE"]

    def __init__(self, processar: Callable | None = None, enviar: Callable | None = None, parent=None):
        super().__init__(parent)
        self._processar = processar or ra.processar_planilha
        self._enviar = enviar or ra.enviar_email
        self._tarefa: Tarefa | None = None
        self.linhas: list[dict] = []
        self.saida = ""
        self._log.connect(lambda m: self.lbl_status.setText(m))
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(0, 12, 0, 0)
        raiz.setSpacing(10)
        grp = QGroupBox("Base de notas")
        gl = QVBoxLayout(grp)
        gl.setContentsMargins(14, 16, 14, 12)
        gl.setSpacing(6)
        self.arq = SeletorArquivo("Planilha", "Excel (*.xlsx);;Todos (*.*)")
        self.arq._campo.setPlaceholderText("Base completa de notas fiscais (.xlsx)")
        self.arq._campo.textChanged.connect(self._arquivo_mudou)
        gl.addWidget(self.arq)
        ac = QHBoxLayout()
        self.lbl_status = texto_mudo(f"Filtra as notas {ra.STATUS_VALIDO.lower()}s com {ra.DIAS_ATRASO_MIN} a "
                                     f"{ra.DIAS_ATRASO_MAX} dias desde a emissão.")
        ac.addWidget(self.lbl_status, 1)
        self.btn_abrir = _btn("Abrir planilha", largura=120)
        self.btn_abrir.setObjectName("btn_secundario")
        self.btn_abrir.clicked.connect(lambda: abrir_no_windows(self, self.saida, "Notas em atraso"))
        self.btn_abrir.hide()
        self.btn_gerar = _btn("Gerar planilha reduzida", largura=190)
        self.btn_gerar.clicked.connect(self.gerar)
        ac.addWidget(self.btn_abrir)
        ac.addWidget(self.btn_gerar)
        gl.addLayout(ac)
        raiz.addWidget(grp)

        kp = QHBoxLayout()
        kp.setSpacing(10)
        self.ind = {"notas": Indicador("Notas em atraso"), "valor": Indicador("Valor líquido"),
                    "maior": Indicador("Maior atraso (dias)"), "faixa": Indicador("Faixa considerada")}
        self.ind["faixa"].definir(f"{ra.DIAS_ATRASO_MIN} a {ra.DIAS_ATRASO_MAX} dias")
        for w in self.ind.values():
            kp.addWidget(w, 1)
        raiz.addLayout(kp)
        self.tabela = _tabela(self.COLS)
        raiz.addWidget(self.tabela, 1)

        mail = QFrame()
        mail.setObjectName("card")
        ml = QHBoxLayout(mail)
        ml.setContentsMargins(14, 10, 14, 10)
        ml.addWidget(_label_secao("Enviar por e-mail"))
        info = QLabel(f"De {ra.EMAIL_REMETENTE}  →  para {ra.EMAIL_DESTINATARIO}")
        info.setObjectName("tela_sub")
        ml.addWidget(info, 1)
        ml.addWidget(rotulo("Senha do e-mail"))
        self.senha = QLineEdit()
        self.senha.setEchoMode(QLineEdit.EchoMode.Password)
        self.senha.setFixedHeight(34)
        self.senha.setFixedWidth(200)
        self.senha.textChanged.connect(self._atualizar_botoes)
        ml.addWidget(self.senha)
        self.btn_enviar = _btn("Enviar", largura=110)
        self.btn_enviar.clicked.connect(self.enviar)
        ml.addWidget(self.btn_enviar)
        raiz.addWidget(mail)
        self._atualizar_botoes()

    def ocupado(self) -> bool:
        return self._tarefa is not None and self._tarefa.isRunning()

    def _arquivo_mudou(self, *_):
        self.linhas, self.saida = [], ""
        self.btn_abrir.hide()
        self._atualizar_botoes()

    def _atualizar_botoes(self, *_):
        livre = not self.ocupado()
        self.btn_gerar.setEnabled(bool(self.arq.texto()) and livre)
        tem = bool(self.linhas and self.saida and os.path.exists(self.saida))
        self.btn_enviar.setEnabled(tem and bool(self.senha.text()) and livre)
        self.btn_enviar.setToolTip("" if tem else "Gere a planilha reduzida (com ao menos uma nota) antes de enviar")

    def _rodar(self, fn, pronto, falhou) -> None:
        t = Tarefa(fn, self)
        t.pronto.connect(pronto)
        t.falhou.connect(falhou)
        t.finished.connect(self._fim)
        self._tarefa = t
        t.start()
        self._atualizar_botoes()

    def _fim(self) -> None:
        self._tarefa = None
        self.btn_gerar.setText("Gerar planilha reduzida")
        self.btn_enviar.setText("Enviar")
        QTimer.singleShot(0, self._atualizar_botoes)

    def gerar(self) -> None:
        if not self.btn_gerar.isEnabled():
            return
        cam = self.arq.texto()
        self.btn_gerar.setText("Gerando…")
        self._rodar(lambda: self._processar(cam, log_callback=self._log.emit), self._gerado,
                    lambda m: (self.lbl_status.setText("Erro ao processar."),
                               QMessageBox.critical(self, "Notas em atraso", m)))

    def _gerado(self, res) -> None:
        self.linhas, self.saida = res
        total = sum(_num(l.get("VALOR LIQUIDO")) or 0 for l in self.linhas)
        self.ind["notas"].definir(len(self.linhas))
        self.ind["valor"].definir(brl(total))
        self.ind["maior"].definir(max((l["DIAS EM ATRASO"] for l in self.linhas), default="—"))
        linhas = sorted(self.linhas, key=lambda l: -l["DIAS EM ATRASO"])
        t = self.tabela
        t.setRowCount(len(linhas))
        for i, l in enumerate(linhas):
            st = "pendente" if l["DIAS EM ATRASO"] >= ra.DIAS_ATRASO_MAX - 7 else "parcial"
            for c, col in enumerate(self.COLS):
                v = l.get(col)
                if col == "VALOR LIQUIDO" and _num(v) is not None:
                    t.setItem(i, c, _cell(brl(_num(v)), st, alinhamento=DIREITA))
                else:
                    t.setItem(i, c, _cell(_txt(v), st, negrito=(col == "DIAS EM ATRASO"),
                                          alinhamento=DIREITA if col == "DIAS EM ATRASO" else None))
        _ajustar_colunas(t, largura_max=320)
        self.btn_abrir.setVisible(os.path.exists(self.saida))
        self.lbl_status.setText("Nenhuma nota dentro do critério de atraso." if not self.linhas else
                                f"{len(self.linhas)} nota(s). Planilha salva em {self.saida}")

    def enviar(self) -> None:
        if not self.btn_enviar.isEnabled():
            return
        if QMessageBox.question(self, "Confirmar envio", f"Enviar o arquivo:\n{os.path.basename(self.saida)}\n\n"
                                f"Para: {ra.EMAIL_DESTINATARIO}\n\nConfirma?") != QMessageBox.StandardButton.Yes:
            return
        cam, senha = self.saida, self.senha.text()
        self.btn_enviar.setText("Enviando…")
        self._rodar(lambda: self._enviar(cam, senha, log_callback=self._log.emit), self._enviado, self._erro_envio)

    def _enviado(self, _=None) -> None:
        self.senha.clear()
        QMessageBox.information(self, "Notas em atraso", f"E-mail enviado para {ra.EMAIL_DESTINATARIO}.")

    def _erro_envio(self, msg: str) -> None:
        self.lbl_status.setText("Erro ao enviar o e-mail.")
        if "535" in msg or "uthentication" in msg:
            msg = ("O servidor recusou a autenticação.\n\n" + msg[:300] + "\n\nNormalmente indica que é preciso "
                   "usar uma 'senha de aplicativo' (MFA ativo) ou que o SMTP AUTH está desabilitado pelo TI.")
        QMessageBox.critical(self, "Erro ao enviar e-mail", msg)


# ─────────────────────────────────────────────────────────────────────────────
class TelaNotas(QWidget):
    voltar = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        raiz = QVBoxLayout(self)
        raiz.setContentsMargins(24, 16, 24, 12)
        raiz.setSpacing(6)
        raiz.addLayout(cabecalho("Notas Fiscais", "Notas pendentes (base × transmissão) e notas em atraso",
                                 self.voltar.emit))
        self.abas = QTabWidget()
        self.pendentes = PainelPendentes()
        self.atraso = PainelAtraso()
        self.abas.addTab(self.pendentes, "Pendentes")
        self.abas.addTab(self.atraso, "Em atraso")
        raiz.addWidget(self.abas, 1)

