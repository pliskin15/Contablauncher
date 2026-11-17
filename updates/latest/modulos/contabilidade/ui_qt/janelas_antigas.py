"""
ui_qt/janelas_antigas.py — abre as telas ainda em Tkinter, cada uma em janela própria (processo próprio).

- Uma janela por tela: clicar de novo numa tela já aberta só traz a janela dela para a frente.
- Enquanto a janela não aparece, o card mostra "Abrindo…"; se a tela falhar ao abrir, mostra o erro.
"""
from __future__ import annotations

import logging
import time
from typing import Callable

from PyQt6.QtCore import QObject, QTimer, pyqtSignal

log = logging.getLogger(__name__)

ESPERA_S = 90


class JanelasAntigas(QObject):
    abrindo = pyqtSignal(str, bool)          # (título, abrindo?)
    falhou = pyqtSignal(str, str)            # (título, mensagem)

    def __init__(self, usuario_atual: Callable[[], dict | None], abrir=None, frente=None, parent=None):
        super().__init__(parent)
        from plataforma import hub, navegacao
        self._usuario_atual = usuario_atual
        self._abrir = abrir or (lambda titulo, u: navegacao.abrir_tela("contabilidade", titulo, u))
        self._frente = frente or hub.trazer_para_frente
        self._procs: dict[str, object] = {}
        self._esperando: dict[str, float] = {}
        self._timer = QTimer(self)
        self._timer.setInterval(300)
        self._timer.timeout.connect(self._acompanhar)

    def aberta(self, titulo: str) -> bool:
        p = self._procs.get(titulo)
        return p is not None and p.poll() is None

    def abrir(self, titulo: str) -> None:
        if self.aberta(titulo):
            if titulo not in self._esperando and not self._frente(self._procs[titulo].pid):
                log.info("Janela de %s ainda sem foco", titulo)
            return
        try:
            self._procs[titulo] = self._abrir(titulo, self._usuario_atual())
        except Exception as e:
            log.exception("Falha ao abrir %s", titulo)
            self.falhou.emit(titulo, str(e))
            return
        self._esperando[titulo] = time.monotonic()
        self.abrindo.emit(titulo, True)
        self._timer.start()

    def _acompanhar(self) -> None:
        for titulo, inicio in list(self._esperando.items()):
            proc = self._procs.get(titulo)
            if proc is None:
                self._esperando.pop(titulo, None)
                continue
            morreu = proc.poll() is not None
            if morreu or self._frente(proc.pid) or time.monotonic() - inicio > ESPERA_S:
                self._esperando.pop(titulo, None)
                self.abrindo.emit(titulo, False)
                if morreu and proc.returncode not in (0, None):
                    self.falhou.emit(titulo, self._fim_do_log(titulo))
        if not self._esperando:
            self._timer.stop()

    @staticmethod
    def _fim_do_log(titulo: str) -> str:
        import re
        from plataforma import navegacao
        arq = navegacao.pasta_logs() / ("tela_" + re.sub(r"[^a-z0-9]+", "_", titulo.lower()).strip("_")[:40] + ".log")
        try:
            return arq.read_text(encoding="utf-8", errors="replace")[-2000:] + f"\n\nLog completo: {arq}"
        except OSError:
            return f"Log: {arq}"
