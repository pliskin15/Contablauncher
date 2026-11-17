"""
ui/workers_base.py — base para threads de trabalho canceláveis.
Subclasses implementam `executar()` e emitem `concluido` com o resultado;
erros e cancelamento são tratados aqui.
"""

from __future__ import annotations

import logging

from PyQt6.QtCore import QThread, pyqtSignal

from compartilhado.base.cancelamento import Cancelado, Token, usar_token

log = logging.getLogger(__name__)


class WorkerCancelavel(QThread):
    erro      = pyqtSignal(str)
    cancelado = pyqtSignal()

    def __init__(self) -> None:
        super().__init__()
        self._token = Token()

    def cancelar(self) -> None:
        """Pede o cancelamento; a thread para no próximo ponto de verificação."""
        self._token.cancelar()

    def executar(self) -> None:
        raise NotImplementedError

    def run(self) -> None:
        usar_token(self._token)
        try:
            self.executar()
            if self._token.cancelado:        # terminou sem passar por um ponto de checagem
                self.cancelado.emit()
        except Cancelado:
            log.info("%s cancelado pelo usuário", type(self).__name__)
            self.cancelado.emit()
        except Exception as e:
            log.exception("Erro em %s", type(self).__name__)
            self.erro.emit(str(e))
        finally:
            usar_token(None)
