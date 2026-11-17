"""
core/cancelamento.py
Cancelamento cooperativo de tarefas longas (leitura de PDFs etc.), sem dependência de UI.

A thread de trabalho registra um Token com `usar_token`; a UI chama `token.cancelar()`;
o código de núcleo chama `checar()` em pontos seguros (ex.: a cada página de PDF) e
recebe `Cancelado` quando o usuário pediu para parar.
"""

from __future__ import annotations

import threading


class Cancelado(BaseException):
    """Operação interrompida pelo usuário.

    Herda de BaseException de propósito: os `except Exception` espalhados pelo código
    (que seguem para a próxima página/linha) não podem engolir o cancelamento.
    """


class Token:
    def __init__(self) -> None:
        self._evento = threading.Event()

    def cancelar(self) -> None:
        self._evento.set()

    @property
    def cancelado(self) -> bool:
        return self._evento.is_set()


_local = threading.local()


def usar_token(token: Token | None) -> None:
    """Associa o token à thread atual (chamar dentro da thread de trabalho)."""
    _local.token = token


def checar() -> None:
    """Levanta Cancelado se a thread atual tiver um token cancelado."""
    token = getattr(_local, "token", None)
    if token is not None and token.cancelado:
        raise Cancelado()
