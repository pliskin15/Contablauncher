"""
core/logs.py
Configuração central de logging: arquivo rotativo + captura de exceções não tratadas.
"""

from __future__ import annotations

import logging
import os
import sys
import threading
from logging.handlers import RotatingFileHandler
from pathlib import Path

_FORMATO = "%(asctime)s %(levelname)-7s %(name)s: %(message)s"


def pasta_logs() -> Path:
    base = os.getenv("LOCALAPPDATA") or str(Path.home())
    p = Path(base) / "Prisma" / "logs"
    p.mkdir(parents=True, exist_ok=True)
    return p


def configurar_logging(nivel: int = logging.INFO) -> Path | None:
    """Liga o log em arquivo (5 x 1 MB) e instala hooks para exceções não tratadas."""
    raiz = logging.getLogger()
    if any(isinstance(h, RotatingFileHandler) for h in raiz.handlers):
        return None
    raiz.setLevel(nivel)

    arquivo: Path | None = None
    try:
        arquivo = pasta_logs() / "prisma.log"
        h = RotatingFileHandler(arquivo, maxBytes=1_000_000, backupCount=5, encoding="utf-8")
        h.setFormatter(logging.Formatter(_FORMATO))
        raiz.addHandler(h)
    except OSError:
        arquivo = None
    if sys.stderr:
        sh = logging.StreamHandler()
        sh.setFormatter(logging.Formatter(_FORMATO))
        raiz.addHandler(sh)

    log = logging.getLogger("prisma")

    def _hook(tipo, valor, tb):
        if issubclass(tipo, KeyboardInterrupt):
            sys.__excepthook__(tipo, valor, tb)
            return
        log.critical("Exceção não tratada", exc_info=(tipo, valor, tb))

    def _hook_thread(args):
        log.critical(
            "Exceção não tratada na thread %s", getattr(args.thread, "name", "?"),
            exc_info=(args.exc_type, args.exc_value, args.exc_traceback),
        )

    sys.excepthook = _hook
    threading.excepthook = _hook_thread
    return arquivo


def gerar_relatorio(destino: Path | str) -> Path:
    """
    Cria um .zip com os logs recentes e informações do ambiente, para o usuário enviar
    ao responsável. Não inclui senhas nem o conteúdo do .env.
    """
    import platform
    import zipfile
    from datetime import datetime

    from config import APP_NAME, APP_VERSION

    destino = Path(destino)
    usuario = {}
    try:
        from core.auth import get_current_user
        usuario = get_current_user() or {}
    except Exception:
        pass

    info = "\n".join([
        f"{APP_NAME} v{APP_VERSION}",
        f"Gerado em: {datetime.now():%d/%m/%Y %H:%M:%S}",
        f"Usuário: {usuario.get('username', '—')} ({usuario.get('role', '—')})",
        f"Sistema: {platform.platform()}",
        f"Python: {platform.python_version()}",
        f"Executável: {sys.executable}",
    ])
    with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("info.txt", info)
        try:
            for f in sorted(pasta_logs().glob("prisma.log*")):
                z.write(f, f"logs/{f.name}")
        except OSError:
            z.writestr("logs/ERRO.txt", "Não foi possível ler a pasta de logs.")
    return destino
