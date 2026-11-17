"""
theme.py — tema do módulo Caixa.

O estilo agora é compartilhado por todos os módulos do Prisma: plataforma/ui/estilo.py.
Este arquivo só reexporta, para as telas do Caixa continuarem usando `from theme import COLORS`.
"""
from __future__ import annotations

import sys
from pathlib import Path

# O núcleo do Prisma fica dois níveis acima (Plataforma/plataforma). Em execução pela plataforma ele
# já está no sys.path; rodando o módulo direto (ou nos testes), acrescentamos.
_RAIZ = Path(__file__).resolve().parent.parent.parent
if (_RAIZ / "plataforma").is_dir() and str(_RAIZ) not in sys.path:
    sys.path.append(str(_RAIZ))

from plataforma.ui.estilo import (  # noqa: E402,F401
    COLORS, C, aplicar_tema, alternar_tema, build_qss, modo,
)
