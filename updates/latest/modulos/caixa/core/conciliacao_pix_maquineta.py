"""
core/conciliacao_pix_maquineta.py — APELIDO: o código agora fica em compartilhado/conciliacao/pix_maquineta.py (compartilhado com o Contabilidade).
Mantido para o resto do Caixa e os testes continuarem importando pelo nome antigo.
"""
import sys
from pathlib import Path

_raiz = str(Path(__file__).resolve().parents[3])        # .../Plataforma
if _raiz not in sys.path:
    sys.path.append(_raiz)

import compartilhado.conciliacao.pix_maquineta as _m  # noqa: E402

sys.modules[__name__] = _m
