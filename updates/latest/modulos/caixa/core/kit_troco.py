"""
core/kit_troco.py — kit troco (fundo de troco) de cada loja.

Fonte: planilha "REDUÇÃO KIT TROCO", valores de abril/2026: 75 lojas, 41 de R$ 500 e 34 de R$ 800
(soma R$ 47.700,00; a linha TOTAL da planilha diz R$ 39.200,00, mas não bate com as linhas).
As lojas 16, 35 e 47 vieram sem valor: ficam de fora e o auditor informa à mão.
Mudou a planilha → atualize aqui e publique uma versão nova do Prisma.
"""

from __future__ import annotations

_500 = (1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 15, 17, 19, 20, 21, 24, 33, 34, 39, 44, 56, 57,
        61, 67, 68, 69, 70, 71, 72, 73, 80, 83, 84, 87, 88, 89, 90, 97)
_800 = (14, 18, 22, 30, 31, 32, 36, 37, 38, 40, 41, 42, 43, 45, 46, 48, 49, 50, 51, 52, 55, 58,
        59, 60, 63, 65, 66, 76, 79, 81, 82, 85, 86, 92)

KIT_TROCO: dict[int, float] = {**{n: 500.0 for n in _500}, **{n: 800.0 for n in _800}}


def kit_troco(filial) -> float | None:
    """Kit troco da loja ('41', '0041', 41…) ou None se a loja não estiver na tabela."""
    try:
        return KIT_TROCO.get(int(str(filial).strip()))
    except (TypeError, ValueError):
        return None
