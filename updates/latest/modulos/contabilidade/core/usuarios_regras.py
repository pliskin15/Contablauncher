"""
core/usuarios_regras.py — agora é o mesmo módulo do núcleo: plataforma/usuarios_regras.py.

As regras de "Usuários e funções" valem para o Prisma todo (tela única, plataforma/ui/usuarios.py).
Este arquivo continua existindo para o painel antigo (core/usuarios_painel.py) e para quem importa
`from core import usuarios_regras`: o nome aponta para o mesmo objeto do núcleo (um só estado).
"""
import sys

from plataforma import usuarios_regras as _regras

sys.modules[__name__] = _regras
