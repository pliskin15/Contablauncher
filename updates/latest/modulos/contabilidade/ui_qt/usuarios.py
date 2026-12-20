"""
ui_qt/usuarios.py — agora é a tela ÚNICA do núcleo: plataforma/ui/usuarios.py ("Usuários do Prisma").

A mesma tela abre pelo Perfil do Caixa e do Contabilidade. O nome continua aqui para quem importa
`from ui_qt.usuarios import TelaUsuarios`; aponta para o mesmo módulo do núcleo.
"""
import sys

from plataforma.ui import usuarios as _tela

sys.modules[__name__] = _tela
