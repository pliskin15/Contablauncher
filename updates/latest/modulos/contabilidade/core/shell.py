"""
core/shell.py — Moldura da janela principal no visual do Prisma (PyQt6) convertido para Tkinter.

Reproduz o ui/base_window.py e o ui/workspace.py do Prisma:
- Header        : logo ◈ ciano + nome do sistema + selo + versão  ·  nome/função + avatar
- LinhaAcento   : linha fina em degradê ciano → acento (assinatura visual)
- FaixaGuias    : guias como no navegador  [🏠 Início ✕][+]  (clique do meio fecha)
- Workspace     : o conteúdo de UMA guia; troca de telas (menu, perfil, módulos) sob demanda,
                  cada guia com o seu próprio estado
- HostFrame     : quadro que faz o papel da janela de um módulo — aceita title/geometry/
                  minsize/... para que os módulos rodem dentro da guia SEM mudar o código deles

Só visual/navegação: nenhum módulo é alterado.
"""

from __future__ import annotations

import logging
import tkinter as tk
from tkinter import font as tkfont

from core import theme

log = logging.getLogger(__name__)

# Nome mostrado no cabeçalho e selo (equivalentes a "PRISMA" e "AUDITORIA" no Prisma)
NOME_SISTEMA = "CONTABILIDADE"
SELO = "PMZ"

BG, SURFACE, SURFACE2 = theme.BG_APP, theme.CARD_BG, theme.SURFACE2
BORDA, CIANO, ACENTO = theme.GRID_LINE, theme.ACCENT_CYAN, theme.ACCENT
TEXTO, TEXTO_SEC, TEXTO_DES = theme.FG_TEXT, theme.FG_MUTED, theme.FG_DIM
NEGATIVO = theme.ACCENT_RED
CIANO_DIM = "#0b3442"          # #00d4ff a ~18% sobre o fundo (Tk não tem transparência)


def espacar(texto: str) -> str:
    """Imita o letter-spacing do QSS com espaços finos entre as letras."""
    return " ".join(texto)


def _misturar(c1: str, c2: str, t: float) -> str:
    a = [int(c1[i:i + 2], 16) for i in (1, 3, 5)]
    b = [int(c2[i:i + 2], 16) for i in (1, 3, 5)]
    return "#" + "".join(f"{round(x + (y - x) * t):02x}" for x, y in zip(a, b))


# ─────────────────────────────────────────────────────────────────────────────
# CABEÇALHO
# ─────────────────────────────────────────────────────────────────────────────

class Avatar(tk.Canvas):
    """Círculo com as iniciais do usuário e anel ciano (AvatarButton do Prisma)."""

    def __init__(self, parent, ao_clicar, tamanho: int = 34):
        super().__init__(parent, width=tamanho, height=tamanho, bg=SURFACE,
                         highlightthickness=0, bd=0, cursor="hand2")
        self._t = tamanho
        self._iniciais = "?"
        self._hover = False
        self._img = None                       # PhotoImage da foto (precisa ficar referenciada)
        self.bind("<Button-1>", lambda _e: ao_clicar())
        self.bind("<Enter>", lambda _e: self._set_hover(True))
        self.bind("<Leave>", lambda _e: self._set_hover(False))
        self._desenhar()

    def set_usuario(self, nome: str, foto: str | None = None) -> None:
        partes = [p for p in (nome or "").split() if p]
        self._iniciais = ("".join(p[0] for p in partes[:2]) or "U").upper()
        try:
            from core import foto as _foto
            self._img = _foto.circular(foto, self._t - 6)
        except Exception:
            log.warning("Não foi possível carregar a foto de perfil.", exc_info=True)
            self._img = None
        self._desenhar()

    def _set_hover(self, v: bool) -> None:
        self._hover = v
        self._desenhar()

    def _desenhar(self) -> None:
        self.delete("all")
        t = self._t
        self.create_oval(1, 1, t - 2, t - 2, fill=BORDA if self._hover else SURFACE2,
                         outline=CIANO, width=2)
        if self._img is not None:
            self.create_image(t / 2, t / 2, image=self._img)
        else:
            self.create_text(t / 2, t / 2, text=self._iniciais, fill=TEXTO,
                             font=("Segoe UI", 10 if t < 60 else 20, "bold"))


class Header(tk.Frame):
    def __init__(self, parent, versao: str, ao_clicar_perfil):
        super().__init__(parent, bg=SURFACE, height=60)
        self.pack_propagate(False)
        esq = tk.Frame(self, bg=SURFACE)
        esq.pack(side="left", padx=(20, 0))
        tk.Label(esq, text="◈", bg=SURFACE, fg=CIANO, font=("Segoe UI", 20, "bold")).pack(side="left")
        tk.Label(esq, text=espacar(NOME_SISTEMA), bg=SURFACE, fg=TEXTO,
                 font=("Segoe UI", 13, "bold")).pack(side="left", padx=(10, 8))
        tk.Label(esq, text=espacar(SELO), bg=CIANO_DIM, fg=CIANO, font=("Segoe UI", 7, "bold"),
                 padx=7, pady=2).pack(side="left")
        self._lbl_versao = tk.Label(esq, text=f"v{versao}", bg=SURFACE, fg=TEXTO_SEC, font=("Segoe UI", 8))
        self._lbl_versao.pack(side="left", padx=(8, 0))

        dir_ = tk.Frame(self, bg=SURFACE)
        dir_.pack(side="right", padx=(0, 20))
        self.avatar = Avatar(dir_, ao_clicar_perfil)
        self.avatar.pack(side="right")
        textos = tk.Frame(dir_, bg=SURFACE)
        textos.pack(side="right", padx=(0, 10))
        self._lbl_nome = tk.Label(textos, text="Usuário", bg=SURFACE, fg=TEXTO, font=("Segoe UI", 9), anchor="e")
        self._lbl_nome.pack(anchor="e")
        self._lbl_role = tk.Label(textos, text="", bg=SURFACE, fg=ACENTO, font=("Segoe UI", 7, "bold"), anchor="e")
        self._lbl_role.pack(anchor="e")
        for w in (self._lbl_nome, self._lbl_role, textos):
            w.configure(cursor="hand2")
            w.bind("<Button-1>", lambda _e: ao_clicar_perfil())

        self._dir = dir_
        self._btn_modulos = None

    def mostrar_botao_modulos(self, visivel: bool, comando=None) -> None:
        """Botão "Módulos" (voltar ao seletor do Prisma), à esquerda do usuário."""
        if self._btn_modulos is None and comando is not None:
            self._btn_modulos = botao(self._dir, "‹  Módulos", comando, "secundario", padx=14, pady=5)
        if self._btn_modulos is None:
            return
        if visivel:
            self._btn_modulos.pack(side="right", padx=(0, 16))
        else:
            self._btn_modulos.pack_forget()

    def atualizar_usuario(self, nome: str, role: str, foto: str | None = None) -> None:
        self._lbl_nome.config(text=nome or "Usuário")
        self._lbl_role.config(text=espacar((role or "").upper()))
        self.avatar.set_usuario(nome, foto)


class LinhaAcento(tk.Canvas):
    """Linha de 2px com degradê ciano → acento → fundo."""

    def __init__(self, parent):
        super().__init__(parent, height=2, bg=BG, highlightthickness=0, bd=0)
        self.bind("<Configure>", self._desenhar)

    def _desenhar(self, _e=None) -> None:
        self.delete("all")
        w = max(self.winfo_width(), 1)
        passos = 64
        for i in range(passos):
            t = i / (passos - 1)
            cor = _misturar(CIANO, ACENTO, t * 2) if t < 0.5 else _misturar(ACENTO, BG, (t - 0.5) * 2)
            x0 = w * i / passos
            self.create_rectangle(x0, 0, w * (i + 1) / passos + 1, 2, fill=cor, outline="")


# ─────────────────────────────────────────────────────────────────────────────
# GUIAS
# ─────────────────────────────────────────────────────────────────────────────

class _Guia(tk.Frame):
    MAX_CHARS = 28

    def __init__(self, faixa: "FaixaGuias", texto: str):
        super().__init__(faixa.area, bg=SURFACE, highlightthickness=1, highlightbackground=SURFACE,
                         cursor="hand2")
        self.faixa = faixa
        self.ativa = False
        self._hover = False
        self._lbl = tk.Label(self, bg=SURFACE, fg=TEXTO_SEC, font=("Segoe UI", 9), padx=10, pady=5,
                             anchor="w", width=16)
        self._lbl.pack(side="left")
        self._x = tk.Label(self, text="✕", bg=SURFACE, fg=TEXTO_SEC, font=("Segoe UI", 8), padx=6, cursor="hand2")
        self._x.pack(side="left", padx=(0, 4))
        self.set_texto(texto)
        for w in (self, self._lbl):
            w.bind("<Button-1>", lambda _e: self.faixa.selecionar(self))
            w.bind("<ButtonRelease-2>", lambda _e: self.faixa.fechar(self))
        self._x.bind("<Button-1>", lambda _e: self.faixa.fechar(self))
        self._x.bind("<Enter>", lambda _e: self._x.config(bg=NEGATIVO, fg="#ffffff"))
        self._x.bind("<Leave>", lambda _e: self._pintar())
        for w in (self, self._lbl, self._x):
            w.bind("<Enter>", self._entrar, add="+")
            w.bind("<Leave>", self._sair, add="+")

    def set_texto(self, texto: str) -> None:
        self.texto = texto
        curto = texto if len(texto) <= self.MAX_CHARS else texto[: self.MAX_CHARS - 1] + "…"
        self._lbl.config(text=curto, width=max(14, min(len(curto) + 2, self.MAX_CHARS)))

    def _entrar(self, _e):
        self._hover = True
        self._pintar()

    def _sair(self, _e):
        self._hover = False
        self._pintar()

    def _pintar(self) -> None:
        if self.ativa:
            bg, fg, borda, peso = BG, TEXTO, BORDA, "bold"
        else:
            bg = SURFACE2 if self._hover else SURFACE
            fg, borda, peso = (TEXTO if self._hover else TEXTO_SEC), bg, "normal"
        self.config(bg=bg, highlightbackground=borda, highlightcolor=borda)
        self._lbl.config(bg=bg, fg=fg, font=("Segoe UI", 9, peso))
        self._x.config(bg=bg, fg=TEXTO_SEC)


class FaixaGuias(tk.Frame):
    """[guia][guia] ... [+]  — a lógica de abrir/fechar fica com quem cria a faixa."""

    def __init__(self, parent, ao_selecionar, ao_fechar, ao_nova):
        super().__init__(parent, bg=SURFACE, height=36)
        self.pack_propagate(False)
        self._ao_selecionar, self._ao_fechar = ao_selecionar, ao_fechar
        self.area = tk.Frame(self, bg=SURFACE)
        self.area.pack(side="left", padx=(12, 0), pady=(6, 0), anchor="s", fill="y")
        mais = tk.Label(self, text="+", bg=SURFACE, fg=TEXTO_SEC, font=("Segoe UI", 14), padx=8,
                        cursor="hand2")
        mais.pack(side="left", padx=4, pady=(2, 0))
        mais.bind("<Button-1>", lambda _e: ao_nova())
        mais.bind("<Enter>", lambda _e: mais.config(fg=CIANO, bg=SURFACE2))
        mais.bind("<Leave>", lambda _e: mais.config(fg=TEXTO_SEC, bg=SURFACE))
        self.guias: list[_Guia] = []

    def adicionar(self, texto: str) -> _Guia:
        g = _Guia(self, texto)
        g.pack(side="left", padx=(0, 2), fill="y")
        self.guias.append(g)
        return g

    def remover(self, g: _Guia) -> None:
        self.guias.remove(g)
        g.destroy()

    def marcar_ativa(self, g: _Guia) -> None:
        for x in self.guias:
            x.ativa = x is g
            x._pintar()

    def selecionar(self, g: _Guia) -> None:
        self._ao_selecionar(self.guias.index(g))

    def fechar(self, g: _Guia) -> None:
        if g in self.guias:
            self._ao_fechar(self.guias.index(g))


# ─────────────────────────────────────────────────────────────────────────────
# HOST DOS MÓDULOS
# ─────────────────────────────────────────────────────────────────────────────

_METODOS_JANELA = ("geometry", "minsize", "maxsize", "resizable", "iconbitmap", "iconphoto",
                   "attributes", "state", "transient", "overrideredirect", "withdraw", "deiconify",
                   "iconify", "positionfrom", "sizefrom", "aspect", "group", "iconname", "client")


class HostFrame(tk.Frame):
    """
    Faz o papel da janela de um módulo dentro de uma guia. Os módulos foram escritos para
    receber uma Toplevel e chamam win.title()/geometry()/minsize()/protocol()...; aqui essas
    chamadas são aceitas e ignoradas (ou guardadas), e o conteúdo ocupa a guia.
    """

    def __init__(self, parent, ao_titulo=None):
        super().__init__(parent, bg=BG)
        self._ao_titulo = ao_titulo
        self._titulo = ""
        self.protocolos: dict[str, object] = {}

    def title(self, texto: str | None = None):
        if texto is None:
            return self._titulo
        self._titulo = texto
        if self._ao_titulo:
            self._ao_titulo(texto)
        return ""

    wm_title = title

    def protocol(self, nome=None, func=None):
        if func is not None:
            self.protocolos[nome] = func
        return ""

    wm_protocol = protocol

    def __getattr__(self, nome: str):
        base = nome[3:] if nome.startswith("wm_") else nome
        if base in _METODOS_JANELA:
            return lambda *a, **k: ""
        raise AttributeError(nome)

    def configure(self, cnf=None, **kw):
        kw.pop("menu", None)                      # barra de menus de janela não existe num quadro
        if isinstance(cnf, dict):
            cnf = {k: v for k, v in cnf.items() if k != "menu"}
        return super().configure(cnf, **kw)

    config = configure


# ─────────────────────────────────────────────────────────────────────────────
# BOTÕES / TÍTULOS NO PADRÃO DO QSS DO PRISMA
# ─────────────────────────────────────────────────────────────────────────────

def botao(pai, texto: str, comando, estilo: str = "primario", **kw) -> tk.Button:
    """estilo: primario | secundario | perigo | flat (objectNames do QSS do Prisma)."""
    cores = {
        "primario":   (theme.PRIMARY, "#ffffff", theme.PRIMARY_HOVER),
        "secundario": (SURFACE2, TEXTO, BORDA),
        "perigo":     (BG, NEGATIVO, "#3a1a24"),
        "flat":       (kw.pop("bg_pai", BG), TEXTO_SEC, SURFACE2),
    }[estilo]
    bg, fg, hover = cores
    b = tk.Button(pai, text=texto, command=comando, relief="flat", bd=0, cursor="hand2",
                  bg=bg, fg=fg, activebackground=hover, activeforeground=fg if estilo != "primario" else "#ffffff",
                  font=("Segoe UI Semibold", 10), padx=kw.pop("padx", 20), pady=kw.pop("pady", 8), **kw)
    b.bind("<Enter>", lambda _e: b.config(bg=hover, fg=CIANO if estilo == "flat" else fg))
    b.bind("<Leave>", lambda _e: b.config(bg=bg, fg=fg))
    return b


def rotulo_secao(pai, texto: str, cor: str = CIANO, bg: str = BG) -> tk.Label:
    """Título de seção: 8pt, negrito, maiúsculas e espaçado (QLabel#secao do Prisma)."""
    return tk.Label(pai, text=espacar(texto.upper()), bg=bg, fg=cor, font=("Segoe UI", 8, "bold"))


def largura_texto(texto: str, fonte=("Segoe UI", 9)) -> int:
    return tkfont.Font(font=fonte).measure(texto)
