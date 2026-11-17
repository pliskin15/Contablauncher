"""
core/foto.py — foto de perfil do usuário (Pillow).

A foto é guardada na coluna `usuarios.foto` como data URI (JPEG 256x256, ~10-30 KB), então
vai junto com o usuário para qualquer PC, sem depender de arquivo em pasta de rede.
Valores antigos que não sejam data URI (ex.: caminho de arquivo) são ignorados: o avatar
volta a mostrar as iniciais.
"""

from __future__ import annotations

import base64
import io
import logging

log = logging.getLogger(__name__)

PREFIXO = "data:image/jpeg;base64,"
LADO = 256
TIPOS_ARQUIVO = (("Imagens", "*.png *.jpg *.jpeg *.bmp *.gif *.webp"), ("Todos os arquivos", "*.*"))


def processar(caminho: str) -> str:
    """Lê a imagem, corrige a rotação, recorta quadrado no centro e devolve o data URI."""
    from PIL import Image, ImageOps
    with Image.open(caminho) as im:
        im = ImageOps.exif_transpose(im)
        if im.mode in ("RGBA", "LA", "P"):
            im = im.convert("RGBA")
            fundo = Image.new("RGB", im.size, "#ffffff")
            fundo.paste(im, mask=im.getchannel("A"))
            im = fundo
        else:
            im = im.convert("RGB")
        im = ImageOps.fit(im, (LADO, LADO), Image.LANCZOS)
        buf = io.BytesIO()
        im.save(buf, "JPEG", quality=85, optimize=True)
    return PREFIXO + base64.b64encode(buf.getvalue()).decode("ascii")


def _abrir(foto: str | None):
    try:                                             # formato único do Prisma (converte caminho antigo)
        from plataforma.foto import normalizar
        foto = normalizar(foto)
    except ImportError:
        pass
    if not foto or not foto.startswith("data:image"):
        return None
    try:
        from PIL import Image
        dados = base64.b64decode(foto.split(",", 1)[1])
        im = Image.open(io.BytesIO(dados))
        im.load()
        return im.convert("RGB")
    except Exception:
        log.warning("Foto de perfil inválida; usando iniciais.", exc_info=True)
        return None


def circular(foto: str | None, tamanho: int):
    """PhotoImage redonda (com borda suave) para o Tk, ou None se não houver foto válida."""
    im = _abrir(foto)
    if im is None:
        return None
    from PIL import Image, ImageDraw, ImageOps, ImageTk
    q = 4                                           # supersampling para a borda não serrilhar
    im = ImageOps.fit(im, (tamanho * q, tamanho * q), Image.LANCZOS)
    mascara = Image.new("L", im.size, 0)
    ImageDraw.Draw(mascara).ellipse((0, 0, im.size[0] - 1, im.size[1] - 1), fill=255)
    saida = Image.new("RGBA", im.size, (0, 0, 0, 0))
    saida.paste(im, mask=mascara)
    saida = saida.resize((tamanho, tamanho), Image.LANCZOS)
    return ImageTk.PhotoImage(saida)
