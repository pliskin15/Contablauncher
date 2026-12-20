import os
import sys
from pathlib import Path

from dotenv import load_dotenv
from supabase import create_client


def _avisar(msg: str) -> None:
    """Aviso simples antes de qualquer tela existir (o app ainda não subiu)."""
    try:
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, msg, "Prisma — configuração", 0x10)
    except Exception:
        print(msg, file=sys.stderr)


def _carregar_env() -> Path | None:
    """Procura o .env: ao lado do executável, dentro do pacote, na pasta do código e na atual."""
    pastas: list[Path] = []
    if getattr(sys, "frozen", False):
        pastas.append(Path(sys.executable).parent)
        if getattr(sys, "_MEIPASS", None):
            pastas.append(Path(sys._MEIPASS))
    pastas += [Path(__file__).parent, Path.cwd()]
    for p in pastas:
        arq = p / ".env"
        if arq.exists():
            load_dotenv(arq)
            return arq
    load_dotenv()
    return None


_ENV = _carregar_env()

SUPABASE_URL = os.getenv("SUPABASE_URL")
SUPABASE_ANON_KEY = os.getenv("SUPABASE_ANON_KEY")

if not SUPABASE_URL or not SUPABASE_ANON_KEY:
    onde = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).parent
    _avisar(
        "Não foi possível iniciar o Prisma: o arquivo de configuração (.env) não foi encontrado "
        "ou está incompleto.\n\n"
        f"Coloque o arquivo .env na pasta:\n{onde}\n\n"
        "Se o problema continuar, entre em contato com o responsável pelo sistema."
    )
    sys.exit(1)

supabase = create_client(SUPABASE_URL, SUPABASE_ANON_KEY)
try:                                    # recebe o token da sessão em toda chamada (controle único)
    from plataforma import usuarios as _usuarios
    _usuarios.registrar_cliente(supabase)
except ImportError:                      # rodando fora da Plataforma
    pass
