"""
config.py
Constantes globais, caminhos de assets e configurações do aplicativo.
Importado por todos os módulos — sem lógica de UI ou negócio aqui.
"""

from __future__ import annotations

import sys
from pathlib import Path

# ─────────────────────────────────────────────────────────────────────────────
# VERSÃO
# ─────────────────────────────────────────────────────────────────────────────

APP_NAME    = "Prisma"
APP_VERSION_PADRAO = "7.0"       # só vale se não houver version.txt (ex.: rodando do código)
APP_ID      = "Prisma.App"         # AppUserModelID do Windows (agrupa a barra de tarefas e fixa o ícone)
REPO        = "pliskin15/Prisma"   # GitHub usuario/repo
REPO_BRANCH = "updates"            # branch onde ficam as atualizações

# ─────────────────────────────────────────────────────────────────────────────
# CAMINHOS
# ─────────────────────────────────────────────────────────────────────────────

# BASE_DIR aponta para a pasta do executável (PyInstaller) ou do script
if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys.executable).parent
else:
    BASE_DIR = Path(__file__).parent

def _achar_assets() -> Path:
    """
    A pasta assets fica ao lado do script (dev), em `_internal/assets` (executável PyInstaller 6)
    ou dentro do pacote temporário (`_MEIPASS`). Devolve a primeira que existir.
    """
    candidatas = [BASE_DIR / "assets", BASE_DIR / "_internal" / "assets"]
    if getattr(sys, "_MEIPASS", None):
        candidatas.insert(0, Path(sys._MEIPASS) / "assets")
    return next((c for c in candidatas if c.is_dir()), candidatas[0])


ASSETS_DIR  = _achar_assets()
ICON_PATH   = ASSETS_DIR / "icone.png"
ICON_ICO    = ASSETS_DIR / "icone.ico"
LOGO_PATH   = ASSETS_DIR / "logo.png"

# Arquivo de versão local (gerado pelo publish.py / atualizado pelo launcher)
# Versão única do Prisma (plataforma): <raiz>/versao.txt. Fora da plataforma, o version.txt antigo.
_VERSAO_PLATAFORMA = Path(__file__).resolve().parent.parent.parent / "versao.txt"
VERSION_FILE = _VERSAO_PLATAFORMA if _VERSAO_PLATAFORMA.exists() else BASE_DIR / "version.txt"


def ler_versao(arquivo: Path = VERSION_FILE, padrao: str = APP_VERSION_PADRAO) -> str:
    """Versão instalada: conteúdo de version.txt (sem espaços), ou `padrao` se faltar/estiver vazio."""
    try:
        v = arquivo.read_text(encoding="utf-8").strip().lstrip("vV")
        return v or padrao
    except OSError:
        return padrao


APP_VERSION = ler_versao()

# ─────────────────────────────────────────────────────────────────────────────
# CONTROLE / REGIONAIS
# ─────────────────────────────────────────────────────────────────────────────

REGIONAIS_VALES: list[str] = ["AM", "AP", "MA", "MT", "PA", "RR"]

LOJAS_ABREM_DOMINGO: set[str] = {"32", "35", "40", "43", "86"}
# A partir desta data nenhuma loja abre no domingo (decisão de 07/12/2026).
# Use controle_logic.loja_abre_domingo(nome, data) em vez de olhar o conjunto direto.
DOMINGO_SEM_LOJAS_DESDE = (2026, 12, 20)

# Sábado: a partir de SABADO_NAO_UTIL_DESDE só estas lojas abrem (comunicado da diretoria, 27 lojas);
# nas demais o sábado é tratado como domingo. Desde a mesma data o sábado não conta no prazo (D+2),
# para nenhuma loja. Use controle_logic.loja_fechada(nome, data) e controle_logic.eh_dia_util(data).
LOJAS_ABREM_SABADO: set[str] = {
    "18", "30", "31", "32", "41", "43", "48", "81", "82", "86",   # Manaus (AM)
    "35", "45", "54",                                             # Roraima
    "40", "46", "49", "92",                                       # Amapá
    "55", "58", "60", "63", "67", "68", "90",                     # Pará e Belém
    "12", "15", "97",                                             # Maranhão (Mato Grosso: nenhuma)
}
SABADO_NAO_UTIL_DESDE = (2026, 12, 26)

STATUS_OPCOES: list[str] = [
    "Finalizado",
    "Domingo",
    "Atenção",
    "Falta no caixa",
    "Não iniciada",
    "Comprovante GoodCard",
    "Sem documentação",
]

CORES_STATUS: dict[str, str] = {
    "Finalizado":            "#1ca61c",
    "Domingo":               "#000000",
    "Atenção":               "#ff8c00",
    "Falta no caixa":        "#6a0dad",
    "Não iniciada":          "#ffc0cb",
    "Comprovante GoodCard":  "#00ffaa",
    "Sem documentação":      "#ff0000",
}

MESES_PTBR: list[str] = [
    "Janeiro", "Fevereiro", "Março", "Abril",
    "Maio", "Junho", "Julho", "Agosto",
    "Setembro", "Outubro", "Novembro", "Dezembro",
]

# ─────────────────────────────────────────────────────────────────────────────
# UPDATER
# ─────────────────────────────────────────────────────────────────────────────

MANIFEST_URL = (
    f"https://raw.githubusercontent.com/{REPO}/{REPO_BRANCH}/updates/latest/version.json"
)

# Arquivos que nunca devem ser sobrescritos por uma atualização
UPDATER_EXCLUDE: set[str] = {
    "launcher.exe",
    "updater_config.json",
    "version.txt",
    ".env",
}
