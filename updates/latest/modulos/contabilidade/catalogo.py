"""
catalogo.py — as telas do módulo Contabilidade, sem depender de Tkinter nem PyQt.

Usado pela janela nova (app_qt.py) para montar o início, a busca e as permissões. Os TÍTULOS são
os mesmos do menu antigo (menu_principal.MODULES) porque é por eles que as funções dos usuários
guardam quais telas cada um vê — tests/test_catalogo.py garante que os dois não se desencontrem.

`migrada`: True quando a tela já foi refeita em PyQt6 e abre dentro da guia; as demais abrem em
janela própria (visual antigo) até chegar a vez delas.
`no_inicio`: False para telas que só se abrem por dentro de outra (ex.: Conferência Legado x Protheus,
que fica na Central Fiscal) — continuam no catálogo por causa das permissões das funções.
"""
from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class Tela:
    titulo: str
    descricao: str
    grupo: str
    glifo: str            # Segoe Fluent Icons / MDL2
    migrada: bool = False
    no_inicio: bool = True

    @property
    def rota(self) -> str:
        return "tela:" + self.titulo


GRUPOS: list[tuple[str, str]] = [
    ("Conciliações", "Cartões, vendas, contas, energia e adiantamentos"),
    ("Fiscal", "Obrigações, notas, livros e consultas"),
    ("Folha", "Folha de pagamento x contabilidade"),
    ("Cofre e Importações", "Cofres, importações e lançamentos no Protheus"),
]

TELAS: list[Tela] = [
    # Conciliações
    Tela("Conciliador GETNET e PIX", "Conciliação para as vendas GETNET e PIX QRS", "Conciliações", "",
         migrada=True),     # as mesmas conciliações do Caixa (compartilhado/conciliacao)
    Tela("Vendas GOODCARD", "Conciliador para as vendas GOODCARD", "Conciliações", "",
         migrada=True),
    Tela("TEF Autorização", "Cruza Autorização (Transações) x AUTHO (Banco)", "Conciliações", "",
         migrada=True),
    Tela("Conciliador de Contas e Livro Entrada", "Contas 989/1677 e conferência do livro fiscal de entrada",
         "Conciliações", "", migrada=True),
    Tela("Conciliação de Energia", "Concilia Razão x Relatório de NF (PDF) por filial", "Conciliações", "",
         migrada=True),
    Tela("Relatório Ticket Log", "Concilia, dia a dia, o relatório Ticket Log (GOODCARD) com o Razão",
         "Conciliações", "", migrada=True),
    Tela("Adiantamentos", "Balancete x Financeiro e Balancete x Adiantamento", "Conciliações", "",
         migrada=True),
    Tela("Robô de Busca", "Busca termos no Histórico dos Excel de uma pasta e exporta em CSV", "Conciliações",
         "", migrada=True),
    # Fiscal
    Tela("Central Fiscal", "SF1, TES, contas de despesas, devolução, C170 e EFD", "Fiscal", "", migrada=True),
    Tela("Controle de Obrigações", "Prazos, etapas e entregas fiscais por filial (SPED, DAM, apurações…)", "Fiscal",
         "", migrada=True),
    Tela("Livro Fiscal Saída", "Conferência de vendas e notas fiscais", "Fiscal", "", migrada=True),
    Tela("Notas Fiscais", "Notas pendentes (base x transmissão) e notas em atraso", "Fiscal", "", migrada=True),
    Tela("Conferência Legado x Protheus", "Compara totais por filial e CFOP entre Legado e Protheus", "Fiscal",
         "", migrada=True, no_inicio=False),   # fica na Central Fiscal
    Tela("Consulta DAI", "Documentos de Importação - SEFAZ-AM (GDDI)", "Fiscal", "", migrada=True),
    Tela("Consulta CT-e", "Tomador, destinatário, valor e notas a partir da chave do CT-e", "Fiscal", "", migrada=True),
    Tela("Consulta NF-e – Impostos", "Itens, ICMS, desonerado, TIPI, totais, duplicatas e frete pelo CT-e",
         "Fiscal", "\ue8a5", migrada=True),
    Tela("Conversor NF-e", "Banco Geral → Modelo ICMS Unificado", "Fiscal", "", migrada=True),
    # Folha
    Tela("Folha de Pagamento x Contábil", "Compara lançamentos por conta (COD_EVENTO) com a Folha Analítica em PDF",
         "Folha", "", migrada=True),
    # Cofre e Importações
    Tela("Cofre", "Painel do Cofre - Prossegur e Brinks", "Cofre e Importações", "", migrada=True),
    Tela("Mapa de Lojas", "Lojas por regional, com CNPJ e auditor responsável", "Cofre e Importações", "\ue707",
         migrada=True),
    Tela("Importações", "Geração dos modelos de INPUT para as importações", "Cofre e Importações", "", migrada=True),
    Tela("Gerador TXT Protheus", "Gera o TXT de lançamentos contábeis para importação em lote",
         "Cofre e Importações", "", migrada=True),
]

POR_TITULO: dict[str, Tela] = {t.titulo: t for t in TELAS}


def telas_permitidas(permitidos: set[str] | None) -> list[Tela]:
    """`permitidos`: títulos da função do usuário (None = todas, como admin/sem função)."""
    return [t for t in TELAS if t.no_inicio and (permitidos is None or t.titulo in permitidos)]


def buscar(telas: list[Tela], termo: str) -> list[Tela]:
    """Filtro da busca do início: título, descrição ou grupo, sem diferenciar acento/maiúscula."""
    import unicodedata

    def norm(s: str) -> str:
        return "".join(c for c in unicodedata.normalize("NFKD", s.lower()) if not unicodedata.combining(c))

    partes = norm(termo).split()
    if not partes:
        return list(telas)
    return [t for t in telas if all(p in norm(f"{t.titulo} {t.descricao} {t.grupo}") for p in partes)]
