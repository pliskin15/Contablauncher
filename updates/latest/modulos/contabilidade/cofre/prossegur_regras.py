"""
cofre/prossegur_regras.py — conciliação do Cofre Prossegur (sem interface).

    conciliar   — por loja, agrupa os lançamentos pela data de crédito prevista (corte das 16h) e compara com o
                  crédito do banco daquela data (um dia errado não contamina os seguintes);
                  depósito × memorando dia a dia; ajustes manuais por cima
    recalcular  — status e diferenças do detalhe quando o usuário edita os valores
    valores_dia — depósito e memorando do dia clicado (dia intermediário de um grupo)
    credito_na_data / lancamentos_dia — o que o detalhe busca no banco
    ler_depositos — planilha de depósitos (Excel ou CSV), lojas pelo nome do cofre
    salvar_ajuste — grava o ajuste manual do detalhe

Usado pela tela antiga (prossegur/) e pela nova (ui_qt/cofre.py).
"""
from __future__ import annotations

from collections import defaultdict
from datetime import datetime, timedelta

import holidays
import pandas as pd

from cofre.comum import ColunasFaltando, MESES_PT, carregar_mapa, iguais  # noqa: F401
from core import database as db
from core.memorando_service import get_memorandos_por_loja_dia

TRANSPORTADORA = "prossegur"

HORA_CORTE = 16


def obter_data_credito_esperada(data_doc):
    return _proximo_util(data_doc)


def obter_janela_operacional(data_doc):

    inicio = data_doc.replace(
        hour=HORA_CORTE,
        minute=0,
        second=0,
        microsecond=0,
    )

    prox_util = obter_data_credito_esperada(data_doc)

    fim = prox_util.replace(
        hour=HORA_CORTE,
        minute=0,
        second=0,
        microsecond=0,
    )

    return inicio, fim, prox_util

FERIADOS_BR = holidays.Brazil(years=range(2024, 2030))

def _parse(s: str) -> datetime | None:
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y",
                "%d/%m/%Y %H:%M:%S", "%d-%m-%Y %H:%M:%S",
                "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(s.strip(), fmt)
        except ValueError:
            continue
    return None

def _proximo_util(dt: datetime) -> datetime:
    dt = dt + timedelta(days=1)
    while dt.weekday() >= 5 or dt.date() in FERIADOS_BR:
        dt = dt + timedelta(days=1)
    return dt

def _credito_esperado(dt: datetime) -> datetime:
    return _proximo_util(dt)

def _fmt_brl(v: float) -> str:
    return (
        f"R$ {abs(v):,.2f}"
        .replace(",", "X").replace(".", ",").replace("X", ".")
    )

def _fmt_date(dt: datetime) -> str:
    return dt.strftime("%d/%m/%Y")


HORA_CORTE_CRED = 16  # lançamentos após 16h contam no próximo dia útil (crédito)

# ──────────────────────────────────────────────────────────────────────────── #
#  Agrupamento lançamentos → créditos                                          #
# ──────────────────────────────────────────────────────────────────────────── #

# Horários de corte testados por loja (o corte do recolhimento varia por cofre:
# a maioria é 16h, mas há cofre com corte às 14h). Fica o que fecha mais dias;
# empate → o mais perto das 16h.
CORTES_CANDIDATOS_MIN = list(range(12 * 60, 18 * 60 + 1, 30))


def _data_efetiva(dt: datetime):
    """Data usada na grade: após o corte → próximo dia útil; antes → o próprio dia."""
    return _proximo_util(dt).date() if dt.hour >= HORA_CORTE_CRED else dt.date()


def _data_credito_prevista(dt: datetime, corte_min: int = HORA_CORTE_CRED * 60):
    """Dia em que o banco deve creditar o lançamento: dia útil antes do corte → mesmo dia;
    depois do corte, sábado, domingo ou feriado → próximo dia útil. corte_min = minutos desde 0h."""
    if dt.weekday() < 5 and dt.date() not in FERIADOS_BR and dt.hour * 60 + dt.minute < corte_min:
        return dt.date()
    return _proximo_util(dt).date()


def _detectar_corte(deps: list, cred: dict, tol: float = 0.01) -> int:
    def fechados(corte):
        soma: dict = defaultdict(float)
        for (dt, _s, v) in deps:
            soma[_data_credito_prevista(dt, corte)] += v
        return sum(abs(soma.get(d, 0.0) - c) <= tol for d, c in cred.items())
    padrao = HORA_CORTE_CRED * 60
    return max(CORTES_CANDIDATOS_MIN, key=lambda c: (fechados(c), -abs(c - padrao)))


def _agrupar_por_credito(deps: list, creds: list, tol: float = 0.01):
    """
    Casa os lançamentos (dt, data_doc, valor) de uma loja com os créditos do banco.

    O banco credita os lançamentos em fila (ordem de data/hora): cada crédito é uma
    sequência seguida de lançamentos, todos feitos até a data do crédito. Funciona em
    duas passadas:
      1. créditos em ordem de data: procura a sequência que soma exatamente o crédito a
         partir do fim da última sequência casada; pode pular lançamentos antigos (que
         já deviam ter sido creditados). Crédito que não fecha NÃO move a fila — assim
         um mês bagunçado (ex.: crédito sem os depósitos correspondentes) não impede
         os créditos seguintes de fecharem;
      2. cada crédito que não fechou fica com os lançamentos que sobraram entre as
         sequências casadas vizinhas e que estavam previstos até a data dele pelo horário
         de corte da loja (ver _detectar_corte) — divergente. Sem nenhum → crédito sem
         depósito (ex.: depósitos do mês anterior não importados).

    Retorna (grupos, sobras): grupos = [(dt_cred, "dd/mm/aaaa", valor, [lançamentos])]
    em ordem de data; sobras = lançamentos sem crédito.
    """
    cred: dict = {}
    dt_cred: dict = {}
    for (dt, _s, valor) in creds:
        cred[dt.date()] = cred.get(dt.date(), 0.0) + valor
        dt_cred[dt.date()] = dt
    corte = _detectar_corte(deps, cred, tol)
    deps = sorted(deps, key=lambda x: x[0])
    prev = [_data_credito_prevista(x[0], corte) for x in deps]

    def sequencia(inicio, d, valor):
        """Fim (exclusivo) da sequência deps[inicio:fim] que soma o valor, ou None."""
        acum = 0.0
        for j in range(inicio, len(deps)):
            if deps[j][0].date() > d:
                return None
            acum += deps[j][2]
            if abs(acum - valor) <= tol:
                return j + 1
            if acum > valor + tol:
                return None
        return None

    # 1ª passada: sequências exatas
    casado: dict = {}          # data do crédito → (inicio, fim)
    cursor = 0
    for d in sorted(cred):
        inicio = cursor
        while inicio < len(deps):
            fim = sequencia(inicio, d, cred[d])
            if fim is not None:
                casado[d] = (inicio, fim)
                cursor = fim
                break
            # só pula lançamento que já devia ter sido creditado até esta data
            if prev[inicio] > d:
                break
            inicio += 1

    usado = [False] * len(deps)
    for (inicio, fim) in casado.values():
        for j in range(inicio, fim):
            usado[j] = True

    # 2ª passada: créditos que não fecharam ficam com o que sobrou entre as vizinhas
    datas = sorted(cred)
    grupos = []
    for k, d in enumerate(datas):
        if d in casado:
            inicio, fim = casado[d]
            itens = deps[inicio:fim]
        else:
            de = max((casado[x][1] for x in datas[:k] if x in casado), default=0)
            ate = min((casado[x][0] for x in datas[k + 1:] if x in casado), default=len(deps))
            idx = [j for j in range(de, ate) if not usado[j] and prev[j] <= d]
            for j in idx:
                usado[j] = True
            itens = [deps[j] for j in idx]
        grupos.append((dt_cred[d], _fmt_date(dt_cred[d]), cred[d], itens))
    sobras = [deps[j] for j in range(len(deps)) if not usado[j]]
    return grupos, sobras


# ──────────────────────────────────────────────────────────────────────────── #
#  Motor de conciliação — Prossegur                                             #
# ──────────────────────────────────────────────────────────────────────────── #

def _carregar_memorandos_para(depositos: list[dict]) -> dict[tuple[str, str], float]:
    meses: set[tuple[int, int]] = set()
    lojas: set[str] = set()
    for d in depositos:
        dt = _parse(d.get("data_corte", ""))
        if dt:
            meses.add((dt.year, dt.month))
            lojas.add(str(int(str(d["loja"]))))
    mem_idx: dict[tuple[str, str], float] = {}
    for (ano, mes) in meses:
        parcial = get_memorandos_por_loja_dia(ano, mes, list(lojas))
        mem_idx.update(parcial)

    # ── Enriquece com ajustes manuais que têm memo_remessa salvo ──────────────
    # Isso garante que g1_ok seja calculado corretamente ANTES do bloco 4,
    # em vez de depender do patch tardio de sobrescrita de status.
    ajustes = db.get_ajustes("prossegur")   # {(loja, data_deposito): dados}
    for (loja, data_dep), aj in ajustes.items():
        memo_manual = aj.get("memo_remessa")
        if memo_manual is not None:
            # Só sobrescreve se o ajuste tiver um valor real de memorando
            mem_idx[(loja, data_dep)] = float(memo_manual)
    # ─────────────────────────────────────────────────────────────────────────

    return mem_idx

def conciliar():
    """
    Nova lógica de conciliação — Depósito Ajust. × Créditos esperados.

    Por loja, cada lançamento vai para a data de crédito prevista (dia útil
    antes das 16h → mesmo dia; depois, ou fim de semana/feriado → próximo dia
    útil) e o grupo daquela data é comparado com o crédito do banco no dia
    (ver _agrupar_por_credito). Soma igual dentro da tolerância → grupo OK.
    Cada grupo gera uma linha no painel; a linha carrega a lista de
    depósitos que participaram da soma ("depositos_ajust").
    """

    depositos_resumo = db.get_resumo_depositos_prossegur()
    lancamentos      = db.get_resumo_depositos_prossegur_com_hora()
    creditos         = db.get_creditos_prossegur()
    mem_idx          = _carregar_memorandos_para(depositos_resumo)

    TOL = 0.01

    def _iguais(a, b):
        return abs(float(a or 0) - float(b or 0)) <= TOL

    # =========================================================
    # 1. ÍNDICE DOCUMENTAL  (data_doc, loja) → total diário
    #    usado para comparação com memorando
    # =========================================================

    dep_doc_idx: dict[tuple[str, str], float] = defaultdict(float)

    for d in depositos_resumo:
        loja_d = str(int(str(d["loja"])))
        dt_d   = _parse(d["data_corte"])
        if not dt_d:
            continue
        data_doc = _fmt_date(dt_d)
        dep_doc_idx[(data_doc, loja_d)] += float(d["total"])

    # ─────────────────────────────────────────────────────────────────

    # =========================================================
    # 1b. FILA DE LANÇAMENTOS INDIVIDUAIS por loja
    #     ordenada por data_hora — acumula lançamento a lançamento
    #     até igualar cada crédito (sem agrupar por dia)
    # =========================================================

    deps_por_loja: dict[str, list] = defaultdict(list)

    for lanc in lancamentos:
        loja = str(int(str(lanc["loja"])))
        dt   = _parse(lanc.get("data_hora") or lanc.get("data_deposito") or "")
        if not dt:
            continue
        data_doc = _fmt_date(dt)
        deps_por_loja[loja].append((dt, data_doc, float(lanc["valor"])))

    for loja in deps_por_loja:
        deps_por_loja[loja].sort(key=lambda x: x[0])

    # =========================================================
    # 2. ÍNDICE DE CRÉDITOS  (data_cred, loja) → total
    #    e lista ordenada de créditos por loja
    # =========================================================

    cred_idx: dict[tuple[str, str], float] = defaultdict(float)
    creds_por_loja: dict[str, list] = defaultdict(list)

    for c in creditos:
        loja      = str(int(str(c["loja"])))
        dt        = _parse(str(c["data"]))
        if not dt:
            continue
        data_cred = _fmt_date(dt)
        valor     = float(c["debito"])
        cred_idx[(data_cred, loja)] += valor
        creds_por_loja[loja].append((dt, data_cred, valor))

    for loja in creds_por_loja:
        creds_por_loja[loja].sort(key=lambda x: x[0])

    # =========================================================
    # 3. AGRUPAMENTO  depósitos → créditos  (por loja)
    # =========================================================

    linhas = []

    todas_lojas = set(deps_por_loja.keys()) | set(creds_por_loja.keys())

    for loja in sorted(todas_lojas, key=lambda x: int(x) if x.isdigit() else x):

        grupos, sobras = _agrupar_por_credito(deps_por_loja.get(loja, []),
                                              creds_por_loja.get(loja, []))

        for (dt_cred, data_cred_str, valor_cred, deps_brutos) in grupos:

            deps_do_grupo: list[dict] = [{
                # data_efetiva: usada para colorir o quadrinho correto na grade
                # (nunca depois do crédito: lançamento perto do corte creditado no mesmo dia)
                "data_deposito": min(_data_efetiva(dt_dep), dt_cred.date()).strftime("%d/%m/%Y"),
                # data_doc: data documental original, usada para buscar dep_doc_idx e memorando
                "data_doc":      data_dep_str,
                "valor":         valor_dep,
            } for (dt_dep, data_dep_str, valor_dep) in deps_brutos]
            acum = round(sum(d["valor"] for d in deps_do_grupo), 2)

            # ─── Grupo 1: Documental × Memorando ─────────────────────
            # dep×memo é verificado DIA A DIA — cada data documental
            # tem seu próprio memorando e não deve ser somada com outras.
            # g1_ok só é True se TODOS os dias do grupo passarem.
            if deps_do_grupo:
                data_ref   = deps_do_grupo[-1]["data_deposito"]
                dias_grupo = set(d["data_deposito"] for d in deps_do_grupo)
                dias_doc   = set(d["data_doc"]       for d in deps_do_grupo)
            else:
                data_ref   = data_cred_str
                dias_grupo = set()
                dias_doc   = set()

            # Dias documentais cujo depósito migrou para o dia seguinte (hora >= corte):
            # data_doc != data_efetiva → o memorando pertence ao dia efetivo, não ao doc.
            # Esses dias NÃO devem ser exigidos no mem_idx pelo data_doc original.
            dias_doc_migrados = {
                d["data_doc"]
                for d in deps_do_grupo
                if d["data_doc"] != d["data_deposito"]
            }

            # Para exibição no modal do dia de fechamento, usa o total do dia documental
            # correspondente à data de referência (não soma todos os dias do grupo)
            data_doc_ref = deps_do_grupo[-1]["data_doc"] if deps_do_grupo else data_ref
            total_dep    = dep_doc_idx.get((data_doc_ref, loja), 0.0)
            total_memo   = float(mem_idx.get((loja, data_doc_ref), 0.0))
            tem_memo      = (loja, data_doc_ref) in mem_idx
            dif_dep_memo  = total_dep - total_memo

            # g1_ok: todos os dias documentais do grupo precisam bater com o memorando,
            # EXCETO os dias cujo depósito migrou de dia (hora >= corte) — esses não
            # têm memorando próprio no data_doc original e não devem penalizar o grupo.
            g1_ok = tem_memo and _iguais(total_dep, total_memo) and all(
                d in dias_doc_migrados  # migrado → isento de verificação
                or (
                    (loja, d) in mem_idx
                    and _iguais(dep_doc_idx.get((d, loja), 0.0), float(mem_idx.get((loja, d), 0.0)))
                )
                for d in dias_doc
            )

            # ─── Status por dia (bloco 1 individual) ──────────────────
            # Cada quadrinho do grupo recebe a cor do seu próprio dep×memo,
            # exceto o último dia que carrega também o resultado do bloco 2.
            # Constrói mapeamento data_efetiva → data_doc para a busca correta
            status_por_dia: dict[str, str] = {}
            data_efetiva_para_doc: dict[str, str] = {
                d["data_deposito"]: d["data_doc"] for d in deps_do_grupo
            }
            for dia_ef in dias_grupo:
                dia_doc      = data_efetiva_para_doc.get(dia_ef, dia_ef)
                dep_dia      = dep_doc_idx.get((dia_doc, loja), 0.0)
                memo_dia     = float(mem_idx.get((loja, dia_doc), 0.0))
                tem_memo_dia = (loja, dia_doc) in mem_idx
                # Dia migrado (hora >= corte): data_doc != data_efetiva.
                # O memorando desse dia existe sob data_efetiva, não data_doc,
                # portanto não penalizamos o quadrinho com "divergente" por ausência.
                dia_migrado = (dia_doc != dia_ef)
                if dia_migrado:
                    # Para dias migrados usamos a data efetiva para buscar o memo
                    memo_ef  = float(mem_idx.get((loja, dia_ef), 0.0))
                    tem_ef   = (loja, dia_ef) in mem_idx
                    dep_ef   = dep_doc_idx.get((dia_ef, loja), 0.0)
                    if not tem_ef:
                        # Memorando do dia efetivo ainda não existe → pendente, não divergente
                        status_por_dia[dia_ef] = "divergente"
                    elif _iguais(dep_ef, memo_ef) and dep_ef > 0:
                        status_por_dia[dia_ef] = "ok"
                    else:
                        status_por_dia[dia_ef] = "divergente"
                elif not tem_memo_dia:
                    status_por_dia[dia_ef] = "divergente"
                elif _iguais(dep_dia, memo_dia) and dep_dia > 0:
                    status_por_dia[dia_ef] = "ok"
                else:
                    status_por_dia[dia_ef] = "divergente"

            # ─── Grupo 2: Depósito Ajust. × Crédito ──────────────────
            total_dep_ajust = acum
            total_cred      = valor_cred
            dif_dep_cred    = total_dep_ajust - total_cred
            g2_ok           = _iguais(total_dep_ajust, total_cred) and total_dep_ajust > 0

            # ─── Status ───────────────────────────────────────────────
            if total_dep_ajust == 0.0:
                status = "sem_credito"   # crédito sem depósito
            elif not tem_memo:
                status = "divergente"
            elif g1_ok and g2_ok:
                status       = "ok"
                dif_dep_memo = 0.0
                dif_dep_cred = 0.0
            else:
                status = "divergente"

            # O dia de referência (último do grupo) carrega o status do grupo inteiro
            status_por_dia[data_ref] = status

            linhas.append({
                # data de referência da linha no painel = data do último dep do grupo
                "data_deposito":         data_ref,
                "data_credito_esperada": data_cred_str,
                "loja":                  loja,

                # todas as datas que compõem o grupo (para colorir todos os quadrinhos)
                "datas_grupo": sorted(dias_grupo) if dias_grupo else [data_ref],

                # status individual por dia — usado para colorir cada quadrinho
                "status_por_dia": status_por_dia,

                # grupo 1
                "total_deposito":  total_dep,
                "memo_remessa":    total_memo,
                "dif_dep_memo":    dif_dep_memo,

                # grupo 2
                "total_deposito_cred": total_dep_ajust,
                "total_credito":       total_cred,
                "dif_dep_cred":        dif_dep_cred,

                # lista dos depósitos que compõem o ajuste
                "depositos_ajust": deps_do_grupo,

                "status":     status,
                "observacao": "",
            })

        # ─── Depósitos que sobraram (não casaram com nenhum crédito) ──
        # Uma linha por dia: o painel tem um quadrinho por loja/dia, então com uma linha por lançamento só o
        # último aparecia (loja 39, 01/12/2026: R$ 205,00 em vez de R$ 505,00).
        sobras_por_dia: dict[str, list[float]] = defaultdict(list)
        for (_dt, data_dep_str, valor_dep) in sobras:
            sobras_por_dia[data_dep_str].append(valor_dep)

        for data_dep_str, valores in sobras_por_dia.items():
            total_dep   = round(dep_doc_idx.get((data_dep_str, loja), 0.0), 2)   # o dia todo, como o memorando
            sem_credito = round(sum(valores), 2)                                 # só o que o banco não creditou
            total_memo  = float(mem_idx.get((loja, data_dep_str)) or 0.0)
            linhas.append({
                "data_deposito":         data_dep_str,
                "data_credito_esperada": "",
                "loja":                  loja,
                "total_deposito":        total_dep,
                "memo_remessa":          total_memo,
                "dif_dep_memo":          total_dep - total_memo,
                "total_deposito_cred":   sem_credito,
                "total_credito":         0.0,
                "dif_dep_cred":          sem_credito,
                "depositos_ajust":       [{"data_deposito": data_dep_str, "valor": v} for v in valores],
                "status":                "sem_credito",
                "observacao":            "",
            })

    # =========================================================
    # 4. Aplica ajustes manuais salvos em conciliacao_ajustes
    #    (sobrescreve o que o motor calculou automaticamente)
    # =========================================================

    ajustes = db.get_ajustes("prossegur")  # {(loja, data_deposito): dados}

    for linha in linhas:
        chave = (str(linha["loja"]), linha["data_deposito"])
        aj = ajustes.get(chave)
        if not aj:
            continue
        # Sobrescreve apenas os campos que foram editados manualmente
        if aj.get("status"):
            linha["status"] = aj["status"]
        if aj.get("observacao") is not None:
            linha["observacao"] = aj["observacao"]
        if aj.get("data_credito_esperada"):
            linha["data_credito_esperada"] = aj["data_credito_esperada"]
        if aj.get("total_deposito") is not None:
            linha["total_deposito"] = aj["total_deposito"]
        if aj.get("total_credito") is not None:
            linha["total_credito"] = aj["total_credito"]
        if aj.get("memo_remessa") is not None:
            linha["memo_remessa"] = aj["memo_remessa"]
        if aj.get("dif_dep_memo") is not None:
            linha["dif_dep_memo"] = aj["dif_dep_memo"]
        if aj.get("dif_dep_cred") is not None:
            linha["dif_dep_cred"] = aj["dif_dep_cred"]

    # =========================================================
    # 5. Ordena linhas finais: data_deposito → loja
    # =========================================================

    def _sort_key(l):
        d = _parse(l["data_deposito"]) if l["data_deposito"] != "—" else datetime.max
        n = int(l["loja"]) if str(l["loja"]).isdigit() else 0
        return (d, n)

    linhas.sort(key=_sort_key)

    return linhas


# ──────────────────────────────────────────────────────────────────────────── #
#  Detalhe (edição manual)                                                      #
# ──────────────────────────────────────────────────────────────────────────── #

def valores_dia(linha: dict, data_clicada: str | None) -> tuple[float, float]:
    """(total depósito do dia, memorando do dia) para o detalhe.
    Dia intermediário de um grupo: busca no banco o total documental e o memorando só daquele dia."""
    if data_clicada and data_clicada != linha.get("data_deposito"):
        loja_str = str(int(str(linha["loja"])))
        lancamentos = db.get_resumo_depositos_prossegur_com_hora()
        total_dep_dia = sum(
            float(l["valor"])
            for l in lancamentos
            if str(l["loja"]) == loja_str
            and l.get("data_deposito") == data_clicada   # usa data documental, igual ao dep_doc_idx
        )
        dt_click = _parse(data_clicada)
        mem_parcial = get_memorandos_por_loja_dia(
            dt_click.year, dt_click.month, [loja_str]
        ) if dt_click else {}
        memo_dia = float(mem_parcial.get((loja_str, data_clicada), 0.0))
    else:
        total_dep_dia = linha.get("total_deposito", 0.0)
        memo_dia      = linha.get("memo_remessa") or 0.0
    return total_dep_dia, memo_dia


def recalcular(dep: float, dep_cred: float, cred: float, memo: float,
               dia_intermediario: bool) -> tuple[str, float, float]:
    """(status, dif dep×memo, dif dep×crédito) depois de editar os valores no detalhe."""
    g1_ok = memo > 0 and iguais(dep, memo)
    g2_ok = cred > 0 and iguais(dep_cred, cred)

    # Dia intermediário de grupo: o bloco 2 (ajust. × crédito) representa
    # o grupo inteiro e não deve puxar o status deste dia para divergente.
    # O status aqui reflete apenas se o bloco 1 (dep×memo) deste dia está OK.
    if dia_intermediario:
        if memo == 0.0:
            status = "divergente"
        elif g1_ok:
            status = "ok"
        else:
            status = "divergente"
    else:
        if cred == 0.0:
            status = "sem_credito"
        elif memo == 0.0:
            status = "divergente"
        elif g1_ok and g2_ok:
            status = "ok"
        else:
            status = "divergente"

    dif_memo = 0.0 if g1_ok else abs(dep - memo)
    dif_cred = 0.0 if g2_ok else abs(dep_cred - cred)
    return status, dif_memo, dif_cred


def credito_na_data(data: str, loja) -> float:
    """Soma dos créditos da loja na data (DD/MM/AAAA) — ao trocar a data de crédito esperada no detalhe."""
    total = 0.0
    for c in db.get_creditos_prossegur():
        data_c = _fmt_date(_parse(str(c["data"])))
        if data_c == data and str(c["loja"]) == str(loja):
            total += float(c["debito"])
    return total


def lancamentos_dia(loja, data: str) -> list[dict]:
    """Lançamentos (data/hora e valor) da loja no dia — 'Total depósito (dia)' do detalhe."""
    saida = []
    for l in db.get_resumo_depositos_prossegur_com_hora():
        if str(l["loja"]) != str(loja):
            continue
        dt = _parse(l["data_hora"])
        if not dt:
            continue
        if dt.strftime("%d/%m/%Y") != data:
            continue
        saida.append({"data_hora": dt.strftime("%d/%m/%Y %H:%M:%S"), "valor": l["valor"]})
    return saida


def salvar_ajuste(linha: dict, data_exibida: str, dep: float, dep_cred: float, cred: float, memo: float,
                  status: str, dif_memo: float, dif_cred: float, observacao: str, data_credito: str) -> None:
    """Atualiza a linha e grava o ajuste (chave: loja + data exibida no detalhe)."""
    linha["total_deposito"]        = dep
    linha["total_deposito_cred"]   = dep_cred
    linha["total_credito"]         = cred
    linha["memo_remessa"]          = memo
    linha["dif_dep_memo"]          = dif_memo
    linha["dif_dep_cred"]          = dif_cred
    linha["status"]                = status
    linha["observacao"]            = observacao.strip()
    linha["data_credito_esperada"] = data_credito
    db.salvar_ajuste(TRANSPORTADORA, str(linha["loja"]), data_exibida, {
        "total_deposito":        linha["total_deposito"],
        "total_credito":         linha["total_credito"],
        "memo_remessa":          linha["memo_remessa"],
        "dif_dep_memo":          dif_memo,
        "dif_dep_cred":          dif_cred,
        "status":                status,
        "observacao":            linha["observacao"],
        "data_credito_esperada": data_credito,
    })


# ──────────────────────────────────────────────────────────────────────────── #
#  Painel: filtros                                                              #
# ──────────────────────────────────────────────────────────────────────────── #

def filtrar(linhas: list[dict], status: str, uf: str, mes: int | None, ano: int | None,
            loja_uf: dict[str, str]) -> list[dict]:
    """status 'todos' | ok | divergente | sem_credito; uf 'Todas' | UF; mes/ano None = todos."""
    exibir = []
    for l in linhas:
        if status != "todos" and l["status"] != status:
            continue
        if uf != "Todas":
            if loja_uf.get(str(l["loja"]), "") != uf:
                continue
        if mes is not None or ano is not None:
            data_dep = l.get("data_deposito")
            if not data_dep or data_dep == "—":
                continue
            dt = _parse(data_dep)
            if not dt:
                continue
            if mes is not None and dt.month != mes:
                continue
            if ano is not None and dt.year != ano:
                continue
        exibir.append(l)
    return exibir


def anos(linhas: list[dict]) -> list[str]:
    a = set()
    for l in linhas:
        if l["data_deposito"] == "—":
            continue
        dt = _parse(l["data_deposito"])
        if dt:
            a.add(str(dt.year))
    return sorted(a, reverse=True)


# ──────────────────────────────────────────────────────────────────────────── #
#  Depósitos (planilha)                                                         #
# ──────────────────────────────────────────────────────────────────────────── #

def lojas_por_nome(nome_cofre: str, mapa: dict | None = None) -> list[str]:
    """Lojas a partir do nome do cofre Prossegur."""
    mapa = carregar_mapa() if mapa is None else mapa
    return mapa.get("prossegur_map", {}).get(nome_cofre.strip(), [])


def normalizar_data(s: str) -> str:
    """
    Normaliza a data da planilha para dd/mm/yyyy.
    Aceita formatos como '01-01-2026 04:06:00', '2026-01-01', '01/01/2026', etc.
    """
    s = str(s).strip()
    formatos = (
        "%d-%m-%Y %H:%M:%S",
        "%Y-%m-%d %H:%M:%S",
        "%d/%m/%Y %H:%M:%S",
        "%d-%m-%Y",
        "%Y-%m-%d",
        "%d/%m/%Y",
    )
    for fmt in formatos:
        try:
            return datetime.strptime(s, fmt).strftime("%d/%m/%Y")
        except ValueError:
            continue
    return s   # devolve como está se não reconhecer


def ler_depositos(path: str) -> tuple[list[dict], set[str]]:
    """(registros para db.insert_depositos_prossegur, nomes de cofre sem mapeamento no JSON)."""
    if path.lower().endswith(".csv"):
        df = pd.read_csv(path, dtype=str)
    else:
        df = pd.read_excel(path, dtype=str)

    df.columns = [c.strip() for c in df.columns]

    required = {"Data da transação", "Nome do Cash Today", "Montante"}
    missing = required - set(df.columns)
    if missing:
        raise ColunasFaltando(f"Faltando: {', '.join(missing)}\n\n"
                              f"Colunas encontradas:\n{', '.join(df.columns)}")

    # Se a coluna 'Tipo de transação' existir, filtra só Depósito; senão importa tudo
    if "Tipo de transação" in df.columns:
        df = df[df["Tipo de transação"].str.strip().str.lower() == "depósito"].copy()

    df["Montante"] = pd.to_numeric(
        # texto (object no pandas 2, StringDtype no pandas 3): vírgula decimal vira ponto
        df["Montante"].str.replace(",", ".")
        if df["Montante"].dtype == object or pd.api.types.is_string_dtype(df["Montante"])
        else df["Montante"],
        errors="coerce"
    ).fillna(0.0)

    mapa = carregar_mapa()
    registros = []
    nao_mapeados = set()
    for _, row in df.iterrows():
        nome_cofre = str(row["Nome do Cash Today"]).strip()
        data_raw   = str(row["Data da transação"]).strip()
        data_dep   = normalizar_data(data_raw)
        montante   = float(row["Montante"])
        tipo       = str(row.get("Tipo de transação", "Depósito")).strip()
        depositante= str(row.get("Nome do usuario",  "")).strip()
        cliente    = str(row.get("Nome do cliente",  "")).strip()
        moeda      = str(row.get("Moeda", "BRL")).strip()

        lojas = lojas_por_nome(nome_cofre, mapa)
        if not lojas:
            nao_mapeados.add(nome_cofre)
            # mesmo sem mapeamento, salva com loja=None para não perder
            lojas = [None]

        for loja in lojas:
            registros.append({
                "data_deposito": data_dep,
                "data_hora":     data_raw,
                "nome_cofre":    nome_cofre,
                "loja":          loja,
                "valor":         montante,
                "tipo":          tipo,
                "depositante":   depositante,
                "cliente":       cliente,
                "moeda":         moeda,
            })
    return registros, nao_mapeados


def remapear_lojas() -> int | None:
    """Aplica o mapa atual aos depósitos sem loja. None se o mapa estiver vazio."""
    mapa = carregar_mapa().get("prossegur_map", {})
    if not mapa:
        return None
    return db.remapear_lojas_prossegur(mapa)
