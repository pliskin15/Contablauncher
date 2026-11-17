"""
fiscal/resultados.py — o que cada ferramenta da Central Fiscal registra ao terminar (mensagem, métricas do
histórico e pendências) e pequenos cálculos que ficavam dentro da tela Tk (fiscal/painel.py).

Usado pela tela nova (ui_qt/fiscal.py) e pela antiga — os mesmos textos e números.
"""
from __future__ import annotations

import calendar
import csv

MAX_PENDENCIAS = 200   # limite de pendências gravadas por execução (o detalhe completo fica no Excel)


def resumo_tes(d: dict, alvos: list, referencia: str) -> tuple[str, dict]:
    comp = d["comparacoes"]
    ok = sum(r[4] == "Igual" for r in comp)
    msg = (f"{len(alvos)} filiais comparadas; {sum(r[6] for r in d['resumo'])} TES divergentes; "
           f"{len(d['ausencias'])} ausências; {len(d['diferencas'])} diferenças de campo.")
    pend = [f"{r[2]} / TES {r[3]}: {r[4]} ({r[6] or 'sem cadastro'})" for r in comp if r[4] != "Igual"][:MAX_PENDENCIAS]
    return msg, dict(total=len(comp), conformes=ok, divergencias=len(comp) - ok, filial=referencia, pendencias=pend)


def resumo_despesas(d: dict) -> tuple[str, dict]:
    res = d["resultado"]
    ok = sum(r[8] == "CONTA CORRETA" for r in res)
    msg = f"{len(res)} registros; {ok} CONTA CORRETA; {len(res) - ok} REVER CONTA."
    pend = [f"Filial {r[0]} / produto {r[1]} — {r[3][:60]}: {r[9]}" for r in res if r[8] != "CONTA CORRETA"][:MAX_PENDENCIAS]
    return msg, dict(total=len(res), conformes=ok, divergencias=len(res) - ok, pendencias=pend)


def resumo_devolucao(metricas: dict, txt: str) -> tuple[str, dict]:
    msg = (f"{metricas['divergencias']} divergências de itens; {metricas['revisao']} alertas para análise. "
           f"Texto ao fornecedor: {txt}")
    return msg, metricas


def resumo_conversor(registros: int, colunas: int, chaves) -> tuple[str, dict]:
    msg = f"{registros} registros em {colunas} colunas. Chaves e CNPJs preservados como texto."
    metricas = {"total": registros}
    if chaves:
        validas, invalidas = chaves
        msg += f"\nChaves com DV válido: {validas}; inválido: {invalidas}."
        metricas.update(total=validas + invalidas, conformes=validas, divergencias=invalidas)
    return msg, metricas


def dias_do_grafico(por_dia: dict, mes: str) -> list[tuple[str, int]]:
    """SF1: com um mês escolhido (AAAA-MM), todos os dias dele (zero onde não há nota); senão, só os dias com nota."""
    if mes and mes != "Todos":
        try:
            ano, m = map(int, mes.split("-"))
            datas = [f"{ano:04d}-{m:02d}-{d:02d}" for d in range(1, calendar.monthrange(ano, m)[1] + 1)]
        except (ValueError, IndexError):
            datas = sorted(por_dia)
    else:
        datas = sorted(por_dia)
    return [(d, por_dia.get(d, 0)) for d in datas]


def principais_horarios(por_hora: list, n: int = 8) -> str:
    horas = sorted(por_hora, key=lambda x: x[2], reverse=True)[:n]
    return ("Principais horários:  " + "   |   ".join(f"{d[8:10]}/{d[5:7]} {h}h: {q}" for d, h, q in horas)
            if horas else "Sem registros com data e hora válidas.")


def sugerir_participante(xml_path: str) -> str:
    """EFD: sugestão de código do participante (F + 5 primeiros dígitos do CNPJ do emitente); deve existir no 0150."""
    try:
        import xml.etree.ElementTree as ET
        ns = "{http://www.portalfiscal.inf.br/nfe}"
        cnpj = ET.parse(xml_path).getroot().find(f".//{ns}emit/{ns}CNPJ")
        return "F" + cnpj.text[:5] if cnpj is not None and cnpj.text else ""
    except Exception:
        return ""


def metricas_historico(dados: list, pend: list) -> dict:
    return {"execucoes": len(dados), "analisados": sum(r[6] for r in dados), "conformes": sum(r[7] for r in dados),
            "divergencias": sum(r[8] for r in dados), "alertas": sum(r[9] for r in dados),
            "abertas": sum(p[4] not in ("Corrigida", "Descartada") for p in pend)}


def exportar_historico_csv(linhas: list, destino: str) -> None:
    with open(destino, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["ID", "Data", "Módulo", "Arquivo", "Descrição", "Filial", "Total", "Conformes", "Divergências", "Alertas"])
        w.writerows(linhas)
