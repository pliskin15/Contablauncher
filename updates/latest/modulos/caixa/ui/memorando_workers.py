"""
ui/memorando_workers.py — workers (threads) do Memorando e Dinheiro Remetido
"""
from __future__ import annotations
from ui.workers_base import WorkerCancelavel
from PyQt6.QtCore import QThread, pyqtSignal
from core.calculos_memorando import (
    calcular_devolucoes_e_sucata_entradas, calcular_recebimentos_detalhados,
    calcular_saidas_diversas, calcular_vendas, valores_acerto_estoque,
)
from core.calculos_remessas import calcular_remessas
from core.calculos_vendas import calcular_dinheiro_remetido
from core.extratores_pdf import (
    extrair_dev_cartao_canc_portal_texto, extrair_valores_prazo_texto, tolerancia_do_pdf,
)
from core.helpers import parse_brl_to_float, preparar_dados, to_iso
from supabase_config import supabase
from theme import COLORS

import logging
log = logging.getLogger(__name__)

C = COLORS



# ─────────────────────────────────────────────────────────────────────────────
# WORKER MEMORANDO
# ─────────────────────────────────────────────────────────────────────────────

class MemorandoWorker(WorkerCancelavel):
    concluido = pyqtSignal(dict)
    status    = pyqtSignal(str)

    def __init__(self, pdf, loja, data):
        super().__init__()
        self._pdf = pdf; self._loja = loja; self._data = data

    def executar(self):
        self.status.emit("Extraindo PDF...")
        from core.livro_fiscal_logic import extrair_tabelas
        x_tol = tolerancia_do_pdf(self._pdf)          # PDF com palavras grudadas → leitura com tolerância
        df = preparar_dados(extrair_tabelas(self._pdf, x_tol))
        self.status.emit("Calculando vendas...")
        vendas, tc, tn, tg = calcular_vendas(df)
        self.status.emit("Calculando recebimentos...")
        receb, tr = calcular_recebimentos_detalhados(df)
        self.status.emit("Calculando saídas...")
        saidas, ts = calcular_saidas_diversas(df)
        dev, _    = calcular_devolucoes_e_sucata_entradas(df)
        self.status.emit("Calculando remessas...")
        remessas  = calcular_remessas(df, vendas, receb, saidas)
        vp        = extrair_valores_prazo_texto(self._pdf, x_tol)
        portal_str = extrair_dev_cartao_canc_portal_texto(self._pdf, x_tol)
        if portal_str:
            dev["DEV CARTAO CRED CANC PORTAL"] = parse_brl_to_float(portal_str)
        self.status.emit("Salvando...")
        self._upsert(df, self._loja, self._data)
        self.concluido.emit({
            "vendas":vendas,"total_cupom":tc,"total_nota":tn,"total_geral_vendas":tg,
            "receb":receb,"total_geral_receb":tr,"saidas":saidas,"total_geral_saidas":ts,
            "dev_sucata":dev,"remessas":remessas,"valores_prazo":vp,
            "loja":self._loja,"data":self._data,
            "acerto_estoque":valores_acerto_estoque(df),
        })

    def _upsert(self, df, loja, data):
        try:
            import pandas as pd
            desc   = df["DESCRIÇÃO"].astype(str).str.upper().str.strip()
            entrada = pd.to_numeric(df["ENTRADA"], errors="coerce").fillna(0.0)
            valor   = float(entrada[desc.str.contains("REMESSA DE DINHEIRO", na=False)].sum())
            supabase.schema("public").table("memorandos").upsert({
                "data": to_iso(data), "loja": str(loja).strip(),
                "valor_remessa_dinheiro": int(round(valor)), "fonte": "prisma",
            }, on_conflict="data,loja").execute()
        except Exception as e:
            log.exception("Erro em %s", __name__)
            log.warning(f"[WARN] upsert: {e}", exc_info=True)


# ─────────────────────────────────────────────────────────────────────────────
# WORKER DINHEIRO REMETIDO
# ─────────────────────────────────────────────────────────────────────────────

class DinheiroWorker(QThread):
    concluido = pyqtSignal(dict)
    erro      = pyqtSignal(str)
    def __init__(self, caminho, fundo_troco=None):
        super().__init__(); self._c = caminho; self._fundo = fundo_troco
    def run(self):
        try:
            r = calcular_dinheiro_remetido(self._c, fundo_troco=self._fundo)
            self.concluido.emit({
                "por_dia":r[0],"total_periodo":r[1],"total_anterior_val":r[2],
                "total_saldo_final_val":r[3],"sucata_total":r[4],"valor_lancado_dr":r[5],
                "valor_ajustado":r[6],"status_dr":r[7],"linhas_dr":r[8],
                "sobra_anterior":r[9],"fundo_troco":r[10],"filial":r[11],
            })
        except Exception as e:
            log.exception("Erro em %s", __name__)
            self.erro.emit(str(e))
