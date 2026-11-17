"""
prossegur/painel.py
Painel de conciliação — Prossegur
Grade visual interativa: eixo Y = lojas, eixo X = datas de depósito.
Filtros: status, regional (UF), mês/ano.
"""

import tkinter as tk
from tkinter import ttk
from datetime import datetime, timedelta
import calendar

from core import ui_theme as theme
from core import database as db
# conciliação, datas, corte das 16h e recálculo do detalhe: cofre/prossegur_regras.py (os mesmos da tela nova)
from cofre.prossegur_regras import (  # noqa: F401
    FERIADOS_BR, HORA_CORTE, HORA_CORTE_CRED, MESES_PT, _credito_esperado, _fmt_brl, _fmt_date, _parse,
    _proximo_util, conciliar, credito_na_data, obter_data_credito_esperada, obter_janela_operacional, recalcular,
    salvar_ajuste, valores_dia,
)
from cofre.comum import loja_uf

LOJA_UF: dict[str, str] = loja_uf()


# ──────────────────────────────────────────────────────────────────────────── #
#  Constantes visuais                                                           #
# ──────────────────────────────────────────────────────────────────────────── #

STATUS_LABEL = {
    "ok":           "✔  OK",
    "divergente":   "⚠  Divergente",
    "sem_credito":  "✘  Sem crédito",
    "sem_deposito": "?  Sem depósito",
}
STATUS_COLOR = {
    "ok":           theme.ACCENT_GREEN,
    "divergente":   theme.ACCENT_ORANGE,
    "sem_credito":  theme.ACCENT_RED,
    "sem_deposito": "#9b9b9b",
}

CHIP_W     = 30
CHIP_H     = 20
CHIP_PAD_X = 7
CHIP_PAD_Y = 5
CHIP_VAZIO = theme.SURFACE2
HEADER_X   = 32
HEADER_Y   = 115


# ──────────────────────────────────────────────────────────────────────────── #
#  Janela de detalhe                                                            #
# ──────────────────────────────────────────────────────────────────────────── #
class DepositosWindow(tk.Toplevel):

    def __init__(self, parent, loja, data_ini, data_fim=None):
        super().__init__(parent)

        self.title("Depósitos")
        self.geometry("900x500")

        self.configure(bg=theme.BG_APP)

        tree = ttk.Treeview(
            self,
            columns=("hora", "valor"),
            show="headings"
        )

        tree.heading("hora", text="Hora")
        tree.heading("valor", text="Valor")

        tree.column("hora", width=180)
        tree.column("valor", width=140, anchor="e")

        tree.pack(fill="both", expand=True)

        lancamentos = db.get_resumo_depositos_prossegur_com_hora()

        for l in lancamentos:

            loja_l = str(l["loja"])

            if loja_l != str(loja):
                continue

            dt = _parse(l["data_hora"])

            if not dt:
                continue

            data_l = dt.strftime("%d/%m/%Y")

            if data_fim:
                if not (data_ini <= data_l <= data_fim):
                    continue
            else:
                if data_l != data_ini:
                    continue

            tree.insert(
                "",
                "end",
                values=(
                    dt.strftime("%d/%m/%Y %H:%M:%S"),
                    _fmt_brl(l["valor"])
                )
            )

class DepositosAjustWindow(tk.Toplevel):
    """
    Exibe os depósitos que compõem o grupo 'Depósito ajust.' de uma linha.
    Recebe a lista depositos_ajust: [{data_deposito, valor}, ...]
    """

    def __init__(self, parent, loja, depositos: list[dict]):
        super().__init__(parent)
        self.title(f"Depósitos Ajust. — Loja {loja}")
        self.geometry("520x400")
        self.configure(bg=theme.BG_APP)
        theme.apply_theme(self)

        header = tk.Frame(self, bg=theme.PRIMARY)
        header.pack(fill="x")
        tk.Label(
            header,
            text=f"  Loja {loja}  ·  Depósitos que compõem o grupo",
            bg=theme.PRIMARY, fg="white",
            font=("Segoe UI Semibold", 11), pady=9, anchor="w",
        ).pack(fill="x", padx=12)

        tree = ttk.Treeview(
            self,
            columns=("data", "valor"),
            show="headings",
        )
        tree.heading("data",  text="Data depósito")
        tree.heading("valor", text="Valor")
        tree.column("data",  width=200)
        tree.column("valor", width=180, anchor="e")
        tree.pack(fill="both", expand=True, padx=10, pady=10)

        total = 0.0
        for d in depositos:
            val = float(d["valor"])
            total += val
            tree.insert(
                "", "end",
                values=(d["data_deposito"], _fmt_brl(val)),
            )

        # rodapé com total
        footer = tk.Frame(self, bg=theme.CARD_BG, pady=6)
        footer.pack(fill="x")
        tk.Label(
            footer,
            text=f"Total:  {_fmt_brl(total)}",
            bg=theme.CARD_BG, fg=theme.FG_TEXT,
            font=("Segoe UI Semibold", 10),
            anchor="e",
        ).pack(side="right", padx=16)
        tk.Label(
            footer,
            text=f"{len(depositos)} depósito(s)",
            bg=theme.CARD_BG, fg=theme.FG_MUTED,
            font=("Segoe UI", 9),
            anchor="w",
        ).pack(side="left", padx=16)


class DetalheCell(tk.Toplevel):
    def __init__(self, parent, linha: dict, data_clicada: str | None = None, on_save=None):
        super().__init__(parent)

        # Se a linha representa um grupo multi-dia, usa a data clicada para
        # mostrar o total documental e o memorando só daquele dia.
        # O bloco Depósito (ajust.) × Crédito sempre exibe o total do grupo.
        data_exibida = data_clicada or linha["data_deposito"]

        total_dep_dia, memo_dia = valores_dia(linha, data_clicada)

        self.title(f"Loja {linha['loja']}  ·  {data_exibida}")
        self.geometry("480x580")
        self.resizable(False, False)
        self.configure(bg=theme.BG_APP)
        theme.apply_theme(self)

        self._dep       = tk.DoubleVar(value=total_dep_dia)
        self._dep_cred  = tk.DoubleVar(value=linha.get("total_deposito_cred", linha.get("total_deposito", 0.0)))
        self._cred      = tk.DoubleVar(value=linha.get("total_credito", 0.0))
        self._memo      = tk.DoubleVar(value=memo_dia)
        self._data_cred = tk.StringVar(value=linha.get("data_credito_esperada", ""))
        self._linha        = linha
        self._data_exibida = data_exibida
        self._on_save      = on_save
        # True quando estamos vendo um dia intermediário do grupo (não o dia de fechamento)
        self._dia_intermediario = (
            data_clicada is not None
            and data_clicada != linha.get("data_deposito")
        )

        self._build(linha, data_exibida)
        self._recalcular()   # recalcula status com dep/memo do dia clicado
        self._center(parent)

    def _fmt(self, v: float) -> str:
        return f"R$ {abs(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

    def _recalcular(self, *_):
        status, dif_memo, dif_cred = recalcular(self._dep.get(), self._dep_cred.get(), self._cred.get(),
                                                self._memo.get(), getattr(self, "_dia_intermediario", False))

        def _fmt_dif(v):
            return "Zerado" if abs(v) < 0.02 else self._fmt(v)

        self._lbl_dif_memo.configure(text=_fmt_dif(dif_memo))
        self._lbl_dif_cred.configure(text=_fmt_dif(dif_cred))
        self._lbl_status.configure(text=STATUS_LABEL[status], fg=STATUS_COLOR[status])
        self._cur_status   = status
        self._cur_dif_memo = dif_memo
        self._cur_dif_cred = dif_cred

    def _atualizar_credito_por_data(self):
        data = self._data_cred.get().strip()
        loja = str(self._linha["loja"])

        try:
            datetime.strptime(data, "%d/%m/%Y")
        except ValueError:
            return

        total = credito_na_data(data, loja)

        self._cred.set(total)
        self._recalcular()    

    def _make_edit_row(self, body, label: str, var: tk.DoubleVar, bg: str):
        row = tk.Frame(body, bg=bg)
        row.pack(fill="x")
        tk.Label(row, text=label, bg=bg, fg=theme.FG_MUTED,
                 font=("Segoe UI", 10), anchor="w",
                 width=24, pady=7).pack(side="left", padx=10)
        right = tk.Frame(row, bg=bg)
        right.pack(side="right", padx=10)
        lbl = tk.Label(right, text=self._fmt(var.get()),
                       bg=bg, fg=theme.FG_TEXT, font=("Segoe UI Semibold", 10),cursor="hand2")
        lbl.pack(side="left")
        pen = tk.Label(right, text=" ✏", bg=bg, fg=theme.FG_MUTED,
                       font=("Segoe UI", 9), cursor="hand2")
        pen.pack(side="left")

        def _start_edit(e=None):
            lbl.pack_forget()
            pen.pack_forget()
            entry = tk.Entry(right, textvariable=var, width=12,
                             font=("Segoe UI Semibold", 10),
                             bg=theme.SURFACE2, fg=theme.FG_TEXT,
                             insertbackground=theme.FG_TEXT,
                             relief="flat", bd=0)
            entry.pack(side="left")
            entry.focus_set()
            entry.select_range(0, "end")

            def _finish(e=None):
                try:
                    raw = entry.get().strip().replace("R$", "").strip()
                    if "," in raw:
                        raw = raw.replace(".", "").replace(",", ".")
                    var.set(float(raw))
                except ValueError:
                    pass
                lbl.configure(text=self._fmt(var.get()))
                entry.destroy()
                lbl.pack(side="left")
                pen.pack(side="left")
                self._recalcular()

            entry.bind("<Return>", _finish)
            entry.bind("<FocusOut>", _finish)

        pen.bind("<Button-1>", _start_edit)
        lbl.bind("<Double-1>", _start_edit)
        
        def _abrir_depositos(e=None):

            if "depósito" not in label.lower():
                return

            loja = self._linha["loja"]
            data = self._linha["data_deposito"]

            if "ajust" in label.lower():
                # Abre janela mostrando exatamente os depósitos que compõem o grupo
                deps = self._linha.get("depositos_ajust") or []
                DepositosAjustWindow(self, loja, deps)
            else:
                DepositosWindow(self, loja, data)

        lbl.bind("<Button-1>", _abrir_depositos)
        

    def _make_date_edit_row(self, body, label: str, var: tk.StringVar, bg: str):
        row = tk.Frame(body, bg=bg)
        row.pack(fill="x")
        tk.Label(row, text=label, bg=bg, fg=theme.FG_MUTED,
                 font=("Segoe UI", 10), anchor="w",
                 width=24, pady=7).pack(side="left", padx=10)
        right = tk.Frame(row, bg=bg)
        right.pack(side="right", padx=10)
        lbl = tk.Label(right, text=var.get(),
                       bg=bg, fg=theme.FG_TEXT, font=("Segoe UI Semibold", 10))
        lbl.pack(side="left")
        pen = tk.Label(right, text=" ✏", bg=bg, fg=theme.FG_MUTED,
                       font=("Segoe UI", 9), cursor="hand2")
        pen.pack(side="left")

        def _start_edit(e=None):
            lbl.pack_forget()
            pen.pack_forget()
            entry = tk.Entry(right, textvariable=var, width=12,
                             font=("Segoe UI Semibold", 10),
                             bg=theme.SURFACE2, fg=theme.FG_TEXT,
                             insertbackground=theme.FG_TEXT,
                             relief="flat", bd=0)
            entry.pack(side="left")
            entry.focus_set()
            entry.select_range(0, "end")

            def _finish(e=None):
                txt = entry.get().strip()
                try:
                    datetime.strptime(txt, "%d/%m/%Y")
                    var.set(txt)
                    self._atualizar_credito_por_data()
                except ValueError:
                    pass
                lbl.configure(text=var.get())
                entry.destroy()
                lbl.pack(side="left")
                pen.pack(side="left")

            entry.bind("<Return>", _finish)
            entry.bind("<FocusOut>", _finish)

        pen.bind("<Button-1>", _start_edit)
        lbl.bind("<Double-1>", _start_edit)

    def _build(self, l: dict, data_exibida: str | None = None):
        data_exibida = data_exibida or l["data_deposito"]
        cor = STATUS_COLOR[l["status"]]

        header = tk.Frame(self, bg=cor)
        header.pack(fill="x")
        tk.Label(
            header,
            text=f"  Loja {l['loja']}   ·   {data_exibida}",
            bg=cor, fg="white",
            font=("Segoe UI Semibold", 11), pady=10, anchor="w",
        ).pack(fill="x", padx=12)

        body = tk.Frame(self, bg=theme.CARD_BG)
        body.pack(fill="both", expand=True, padx=14, pady=10)

        def _static_row(label, valor, idx):
            bg = theme.CARD_BG if idx % 2 == 0 else theme.SURFACE2
            row = tk.Frame(body, bg=bg)
            row.pack(fill="x")
            tk.Label(row, text=label, bg=bg, fg=theme.FG_MUTED,
                     font=("Segoe UI", 10), anchor="w",
                     width=24, pady=7).pack(side="left", padx=10)
            tk.Label(row, text=valor, bg=bg, fg=theme.FG_TEXT,
                     font=("Segoe UI Semibold", 10),
                     anchor="e").pack(side="right", padx=10)

        _static_row("Data depósito", data_exibida, 0)
        self._make_date_edit_row(body, "Data crédito esperada", self._data_cred, theme.SURFACE2)

        row_idx = 2

        # ── Grupo 1: Depósito × Memorando ─────────────────────────────────
        sep1_bg = theme.CARD_BG if row_idx % 2 == 0 else theme.SURFACE2
        sep1 = tk.Frame(body, bg=sep1_bg)
        sep1.pack(fill="x")
        tk.Label(sep1, text="— Depósito × Memorando —",
                 bg=sep1_bg, fg=theme.FG_MUTED,
                 font=("Segoe UI", 8, "italic"), pady=3).pack(side="left", padx=10)
        row_idx += 1

        bg_e = theme.CARD_BG if row_idx % 2 == 0 else theme.SURFACE2
        self._make_edit_row(body, "Total depósito (dia)", self._dep, bg_e)
        row_idx += 1

        bg_e = theme.CARD_BG if row_idx % 2 == 0 else theme.SURFACE2
        self._make_edit_row(body, "Memorando (remessa)", self._memo, bg_e)
        row_idx += 1

        bg_d = theme.CARD_BG if row_idx % 2 == 0 else theme.SURFACE2
        row_dm = tk.Frame(body, bg=bg_d)
        row_dm.pack(fill="x")
        tk.Label(row_dm, text="Diferença dep×memo", bg=bg_d, fg=theme.FG_MUTED,
                 font=("Segoe UI", 10), anchor="w",
                 width=24, pady=7).pack(side="left", padx=10)
        dif_memo_init = l.get("dif_dep_memo", 0.0) or 0.0
        self._lbl_dif_memo = tk.Label(row_dm,
            text="Zerado" if abs(dif_memo_init) < 0.02 else self._fmt(dif_memo_init),
            bg=bg_d, fg=theme.FG_TEXT, font=("Segoe UI Semibold", 10))
        self._lbl_dif_memo.pack(side="right", padx=10)
        row_idx += 1

        # ── Grupo 2: Depósito (c/ corte 16h) × Crédito ────────────────────
        sep2_bg = theme.CARD_BG if row_idx % 2 == 0 else theme.SURFACE2
        sep2 = tk.Frame(body, bg=sep2_bg)
        sep2.pack(fill="x")
        tk.Label(sep2, text="— Depósito (corte 16h) × Crédito —",
                 bg=sep2_bg, fg=theme.FG_MUTED,
                 font=("Segoe UI", 8, "italic"), pady=3).pack(side="left", padx=10)
        row_idx += 1

        bg_e = theme.CARD_BG if row_idx % 2 == 0 else theme.SURFACE2
        self._make_edit_row(body, "Depósito (ajust. 16h)", self._dep_cred, bg_e)
        row_idx += 1

        bg_e = theme.CARD_BG if row_idx % 2 == 0 else theme.SURFACE2
        self._make_edit_row(body, "Total crédito", self._cred, bg_e)
        row_idx += 1

        bg_d2 = theme.CARD_BG if row_idx % 2 == 0 else theme.SURFACE2
        row_dc = tk.Frame(body, bg=bg_d2)
        row_dc.pack(fill="x")
        tk.Label(row_dc, text="Diferença dep×crédito", bg=bg_d2, fg=theme.FG_MUTED,
                 font=("Segoe UI", 10), anchor="w",
                 width=24, pady=7).pack(side="left", padx=10)
        dif_cred_init = l.get("dif_dep_cred", 0.0) or 0.0
        self._lbl_dif_cred = tk.Label(row_dc,
            text="Zerado" if abs(dif_cred_init) < 0.02 else self._fmt(dif_cred_init),
            bg=bg_d2, fg=theme.FG_TEXT, font=("Segoe UI Semibold", 10))
        self._lbl_dif_cred.pack(side="right", padx=10)
        row_idx += 1

        # ── Status geral ───────────────────────────────────────────────────
        bg_s = theme.CARD_BG if row_idx % 2 == 0 else theme.SURFACE2
        row_st = tk.Frame(body, bg=bg_s)
        row_st.pack(fill="x")
        tk.Label(row_st, text="Status", bg=bg_s, fg=theme.FG_MUTED,
                 font=("Segoe UI", 10), anchor="w",
                 width=24, pady=7).pack(side="left", padx=10)
        self._lbl_status = tk.Label(row_st,
                                     text=STATUS_LABEL[l["status"]],
                                     bg=bg_s, fg=STATUS_COLOR[l["status"]],
                                     font=("Segoe UI Semibold", 10))
        self._lbl_status.pack(side="right", padx=10)
        self._cur_status   = l["status"]
        self._cur_dif_memo = dif_memo_init
        self._cur_dif_cred = dif_cred_init

        # ── Observações ───────────────────────────────────────────────────
        obs_frame = tk.Frame(self, bg=theme.BG_APP)
        obs_frame.pack(fill="x", padx=14, pady=(6, 0))
        tk.Label(obs_frame, text="Observações:", bg=theme.BG_APP,
                 fg=theme.FG_MUTED, font=("Segoe UI", 9)).pack(anchor="w")

        self._obs_var = tk.StringVar(value=l.get("observacao", "") or "")
        obs_entry = tk.Entry(obs_frame, textvariable=self._obs_var,
                             font=("Segoe UI", 10),
                             bg=theme.SURFACE2, fg=theme.FG_TEXT,
                             insertbackground=theme.FG_TEXT,
                             relief="flat", bd=0)
        obs_entry.pack(fill="x", pady=4, ipady=5)

        self._lbl_chars = tk.Label(obs_frame, text="0/150",
                                    bg=theme.BG_APP, fg=theme.FG_MUTED,
                                    font=("Segoe UI", 8))
        self._lbl_chars.pack(anchor="e")

        def _on_obs(*_):
            txt = self._obs_var.get()
            if len(txt) > 150:
                self._obs_var.set(txt[:150])
            self._lbl_chars.configure(text=f"{len(self._obs_var.get())}/150")

        self._obs_var.trace_add("write", _on_obs)
        _on_obs()

        # ── Botão salvar ──────────────────────────────────────────────────
        tk.Button(
            self,
            text="Salvar alterações",
            command=self._salvar,
            bg=theme.PRIMARY, fg="white",
            activebackground=theme.PRIMARY_HOVER, activeforeground="white",
            relief="flat", bd=0, cursor="hand2",
            padx=14, pady=8,
            font=("Segoe UI Semibold", 10),
        ).pack(fill="x", padx=14, pady=10)

    def _salvar(self):
        salvar_ajuste(self._linha, self._data_exibida, self._dep.get(), self._dep_cred.get(), self._cred.get(),
                      self._memo.get(), self._cur_status, self._cur_dif_memo, self._cur_dif_cred,
                      self._obs_var.get(), self._data_cred.get())

        if self._on_save:
            cb = self._on_save
            self.destroy()
            self.after(50, cb)
        else:
            self.destroy()

    def _center(self, parent):
        self.update_idletasks()
        pw = parent.winfo_rootx() + parent.winfo_width() // 2
        ph = parent.winfo_rooty() + parent.winfo_height() // 2
        w, h = self.winfo_width(), self.winfo_height()
        self.geometry(f"{w}x{h}+{pw - w // 2}+{ph - h // 2}")


# ──────────────────────────────────────────────────────────────────────────── #
#  Frame principal                                                              #
# ──────────────────────────────────────────────────────────────────────────── #

class ProssegurPainel(ttk.Frame):

    def __init__(self, master, **kwargs):
        super().__init__(master, style="App.TFrame", **kwargs)
        db.inicializar()
        self._linhas: list[dict] = []
        self._build_shell()
        try:
            self._atualizar()

        except Exception as e:
            import traceback

            print("ERRO PAINEL:")
            print(e)

            traceback.print_exc()
       
    def _build_shell(self):
        toolbar1 = tk.Frame(self, bg=theme.CARD_BG, pady=6)
        toolbar1.pack(fill="x")

        tk.Button(
            toolbar1, text="Atualizar",
            command=self._atualizar,
            bg=theme.PRIMARY, fg="white",
            activebackground=theme.PRIMARY_HOVER, activeforeground="white",
            relief="flat", bd=0, cursor="hand2",
            padx=14, pady=6,
            font=("Segoe UI Semibold", 10),
        ).pack(side="left", padx=10)

        tk.Label(toolbar1, text="Status:",
                 bg=theme.CARD_BG, fg=theme.FG_MUTED,
                 font=("Segoe UI", 9)).pack(side="left", padx=(12, 4))

        self._filtro_var = tk.StringVar(value="todos")
        for label, valor in [
            ("Todos", "todos"), ("✔ OK", "ok"),
            ("⚠ Divergente", "divergente"), ("✘ Sem crédito", "sem_credito"),
        ]:
            tk.Radiobutton(
                toolbar1, text=label,
                variable=self._filtro_var, value=valor,
                command=self._aplicar_filtro,
                bg=theme.CARD_BG, fg=theme.FG_TEXT,
                selectcolor=theme.PRIMARY,
                activebackground=theme.CARD_BG,
                font=("Segoe UI", 9), relief="flat", bd=0,
            ).pack(side="left", padx=4)

        self._lbl_resumo = tk.Label(
            toolbar1, text="",
            bg=theme.CARD_BG, fg=theme.FG_MUTED,
            font=("Segoe UI", 9),
        )
        self._lbl_resumo.pack(side="right", padx=16)

        toolbar2 = tk.Frame(self, bg=theme.CARD_BG, pady=4)
        toolbar2.pack(fill="x")

        tk.Label(toolbar2, text="Regional:",
                 bg=theme.CARD_BG, fg=theme.FG_MUTED,
                 font=("Segoe UI", 9)).pack(side="left", padx=(12, 4))

        ufs_disponiveis = sorted(set(LOJA_UF.values()))
        self._uf_var = tk.StringVar(value="Todas")
        self._cmb_uf = ttk.Combobox(
            toolbar2, textvariable=self._uf_var,
            values=["Todas"] + ufs_disponiveis,
            state="readonly", width=8, font=("Segoe UI", 9),
        )
        self._cmb_uf.pack(side="left", padx=4)
        self._cmb_uf.bind("<<ComboboxSelected>>", lambda e: self._aplicar_filtro())

        tk.Label(toolbar2, text="Mês:",
                 bg=theme.CARD_BG, fg=theme.FG_MUTED,
                 font=("Segoe UI", 9)).pack(side="left", padx=(16, 4))

        self._mes_var = tk.StringVar(value="Todos")
        self._cmb_mes = ttk.Combobox(
            toolbar2, textvariable=self._mes_var,
            values=["Todos"] + [f"{n:02d} – {MESES_PT[n]}" for n in range(1, 13)],
            state="readonly", width=16, font=("Segoe UI", 9),
        )
        self._cmb_mes.pack(side="left", padx=4)
        self._cmb_mes.bind("<<ComboboxSelected>>", lambda e: self._aplicar_filtro())

        tk.Label(toolbar2, text="Ano:",
                 bg=theme.CARD_BG, fg=theme.FG_MUTED,
                 font=("Segoe UI", 9)).pack(side="left", padx=(12, 4))

        self._ano_var = tk.StringVar(value="Todos")
        self._cmb_ano = ttk.Combobox(
            toolbar2, textvariable=self._ano_var,
            values=["Todos"], state="readonly", width=8, font=("Segoe UI", 9),
        )
        self._cmb_ano.pack(side="left", padx=4)
        self._cmb_ano.bind("<<ComboboxSelected>>", lambda e: self._aplicar_filtro())

        tk.Frame(self, bg=theme.GRID_LINE, height=1).pack(fill="x")

        outer = ttk.Frame(self, style="App.TFrame")
        outer.pack(fill="both", expand=True)

        self._vsb = ttk.Scrollbar(outer, orient="vertical", style="Vertical.TScrollbar")
        self._hsb = ttk.Scrollbar(outer, orient="horizontal")
        self._canvas = tk.Canvas(
            outer, bg=theme.BG_APP, highlightthickness=0,
            yscrollcommand=self._vsb.set,
            xscrollcommand=self._hsb.set,
        )
        self._vsb.configure(command=self._canvas.yview)
        self._hsb.configure(command=self._canvas.xview)
        self._vsb.pack(side="right", fill="y")
        self._hsb.pack(side="bottom", fill="x")
        self._canvas.pack(side="left", fill="both", expand=True)

        self._canvas.bind("<MouseWheel>",
            lambda e: self._canvas.yview_scroll(-1 * (e.delta // 120), "units"))
        self._canvas.bind("<Shift-MouseWheel>",
            lambda e: self._canvas.xview_scroll(-1 * (e.delta // 120), "units"))

        leg = tk.Frame(self, bg=theme.BG_APP, pady=5)
        leg.pack(fill="x", side="bottom")
        for status, cor in STATUS_COLOR.items():
            tk.Label(leg, text="●", fg=cor, bg=theme.BG_APP,
                     font=("Segoe UI", 11)).pack(side="left", padx=(12, 2))
            tk.Label(leg, text=STATUS_LABEL[status],
                     fg=theme.FG_MUTED, bg=theme.BG_APP,
                     font=("Segoe UI", 9)).pack(side="left", padx=(0, 10))

        tk.Label(leg, text="Clique em um quadrado para ver o detalhe",
                 bg=theme.BG_APP, fg=theme.FG_MUTED,
                 font=("Segoe UI", 8)).pack(side="right", padx=12)

    def _on_linha_salva(self, linha_atualizada: dict | None = None):
        self._atualizar()

    def _atualizar(self):
        self._linhas = conciliar()
        self._popular_anos()
        self._aplicar_filtro()

    def _popular_anos(self):
        anos = set()
        for l in self._linhas:
            if l["data_deposito"] == "—":
                continue
            dt = _parse(l["data_deposito"])
            if dt:
                anos.add(str(dt.year))
        opcoes = ["Todos"] + sorted(anos, reverse=True)
        self._cmb_ano.configure(values=opcoes)
        if self._ano_var.get() not in opcoes:
            self._ano_var.set("Todos")

    def _aplicar_filtro(self):

        f       = self._filtro_var.get()
        uf      = self._uf_var.get()
        mes_sel = self._mes_var.get()
        ano_sel = self._ano_var.get()

        mes_num = None

        if mes_sel.lower() != "todos":

            try:
                mes_num = int(mes_sel.split("–")[0].strip())
            except:
                mes_num = None

        ano_num = None

        if ano_sel != "Todos":

            try:
                ano_num = int(ano_sel)
            except:
                ano_num = None

        exibir = []


        for l in self._linhas:

            try:

                # STATUS
                if f != "todos" and l["status"] != f:
                    continue

                # UF
                if uf != "Todas":

                    loja_uf = LOJA_UF.get(str(l["loja"]), "")

                    if loja_uf != uf:
                        continue

                # DATA
                if mes_num is not None or ano_num is not None:

                    data_dep = l.get("data_deposito")

                    if not data_dep or data_dep == "—":
                        continue

                    dt = _parse(data_dep)

                    if not dt:
                        continue

                    if mes_num is not None and dt.month != mes_num:
                        continue

                    if ano_num is not None and dt.year != ano_num:
                        continue

                exibir.append(l)

            except Exception as e:

                print("ERRO FILTRO:", e)
                print(l)

        datas_extras = None

        if mes_num is None:

            hoje = datetime.now()

            mes_num = hoje.month
            ano_num = hoje.year

        datas_extras = self._gerar_datas_mes(mes_num, ano_num)

        self._desenhar_grade(exibir, datas_extras=datas_extras)

        # resumo usando EXIBIR
        total = len(exibir)

        ok  = sum(1 for l in exibir if l["status"] == "ok")
        div = sum(1 for l in exibir if l["status"] == "divergente")
        sc  = sum(1 for l in exibir if l["status"] == "sem_credito")

        self._lbl_resumo.configure(
            text=f"{total} registros  ·  ✔ {ok}  ⚠ {div}  ✘ {sc}"
        )

    def _gerar_datas_mes(self, mes: int, ano: int | None) -> list[str]:
        if ano is None:
            ano = datetime.now().year
        _, num_dias = calendar.monthrange(ano, mes)
        return [f"{d:02d}/{mes:02d}/{ano}" for d in range(1, num_dias + 1)]

    def _atualizar_resumo(self):
        total = len(self._linhas)
        ok  = sum(1 for l in self._linhas if l["status"] == "ok")
        div = sum(1 for l in self._linhas if l["status"] == "divergente")
        sc  = sum(1 for l in self._linhas if l["status"] == "sem_credito")
        self._lbl_resumo.configure(
            text=f"{total} registros  ·  ✔ {ok}  ⚠ {div}  ✘ {sc}"
        )

    def _desenhar_grade(self, linhas: list[dict], datas_extras: list[str] | None = None):
        c = self._canvas
        c.delete("all")

        if not linhas and not datas_extras:
            c.create_text(200, 80, text="Nenhum dado para exibir.",
                          fill=theme.FG_MUTED, font=("Segoe UI", 11))
            c.configure(scrollregion=(0, 0, 400, 160))
            return

        def _sort_date(s):
            try:    return datetime.strptime(s, "%d/%m/%Y")
            except: return datetime.max

        datas_dados = {l["data_deposito"] for l in linhas if l["data_deposito"] != "—"}
        if datas_extras:
            datas_todas = sorted(datas_dados | set(datas_extras), key=_sort_date)
        else:
            datas_todas = sorted(datas_dados, key=_sort_date)

        lojas = sorted({l["loja"] for l in linhas},
                       key=lambda x: int(x) if str(x).isdigit() else x)

        if not datas_todas or not lojas:
            c.create_text(200, 80, text="Nenhum dado para exibir.",
                          fill=theme.FG_MUTED, font=("Segoe UI", 11))
            c.configure(scrollregion=(0, 0, 400, 160))
            return

        idx = {}

        for l in linhas:

            datas = l.get("datas_grupo") or [l["data_deposito"]]

            for d in datas:

                idx[(d, l["loja"])] = l

        ROW_H   = CHIP_H + CHIP_PAD_Y * 2
        COL_W   = CHIP_W + CHIP_PAD_X * 2
        total_w = HEADER_Y + len(datas_todas) * COL_W + 20
        total_h = HEADER_X + len(lojas) * ROW_H + 20

        for j, data in enumerate(datas_todas):
            x = HEADER_Y + j * COL_W + COL_W // 2
            c.create_text(x, HEADER_X // 2, text=data[:5],
                          fill=theme.FG_MUTED, font=("Segoe UI", 8))

        c.create_line(0, HEADER_X, total_w, HEADER_X, fill=theme.GRID_LINE, width=1)

        for i, loja in enumerate(lojas):
            y_top  = HEADER_X + i * ROW_H
            bg_row = theme.CARD_BG if i % 2 == 0 else theme.SURFACE2

            c.create_rectangle(0, y_top, total_w, y_top + ROW_H, fill=bg_row, outline="")

            uf_loja    = LOJA_UF.get(str(loja), "")
            label_loja = f"L{loja}" + (f" ({uf_loja})" if uf_loja else "")
            c.create_text(6, y_top + ROW_H // 2, text=label_loja,
                          fill=theme.FG_MUTED, font=("Segoe UI", 9), anchor="w")

            for j, data in enumerate(datas_todas):
                linha = idx.get((data, loja))
                x0 = HEADER_Y + j * COL_W + CHIP_PAD_X
                y0 = y_top + CHIP_PAD_Y
                x1 = x0 + CHIP_W
                y1 = y0 + CHIP_H

                if linha is None:
                    c.create_rectangle(x0, y0, x1, y1, fill=CHIP_VAZIO, outline=theme.GRID_LINE)
                else:
                    # usa o status individual do dia se disponível,
                    # senão cai no status geral do grupo
                    status_dia = linha.get("status_por_dia", {}).get(data, linha["status"])
                    cor   = STATUS_COLOR[status_dia]
                    hover = self._darken(cor)
                    rid   = c.create_rectangle(x0, y0, x1, y1, fill=cor, outline=cor, tags=("chip",))

                    def _enter(e, r=rid, h=hover): c.itemconfig(r, fill=h, outline=h)
                    def _leave(e, r=rid, co=cor):  c.itemconfig(r, fill=co, outline=co)
                    def _click(e, l=linha, d=data): DetalheCell(self.winfo_toplevel(), l, data_clicada=d, on_save=self._on_linha_salva)

                    c.tag_bind(rid, "<Enter>",    _enter)
                    c.tag_bind(rid, "<Leave>",    _leave)
                    c.tag_bind(rid, "<Button-1>", _click)
                    c.tag_bind(rid, "<ButtonRelease-1>",
                               lambda e, r=rid, co=cor: c.itemconfig(r, fill=co, outline=co))

        c.configure(scrollregion=(0, 0, total_w, total_h))
        c.configure(cursor="hand2")

    @staticmethod
    def _darken(hex_color: str) -> str:
        h = hex_color.lstrip("#")
        r, g, b = (int(h[i:i+2], 16) for i in (0, 2, 4))
        return f"#{max(0,r-35):02x}{max(0,g-35):02x}{max(0,b-35):02x}"