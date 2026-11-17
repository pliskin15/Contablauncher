"""
core/app.py — Leitor de DI (BAP/Padrão) das Importações, tela antiga em Tkinter.

As regras (leitura do PDF, rateio, exportação e o texto de resultado) estão em importacao_regras.py,
o mesmo módulo usado pela tela nova (ui_qt/importacoes.py).
"""
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime

from importacao_regras import (  # noqa: F401 — nomes reexportados para quem importava daqui
    APP_TITLE, ESTADOS, ESTADO_TO_UF, PANDAS_OK, PDF_OK, _deaccent, _extract_text, _parse_adicoes_blocos,
    _parse_desc_items, _to_float_ptbr, calcular, contar_produtos_por_mmnp, gravar_exportacao, linhas_exportacao,
    nome_exportacao, parse_bap_produtos, parse_pdf_fields, resumo,
)

# =========================
# Scroll support
# =========================
class ScrollableFrame(ttk.Frame):
    def __init__(self, parent, *args, **kwargs):
        super().__init__(parent, *args, **kwargs)
        self._canvas = tk.Canvas(self, borderwidth=0, highlightthickness=0)
        self._vbar = ttk.Scrollbar(self, orient='vertical', command=self._canvas.yview)
        self._canvas.configure(yscrollcommand=self._vbar.set)
        self._canvas.pack(side='left', fill='both', expand=True)
        self._vbar.pack(side='right', fill='y')

        self.content = ttk.Frame(self._canvas)
        self._win = self._canvas.create_window((0, 0), window=self.content, anchor='nw')

        self.content.bind('<Configure>', lambda e: self._canvas.configure(scrollregion=self._canvas.bbox('all')))
        self._canvas.bind('<Configure>', lambda e: self._canvas.itemconfigure(self._win, width=e.width))
        self._canvas.bind_all('<MouseWheel>', self._on_mousewheel)
        self._canvas.bind_all('<Button-4>', self._on_mousewheel)
        self._canvas.bind_all('<Button-5>', self._on_mousewheel)

    def _on_mousewheel(self, event):
        if event.delta:
            self._canvas.yview_scroll(int(-1 * (event.delta / 120)), 'units')
        else:
            if getattr(event, 'num', None) == 4:
                self._canvas.yview_scroll(-3, 'units')
            elif getattr(event, 'num', None) == 5:
                self._canvas.yview_scroll(3, 'units')



# =========================
# App (Tkinter)
# =========================
class App(tk.Toplevel):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.title(APP_TITLE)
        self.geometry("900x680")
        self.minsize(860, 600)
        if parent is not None:
            self.transient(parent)
            self.grab_set()
            self.protocol("WM_DELETE_WINDOW", self.destroy)

        self.pdf_path = tk.StringVar(value="")
        self.invoice_path = tk.StringVar(value="")
        self.data_str = tk.StringVar(value=datetime.now().strftime("%d/%m/%Y"))
        self.di_str = tk.StringVar(value="")
        self.tipo = tk.StringVar(value="Padrão")
        self.modelo = tk.StringVar(value=ESTADOS[0])
        self.fornecedor_cod_str = tk.StringVar(value="")
        self.exportador_cod_str = tk.StringVar(value="")
        self.frete_var = tk.StringVar(value="0,00")
        self.arm_var = tk.StringVar(value="0,00")
        self.desp_var = tk.StringVar(value="0,00")
        self.mva_comum_var = tk.StringVar(value="0")

        self.produtos = []  # lista de (codigo_var, mva_var, mva_entry_widget)

        self._build_ui()

    def _build_ui(self):
        page = ScrollableFrame(self)
        page.pack(fill="both", expand=True)
        root = ttk.Frame(page.content, padding=16)
        root.pack(fill="both", expand=True)

        # Data
        linha_data = ttk.Frame(root)
        linha_data.pack(fill="x", pady=(0, 8))
        ttk.Label(linha_data, text="Data:", font=("Segoe UI", 11, "bold")).pack(side="left")
        ttk.Entry(linha_data, textvariable=self.data_str, width=14).pack(side="left", padx=(8, 0))
        ttk.Label(linha_data, text="(dd/mm/aaaa)").pack(side="left", padx=(6, 0))

        # DI
        linha_di = ttk.Frame(root)
        linha_di.pack(fill="x", pady=(0, 4))
        ttk.Label(linha_di, text="DI:", font=("Segoe UI", 11, "bold")).pack(side="left")
        ttk.Entry(linha_di, textvariable=self.di_str, width=22).pack(side="left", padx=(8, 0))

        # Fornecedor / Exportador
        linha_fx = ttk.Frame(root)
        linha_fx.pack(fill="x", pady=(0, 8))
        ttk.Label(linha_fx, text="Fornecedor (cód.):", font=("Segoe UI", 10, "bold")).pack(side="left")
        ttk.Entry(linha_fx, textvariable=self.fornecedor_cod_str, width=16).pack(side="left", padx=(6, 20))
        ttk.Label(linha_fx, text="Exportador (cód.):", font=("Segoe UI", 10, "bold")).pack(side="left")
        ttk.Entry(linha_fx, textvariable=self.exportador_cod_str, width=16).pack(side="left", padx=(6, 0))

        # Tipo
        linha_tipo = ttk.Frame(root)
        linha_tipo.pack(fill="x", pady=8)
        ttk.Label(linha_tipo, text="Tipo:", font=("Segoe UI", 11, "bold")).pack(side="left")
        self.cmb_tipo = ttk.Combobox(
            linha_tipo, textvariable=self.tipo, values=["Padrão", "BAP"], state="readonly", width=12
        )
        self.cmb_tipo.pack(side="left", padx=(8, 0))
        self.cmb_tipo.bind("<<ComboboxSelected>>", self._on_tipo_change)

        # Modelo
        linha_modelo = ttk.Frame(root)
        linha_modelo.pack(fill="x", pady=8)
        ttk.Label(linha_modelo, text="Modelo (Estado):", font=("Segoe UI", 11, "bold")).pack(side="left")
        cmb_modelo = ttk.Combobox(
            linha_modelo, textvariable=self.modelo, values=ESTADOS, state="readonly", width=18
        )
        cmb_modelo.pack(side="left", padx=(8, 0))
        cmb_modelo.bind("<<ComboboxSelected>>", self._on_modelo_change)

        # PDF
        self.linha_pdf = ttk.Frame(root)
        self.linha_pdf.pack(fill="x", pady=8)
        ttk.Label(self.linha_pdf, text="Importar PDF:", font=("Segoe UI", 11, "bold")).pack(side="left")
        ttk.Entry(self.linha_pdf, textvariable=self.pdf_path, width=50, state="readonly").pack(side="left", padx=8)
        ttk.Button(self.linha_pdf, text="Selecionar Arquivo…", command=self.selecionar_pdf).pack(side="left")

        # Invoice (Excel)
        self.linha_invoice = ttk.Frame(root)
        self.linha_invoice.pack(fill="x", pady=(0, 8))
        ttk.Label(self.linha_invoice, text="Invoice (Excel):", font=("Segoe UI", 11, "bold")).pack(side="left")
        ttk.Entry(self.linha_invoice, textvariable=self.invoice_path, width=50, state="readonly").pack(side="left", padx=8)
        ttk.Button(self.linha_invoice, text="Selecionar Arquivo…", command=self.selecionar_invoice).pack(side="left")
        ttk.Label(self.linha_invoice, text="(opcional — Cod. Produto / Peso)", foreground="gray").pack(side="left", padx=(8, 0))

        # Produtos
        self.frame_produtos = ttk.Frame(root)
        self.frame_produtos.pack(fill="x", pady=8)
        ttk.Label(self.frame_produtos, text="Produtos:", font=("Segoe UI", 11, "bold")).pack(anchor="w")

        linha_mva_comum = ttk.Frame(self.frame_produtos)
        linha_mva_comum.pack(fill="x", pady=(2, 6))
        ttk.Label(linha_mva_comum, text="MVA (comum) %:", font=("Segoe UI", 10, "bold")).pack(side="left")
        ttk.Entry(linha_mva_comum, textvariable=self.mva_comum_var, width=10).pack(side="left", padx=(6, 0))
        ttk.Label(linha_mva_comum, text="(usado para todos os produtos quando Tipo = BAP e Modelo ≠ Roraima)").pack(side="left", padx=(8, 0))

        self.produtos_scroll = ScrollableFrame(self.frame_produtos)
        try:
            self.produtos_scroll._canvas.configure(height=150)
        except Exception:
            pass
        self.produtos_scroll.pack(fill="x", pady=(2, 6))
        self.produtos_rows_frame = self.produtos_scroll.content

        self._add_produto_row()

        # Despesas
        self.frame_despesas = ttk.Frame(root)
        self.frame_despesas.pack(fill="x", pady=(2, 10))
        ttk.Label(self.frame_despesas, text="Despesas:", font=("Segoe UI", 11, "bold")).pack(anchor="w")

        for label, var in [
            ("Frete Internacional (R$):", self.frete_var),
            ("Armazenagem (R$):", self.arm_var),
            ("Despachante (R$):", self.desp_var),
        ]:
            ln = ttk.Frame(self.frame_despesas)
            ln.pack(fill="x", pady=2)
            ttk.Label(ln, text=label).pack(side="left")
            ttk.Entry(ln, textvariable=var, width=16).pack(side="left", padx=(8, 0))

        # Ações
        linha_acoes = ttk.Frame(root)
        linha_acoes.pack(fill="x", pady=(4, 12))
        ttk.Button(linha_acoes, text="Executar", command=self.executar).pack(side="left")
        ttk.Label(linha_acoes, text=" ").pack(side="left")
        ttk.Button(linha_acoes, text="Exportar XLSX", command=self.exportar_xlsx).pack(side="left")

        # Saída
        ttk.Label(root, text="Informações‑Chave", font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=(8, 4))
        frame_texto = ttk.Frame(root)
        frame_texto.pack(fill="both", expand=True)
        self.txt = tk.Text(frame_texto, wrap="word", height=16)
        self.txt.pack(side="left", fill="both", expand=True)
        sc = ttk.Scrollbar(frame_texto, orient="vertical", command=self.txt.yview)
        sc.pack(side="right", fill="y")
        self.txt.configure(yscrollcommand=sc.set)

        self._insert_hint()
        self._on_tipo_change()

    def _add_produto_row(self):
        parent = getattr(self, 'produtos_rows_frame', self.frame_produtos)
        linha = ttk.Frame(parent)
        linha.pack(fill="x", pady=2)

        codigo_var = tk.StringVar()
        mva_var = tk.StringVar()

        ttk.Label(linha, text="Código:").pack(side="left")
        ttk.Entry(linha, textvariable=codigo_var, width=20).pack(side="left", padx=(4, 12))
        ttk.Label(linha, text="MVA (%):").pack(side="left")
        mva_entry = ttk.Entry(linha, textvariable=mva_var, width=8)
        mva_entry.pack(side="left", padx=(4, 12))
        ttk.Button(linha, text="+", command=self._add_produto_row).pack(side="left")

        self.produtos.append((codigo_var, mva_var, mva_entry))
        try:
            self._toggle_row_mva_state()
        except Exception:
            pass

    def _ensure_prod_rows(self, n: int):
        if not isinstance(n, int) or n <= 0:
            return
        while len(self.produtos) < n:
            self._add_produto_row()

    def _toggle_row_mva_state(self):
        # No BAP com Roraima, MVA individual por produto → campos habilitados
        # No BAP com Amazonas, usa MVA comum → campos desabilitados
        is_bap = (self.tipo.get() == "BAP")
        is_roraima = (self.modelo.get() == "Roraima")
        disable = is_bap and not is_roraima
        state = "disabled" if disable else "normal"
        for _c_var, _m_var, m_entry in self.produtos:
            try:
                m_entry.configure(state=state)
            except Exception:
                pass

    def _on_modelo_change(self, event=None):
        self._toggle_row_mva_state()

    def _on_tipo_change(self, event=None):
        self.linha_pdf.pack(fill="x", pady=8)
        self._toggle_row_mva_state()

    def selecionar_pdf(self):
        caminho = filedialog.askopenfilename(title="Selecione um PDF", filetypes=[("Arquivos PDF", "*.pdf")])
        if caminho:
            self.pdf_path.set(caminho)

    def selecionar_invoice(self):
        caminho = filedialog.askopenfilename(
            title="Selecione a Invoice (Excel)",
            filetypes=[("Planilha Excel", "*.xlsx *.xls"), ("Todos os arquivos", "*.*")],
        )
        if caminho:
            self.invoice_path.set(caminho)

    # ===== Lógica principal =====
    def executar(self):
        dados, tela = calcular({
            "data": self.data_str.get(),
            "di": self.di_str.get(),
            "tipo": self.tipo.get(),
            "modelo_estado": self.modelo.get(),
            "pdf_path": self.pdf_path.get(),
            "invoice_path": self.invoice_path.get(),
            "produtos": [{"codigo": c.get(), "mva": m.get()} for c, m, *_ in self.produtos],
            "frete_internacional": self.frete_var.get(),
            "armazenagem": self.arm_var.get(),
            "despachante": self.desp_var.get(),
            "fornecedor_codigo": self.fornecedor_cod_str.get(),
            "exportador_codigo": self.exportador_cod_str.get(),
            "mva_comum": self.mva_comum_var.get(),
        })
        if tela["linhas_minimas"]:
            self._ensure_prod_rows(tela["linhas_minimas"])
        if tela["codigos"]:
            self._ensure_prod_rows(len(tela["codigos"]))
            for i, (codigo_var, _mva_var, *_w) in enumerate(self.produtos):
                if i < len(tela["codigos"]):
                    codigo_var.set(tela["codigos"][i])
        for aviso in tela["avisos"]:
            messagebox.showwarning("Invoice", aviso)
        if tela["erro"]:
            messagebox.showerror("Erro ao ler PDF", tela["erro"])
        self._dados_extracao = dados
        self._render_saida(dados)

    # ===== Exportação XLSX =====
    def exportar_xlsx(self):
        conteudo = getattr(self, "_dados_extracao", None)
        if not conteudo:
            messagebox.showinfo("Sem conteúdo", "Execute a leitura antes de exportar.")
            return
        data_rows = linhas_exportacao(conteudo, self.mva_comum_var.get())
        if PANDAS_OK:
            caminho = filedialog.asksaveasfilename(
                title="Salvar como", defaultextension=".xlsx", initialfile=nome_exportacao(),
                filetypes=[("Planilha Excel", "*.xlsx")],
            )
        else:
            caminho = filedialog.asksaveasfilename(
                title="Salvar como (CSV - fallback)", defaultextension=".csv", initialfile=nome_exportacao(csv=True),
                filetypes=[("CSV", "*.csv")],
            )
        if not caminho:
            return
        try:
            gravar_exportacao(data_rows, caminho)
            messagebox.showinfo("Exportação concluída", f"Arquivo salvo em:\n{caminho}")
        except Exception as e:
            messagebox.showerror("Erro ao exportar", f"Erro ao gerar o arquivo:\n{e}")

    # ===== Renderização =====
    def _render_saida(self, d: dict):
        linhas = resumo(d, self.mva_comum_var.get(), self.invoice_path.get())
        self.txt.configure(state="normal")
        self.txt.delete("1.0", "end")
        self.txt.insert("1.0", "\n".join(linhas))

    def _insert_hint(self):
        self.txt.insert(
            "1.0",
            "Dica: selecione o PDF, informe DI, Fornecedor, Exportador e Modelo.\n"
            "No BAP, os produtos são extraídos automaticamente (um por item de descrição).\n"
            "Use MVA (comum) para aplicar alíquota ICMS-ST a todos os itens.\n"
            "Depois, Executar → Exportar XLSX.\n"
        )


if __name__ == "__main__":
    root = tk.Tk()
    root.withdraw()
    app = App(parent=root)
    app.mainloop()
