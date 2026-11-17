"""Central Fiscal: painel com as ferramentas fiscais (conferências, TES, devolução, SF1, EFD...)."""
import csv
import os
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from core import theme
from fiscal import c170, devolucao, efd, historico, resultados, sf1
from fiscal.despesas import exportar as exportar_despesas, validar as validar_despesas
from fiscal.leitura import destino_seguro
from fiscal.monitor_cte import converter
from fiscal.tes import CAMPOS, carregar, comparar_tes, exportar as exportar_tes

MAX_PENDENCIAS = resultados.MAX_PENDENCIAS   # o detalhe completo fica no Excel


# ══════════════════════════════════════════════════════════════════════════════
#  Base das abas
# ══════════════════════════════════════════════════════════════════════════════
class Aba(tk.Frame):
    """Cabeçalho, linhas de arquivo, botões e execução em segundo plano comuns às abas."""

    def __init__(self, master, titulo, descricao):
        super().__init__(master, bg=theme.BG_APP)
        self.status = tk.StringVar()
        self._botoes = []
        self._fila = queue.Queue()
        self.corpo = tk.Frame(self, bg=theme.BG_APP, padx=24, pady=16)
        self.corpo.pack(fill="both", expand=True)
        tk.Label(self.corpo, text=titulo, bg=theme.BG_APP, fg=theme.FG_TEXT,
                 font=("Segoe UI Semibold", 13)).pack(anchor="w")
        tk.Label(self.corpo, text=descricao, bg=theme.BG_APP, fg=theme.FG_MUTED, font=("Segoe UI", 9),
                 wraplength=900, justify="left").pack(anchor="w", pady=(2, 10))
        self.after(150, self._receber)

    # ---------- widgets
    def rotulo(self, texto, **kw):
        tk.Label(self.corpo, text=texto, bg=theme.BG_APP, fg=kw.pop("fg", theme.FG_TEXT),
                 font=kw.pop("font", ("Segoe UI Semibold", 10)), anchor="w", **kw).pack(anchor="w", pady=(10, 2))

    def arquivo(self, rotulo, var, tipos, comando=None):
        self.rotulo(rotulo)
        linha = tk.Frame(self.corpo, bg=theme.BG_APP)
        linha.pack(fill="x")
        ttk.Entry(linha, textvariable=var, state="readonly").pack(side="left", fill="x", expand=True, ipady=3)
        b = self.botao("Procurar", comando or (lambda: self._escolher(var, tipos)), secundario=True, pai=linha)
        b.pack(side="left", padx=(6, 0))

    def botao(self, texto, comando, secundario=False, pai=None):
        b = tk.Button(pai or self.corpo, text=texto, command=comando, relief="flat", bd=0, cursor="hand2",
                      bg=theme.SURFACE2 if secundario else theme.PRIMARY, fg=theme.FG_TEXT if secundario else "white",
                      activebackground=theme.GRID_LINE if secundario else theme.PRIMARY_HOVER, activeforeground="white",
                      font=("Segoe UI", 10) if secundario else ("Segoe UI Semibold", 10), padx=14, pady=6)
        self._botoes.append(b)
        return b

    def barra_status(self):
        tk.Label(self.corpo, textvariable=self.status, bg=theme.BG_APP, fg=theme.FG_MUTED, font=("Segoe UI", 9),
                 wraplength=900, justify="left", anchor="w").pack(anchor="w", pady=(10, 0))

    def editor(self, altura=10):
        quadro = tk.Frame(self.corpo, bg=theme.BG_APP)
        quadro.pack(fill="both", expand=True, pady=4)
        txt = tk.Text(quadro, wrap="none", height=altura, bg=theme.CARD_BG, fg=theme.FG_TEXT,
                      insertbackground=theme.FG_TEXT, font=("Consolas", 10), undo=True, relief="flat")
        sy = ttk.Scrollbar(quadro, orient="vertical", command=txt.yview)
        sx = ttk.Scrollbar(quadro, orient="horizontal", command=txt.xview)
        txt.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        sy.pack(side="right", fill="y")
        sx.pack(side="bottom", fill="x")
        txt.pack(side="left", fill="both", expand=True)
        return txt

    def campo(self, pai, rotulo, var, largura=12):
        bloco = tk.Frame(pai, bg=theme.BG_APP)
        bloco.pack(side="left", padx=(0, 12))
        tk.Label(bloco, text=rotulo, bg=theme.BG_APP, fg=theme.FG_MUTED, font=("Segoe UI", 9)).pack(anchor="w")
        ttk.Entry(bloco, textvariable=var, width=largura).pack(anchor="w")

    # ---------- arquivos
    def _escolher(self, var, tipos):
        p = filedialog.askopenfilename(parent=self, filetypes=tipos)
        if p:
            var.set(p)

    def destino(self, nome, entradas, ext=".xlsx", tipo=("Excel", "*.xlsx")):
        p = filedialog.asksaveasfilename(parent=self, initialfile=nome, defaultextension=ext, filetypes=[tipo])
        if not p:
            return None
        try:
            destino_seguro(p, entradas)
        except ValueError as e:
            messagebox.showerror("Destino", str(e), parent=self)
            return None
        return p

    # ---------- execução em segundo plano
    def rodar(self, trabalho, concluir, mensagem):
        """Executa `trabalho()` numa thread e entrega o resultado a `concluir(resultado)` na thread da interface."""
        for b in self._botoes:
            b.configure(state="disabled")
        self.status.set(mensagem)

        def alvo():
            try:
                self._fila.put((concluir, trabalho(), None))
            except Exception as e:
                self._fila.put((concluir, None, str(e)))
        threading.Thread(target=alvo, daemon=True).start()

    def _receber(self):
        try:
            concluir, resultado, erro = self._fila.get_nowait()
        except queue.Empty:
            pass
        else:
            for b in self._botoes:
                b.configure(state="normal")
            if erro:
                self.status.set("Não foi possível concluir.")
                messagebox.showerror("Central Fiscal", erro, parent=self)
            else:
                concluir(resultado)
        if self.winfo_exists():
            self.after(150, self._receber)

    def concluido(self, modulo, caminho, mensagem, metricas=None):
        """Mostra o resultado e grava no histórico (falha no histórico não afeta o relatório)."""
        self.status.set(f"Concluído: {mensagem}\nSalvo em: {caminho}")
        try:
            historico.registrar(modulo, caminho, mensagem, **(metricas or {"total": 0}))
        except Exception as e:
            messagebox.showwarning("Histórico", f"Relatório salvo, mas o histórico não foi atualizado: {e}", parent=self)
        if messagebox.askyesno(modulo, f"{mensagem}\n\nDeseja abrir o arquivo?", parent=self):
            try:
                os.startfile(caminho)
            except OSError:
                pass


# ══════════════════════════════════════════════════════════════════════════════
#  Compara TES
# ══════════════════════════════════════════════════════════════════════════════
class TesFrame(Aba):
    def __init__(self, master):
        super().__init__(master, "Compara TES",
                         "Compara o cadastro de TES da filial de referência com outras filiais (mesmo prefixo e demais). "
                         "Nenhuma configuração é alterada.")
        self.caminho = tk.StringVar()
        self.referencia = tk.StringVar()
        self.base = None
        self.arquivo("1. Cadastro de TES (Protheus)", self.caminho, [("Excel", "*.xlsx *.xls")], self._carregar)
        linha = tk.Frame(self.corpo, bg=theme.BG_APP)
        linha.pack(fill="x", pady=(10, 0))
        tk.Label(linha, text="2. Filial de referência:", bg=theme.BG_APP, fg=theme.FG_TEXT,
                 font=("Segoe UI Semibold", 10)).pack(side="left", padx=(0, 10))
        self.combo = ttk.Combobox(linha, textvariable=self.referencia, state="readonly", width=18)
        self.combo.pack(side="left")
        self.combo.bind("<<ComboboxSelected>>", lambda e: self._alvos())
        self.rotulo("3. Filiais para comparar")
        meio = tk.Frame(self.corpo, bg=theme.BG_APP)
        meio.pack(fill="x")
        self.lista = tk.Listbox(meio, selectmode="multiple", exportselection=False, height=7, bg=theme.CARD_BG,
                                fg=theme.FG_TEXT, selectbackground=theme.PRIMARY, bd=0, font=("Segoe UI", 10))
        self.lista.pack(side="left", fill="x", expand=True)
        marcar = tk.Frame(meio, bg=theme.BG_APP)
        marcar.pack(side="left", padx=10, anchor="n")
        for rot, modo in [("Todas", "todas"), ("Mesmo prefixo", "mesmo"), ("Outros prefixos", "outros")]:
            self.botao(rot, lambda m=modo: self._marcar(m), secundario=True, pai=marcar).pack(fill="x", pady=2)
        tk.Label(self.corpo, text="Campos comparados: " + "; ".join(CAMPOS), bg=theme.BG_APP, fg=theme.FG_MUTED,
                 font=("Segoe UI", 8), wraplength=900, justify="left").pack(anchor="w", pady=(8, 0))
        self.botao("Comparar TES e gerar Excel", self._executar).pack(anchor="w", pady=(14, 0))
        self.status.set("Selecione um cadastro de TES para carregar as filiais.")
        self.barra_status()

    def _carregar(self):
        self._escolher(self.caminho, [("Excel", "*.xlsx *.xls")])
        caminho = self.caminho.get()
        if not caminho:
            return
        self.base = None
        self.lista.delete(0, "end")
        self.rodar(lambda: carregar(caminho), self._carregado, "Lendo cadastro de TES…")

    def _carregado(self, base):
        self.base = base
        filiais = sorted(base["filiais"])
        self.combo.configure(values=filiais)
        self.referencia.set("01AM" if "01AM" in filiais else filiais[0])
        self._alvos()
        self.status.set(f"{sum(len(x) for x in base['filiais'].values())} TES carregadas em {len(filiais)} filiais. "
                        "Escolha a referência e as filiais comparadas.")

    def _alvos(self):
        if not self.base:
            return
        self.lista.delete(0, "end")
        for f in sorted(self.base["filiais"]):
            if f != self.referencia.get():
                self.lista.insert("end", f)
        self._marcar("todas")

    def _marcar(self, modo):
        self.lista.selection_clear(0, "end")
        prefixo = self.referencia.get()[:2]
        for i in range(self.lista.size()):
            igual = self.lista.get(i)[:2] == prefixo
            if modo == "todas" or (modo == "mesmo" and igual) or (modo == "outros" and not igual):
                self.lista.selection_set(i)

    def _executar(self):
        if not self.base:
            messagebox.showerror("Cadastro", "Selecione e carregue a planilha de TES.", parent=self)
            return
        alvos = [self.lista.get(i) for i in self.lista.curselection()]
        if not alvos:
            messagebox.showerror("Filiais", "Selecione ao menos uma filial para comparar.", parent=self)
            return
        destino = self.destino("Resultado_compara_TES.xlsx", [self.caminho.get()])
        if not destino:
            return
        base, ref = self.base, self.referencia.get()

        def trabalho():
            d = comparar_tes(base, ref, alvos)
            exportar_tes(d, destino)
            return d

        def concluir(d):
            msg, metricas = resultados.resumo_tes(d, alvos, ref)
            self.concluido("Compara TES", destino, msg, metricas)
        self.rodar(trabalho, concluir, "Comparando os cadastros e gerando o Excel…")


# ══════════════════════════════════════════════════════════════════════════════
#  Contas de despesas
# ══════════════════════════════════════════════════════════════════════════════
class DespesasFrame(Aba):
    def __init__(self, master):
        super().__init__(master, "Valida contas de despesas",
                         "Triagem da conta cadastrada pela relação entre a descrição do produto (SB1) e a descrição da conta. "
                         "CONTA CORRETA = relação reconhecida; REVER CONTA = sem relação suficiente. As contas não são alteradas.")
        self.sb1 = tk.StringVar()
        self.contas = tk.StringVar()
        self.arquivo("1. Cadastro SB1 — Cod Prod For / Descricao / Cta Despesa", self.sb1, [("Excel", "*.xlsx *.xls")])
        self.arquivo("2. Controle de contas de despesas", self.contas, [("Excel", "*.xlsx *.xls")])
        self.botao("Validar contas e gerar Excel", self._executar).pack(anchor="w", pady=(16, 0))
        self.status.set("Selecione os dois arquivos.")
        self.barra_status()

    def _executar(self):
        entradas = [self.sb1.get(), self.contas.get()]
        if not all(entradas):
            messagebox.showerror("Arquivos", "Selecione o SB1 e o controle de contas.", parent=self)
            return
        destino = self.destino("Resultado_contas_despesas.xlsx", entradas)
        if not destino:
            return

        def trabalho():
            d = validar_despesas(*entradas)
            exportar_despesas(d, destino)
            return d

        def concluir(d):
            msg, metricas = resultados.resumo_despesas(d)
            self.concluido("Contas de despesas", destino, msg, metricas)
        self.rodar(trabalho, concluir, "Validando descrições e contas…")


# ══════════════════════════════════════════════════════════════════════════════
#  Análise de devolução
# ══════════════════════════════════════════════════════════════════════════════
class DevolucaoFrame(Aba):
    def __init__(self, master):
        super().__init__(master, "Análise de Devolução",
                         "Compara o XML da NF-e original com o da devolução (itens, impostos, referência e pagamento). "
                         "Na devolução parcial, os valores são conferidos pela proporção das quantidades. Não substitui a validação tributária.")
        self.origem = tk.StringVar()
        self.devolucao = tk.StringVar()
        self.arquivo("1. XML da nota original", self.origem, [("NF-e XML", "*.xml")])
        self.arquivo("2. XML da devolução", self.devolucao, [("NF-e XML", "*.xml")])
        self.botao("Analisar e gerar Excel + TXT ao fornecedor", self._executar).pack(anchor="w", pady=(16, 0))
        self.status.set("Selecione os dois XMLs.")
        self.barra_status()

    def _executar(self):
        origem, dev = self.origem.get(), self.devolucao.get()
        if not origem or not dev:
            messagebox.showerror("XML", "Selecione os dois arquivos.", parent=self)
            return
        destino = self.destino("Analise_de_Devolucao.xlsx", [origem, dev])
        if not destino:
            return

        def trabalho():
            metricas = devolucao.exportar(origem, dev, destino)
            txt = devolucao.exportar_texto(origem, dev, str(Path(destino).with_suffix(".txt")))
            return metricas, txt

        def concluir(r):
            msg, metricas = resultados.resumo_devolucao(*r)
            self.concluido("Análise de Devolução", destino, msg, metricas)
        self.rodar(trabalho, concluir, "Analisando documentos…")


# ══════════════════════════════════════════════════════════════════════════════
#  Conversor CSV (Monitor de CT-e)
# ══════════════════════════════════════════════════════════════════════════════
class ConversorFrame(Aba):
    def __init__(self, master):
        super().__init__(master, "Conversor de CSV (Monitor de CT-e)",
                         "Converte o CSV em colunas no Excel, preservando chaves e CNPJs como texto (zeros à esquerda), "
                         "confere o conteúdo salvo e valida o dígito verificador das chaves.")
        self.csv = tk.StringVar()
        self.arquivo("Arquivo CSV", self.csv, [("CSV", "*.csv")])
        self.botao("Converter CSV e gerar Excel", self._executar).pack(anchor="w", pady=(16, 0))
        self.status.set("Selecione o CSV para começar.")
        self.barra_status()

    def _executar(self):
        origem = self.csv.get()
        if not origem:
            messagebox.showerror("Arquivo", "Selecione um arquivo CSV.", parent=self)
            return
        destino = self.destino(Path(origem).stem + "_em_colunas.xlsx", [origem])
        if not destino:
            return

        def concluir(r):
            msg, metricas = resultados.resumo_conversor(*r)
            self.concluido("Conversor de CSV", destino, msg, metricas)
        self.rodar(lambda: converter(origem, destino), concluir, "Convertendo o CSV e conferindo os dados…")


# ══════════════════════════════════════════════════════════════════════════════
#  Gerador C170
# ══════════════════════════════════════════════════════════════════════════════
class C170Frame(Aba):
    def __init__(self, master):
        super().__init__(master, "Gerador C170",
                         "Gera os registros C170 a partir do CSV da SEFAZ. Revise ou edite as linhas antes de salvar o TXT.")
        self.csv = tk.StringVar()
        self.cst = tk.StringVar()
        self.cfop = tk.StringVar()
        self.excecoes = tk.StringVar()
        self.gerada = None
        self.arquivo("CSV da SEFAZ", self.csv, [("CSV", "*.csv")])
        linha = tk.Frame(self.corpo, bg=theme.BG_APP)
        linha.pack(fill="x", pady=(10, 0))
        self.campo(linha, "CST padrão (3 dígitos)", self.cst, 20)
        self.campo(linha, "CFOP padrão (4 dígitos)", self.cfop, 20)
        self.campo(linha, "Exceções: 5=210/2652; 8=060/1403", self.excecoes, 38)
        botoes = tk.Frame(self.corpo, bg=theme.BG_APP)
        botoes.pack(fill="x", pady=(10, 0))
        self.botao("Gerar / visualizar", self._gerar, pai=botoes).pack(side="left")
        self.botao("Salvar TXT editado", self._salvar, secundario=True, pai=botoes).pack(side="left", padx=8)
        self.status.set("Selecione o CSV e informe CST e CFOP.")
        self.barra_status()
        self.texto = self.editor()
        tk.Label(self.corpo, text="TXT somente com C170. Confira C100, C190, cadastros e valide no PVA.",
                 bg=theme.BG_APP, fg=theme.FG_MUTED, font=("Segoe UI", 9)).pack(anchor="w")

    def _config(self):
        return self.csv.get(), self.cst.get().strip(), self.cfop.get().strip(), self.excecoes.get()

    def _gerar(self):
        origem, cst, cfop, ex = self._config()
        if self.texto.get("1.0", "end-1c").strip() and not messagebox.askyesno(
                "Gerar visualização", "Gerar novamente substitui o conteúdo atual, inclusive edições. Continuar?", parent=self):
            return
        try:
            if not origem:
                raise ValueError("Selecione o CSV da SEFAZ.")
            linhas = c170.preparar(origem, cst, cfop, ex)
        except Exception as e:
            messagebox.showerror("Gerador C170", str(e), parent=self)
            return
        self.texto.delete("1.0", "end")
        self.texto.insert("1.0", "\n".join(linhas))
        self.texto.edit_reset()
        self.gerada = self._config()
        self.status.set(f"{len(linhas)} linhas geradas. Revise, edite se necessário e salve.")

    def _salvar(self):
        if self.gerada is None:
            messagebox.showerror("Gerador C170", "Gere a visualização primeiro.", parent=self)
            return
        if self._config() != self.gerada:
            messagebox.showerror("Gerador C170", "O CSV ou os critérios mudaram após gerar. Gere novamente antes de salvar.", parent=self)
            return
        texto = self.texto.get("1.0", "end-1c")
        try:
            c170.validar_linhas(texto)
        except Exception as e:
            messagebox.showerror("Revisar linhas", str(e), parent=self)
            return
        destino = self.destino("Registros_C170.txt", [self.csv.get()], ".txt", ("Texto", "*.txt"))
        if not destino:
            return
        self.rodar(lambda: c170.salvar_texto(texto, destino),
                   lambda n: self.status.set(f"{n} linhas salvas em {destino}. Confira C100, C190 e PVA."), "Salvando TXT…")


# ══════════════════════════════════════════════════════════════════════════════
#  Escrituração EFD
# ══════════════════════════════════════════════════════════════════════════════
class EfdFrame(Aba):
    def __init__(self, master):
        super().__init__(master, "Escrituração EFD",
                         "Entrada de NF-e modelo 55: gera os registros 0200, C100, C170 e C190 a partir do XML para revisão. "
                         "Não é uma EFD completa — valide no PVA.")
        v = self.v = {k: tk.StringVar() for k in
                      ("xml", "data", "part", "tipo", "cst", "cfop", "aliq", "mov", "pg", "frete", "ex")}
        self.aceito = tk.BooleanVar(value=False)
        self.gerada = None
        self.arquivo("XML da NF-e", v["xml"], [("XML", "*.xml")], self._selecionar)
        linha = tk.Frame(self.corpo, bg=theme.BG_APP)
        linha.pack(fill="x", pady=(8, 0))
        for rot, k, larg in [("Entrada DDMMAAAA", "data", 14), ("Participante 0150", "part", 15), ("Tipo item", "tipo", 8),
                             ("CST ICMS", "cst", 8), ("CFOP", "cfop", 8), ("Alíq. C190", "aliq", 8)]:
            self.campo(linha, rot, v[k], larg)
        linha = tk.Frame(self.corpo, bg=theme.BG_APP)
        linha.pack(fill="x", pady=(8, 0))
        for rot, k, valores, larg in [("Movimentação física", "mov", ["0 - Sim", "1 - Não"], 10),
                                      ("Pagamento C100", "pg", ["0 - À vista", "1 - A prazo", "2 - Outros", "9 - Sem pagamento"], 16),
                                      ("Frete C100", "frete", ["0 - Emitente", "1 - Destinatário", "2 - Terceiros",
                                                              "3 - Próprio emitente", "4 - Próprio destinatário", "9 - Sem frete"], 22)]:
            bloco = tk.Frame(linha, bg=theme.BG_APP)
            bloco.pack(side="left", padx=(0, 12))
            tk.Label(bloco, text=rot, bg=theme.BG_APP, fg=theme.FG_MUTED, font=("Segoe UI", 9)).pack(anchor="w")
            ttk.Combobox(bloco, textvariable=v[k], values=valores, state="readonly", width=larg).pack(anchor="w")
        self.campo(linha, "Exceções por item (ex.: 5=210/2652)", v["ex"], 30)
        tk.Checkbutton(self.corpo, text="Confirmo o modelo sem crédito de ICMS, ST e IPI: bases e impostos serão preenchidos com zero.",
                       variable=self.aceito, bg=theme.BG_APP, fg=theme.FG_TEXT, selectcolor=theme.CARD_BG,
                       activebackground=theme.BG_APP, activeforeground=theme.FG_TEXT).pack(anchor="w", pady=(8, 0))
        botoes = tk.Frame(self.corpo, bg=theme.BG_APP)
        botoes.pack(fill="x", pady=(6, 0))
        self.botao("Gerar registros / visualizar", self._gerar, pai=botoes).pack(side="left")
        self.botao("Salvar TXT revisado", self._salvar, secundario=True, pai=botoes).pack(side="left", padx=8)
        self.status.set("Informe os campos e selecione o XML.")
        self.barra_status()
        self.texto = self.editor(8)

    def _selecionar(self):
        self._escolher(self.v["xml"], [("XML", "*.xml")])
        caminho = self.v["xml"].get()
        if not caminho:
            return
        try:
            import xml.etree.ElementTree as ET
            ns = "{http://www.portalfiscal.inf.br/nfe}"
            cnpj = ET.parse(caminho).getroot().find(f".//{ns}emit/{ns}CNPJ")
            if cnpj is not None and cnpj.text and not self.v["part"].get():
                self.v["part"].set("F" + cnpj.text[:5])   # sugestão; o participante deve existir no 0150
        except Exception:
            pass

    def _config(self):
        return tuple(self.v[k].get().strip() for k in self.v) + (self.aceito.get(),)

    def _gerar(self):
        v = self.v
        if self.texto.get("1.0", "end-1c").strip() and not messagebox.askyesno(
                "Gerar novamente", "A visualização atual e suas edições serão substituídas. Continuar?", parent=self):
            return
        try:
            if not v["xml"].get():
                raise ValueError("Selecione o XML da NF-e.")
            if not self.aceito.get():
                raise ValueError("Confirme o modelo de preenchimento sem crédito antes de gerar.")
            if not (v["mov"].get() and v["pg"].get() and v["frete"].get()):
                raise ValueError("Selecione movimentação física, pagamento e frete.")
            registros, info = efd.gerar(v["xml"].get(), v["data"].get().strip(), v["part"].get().strip(), v["tipo"].get().strip(),
                                        v["cst"].get().strip(), v["cfop"].get().strip(), v["aliq"].get().strip(),
                                        v["mov"].get()[0], v["ex"].get(), v["pg"].get()[0], v["frete"].get()[0])
        except Exception as e:
            messagebox.showerror("Escrituração EFD", str(e), parent=self)
            return
        self.texto.delete("1.0", "end")
        self.texto.insert("1.0", "\n".join(registros))
        self.texto.edit_reset()
        self.gerada = self._config()
        self.status.set(f"{info['itens']} itens, {info['cadastros']} cadastros; NF R$ {info['documento']}; "
                        f"ICMS desonerado R$ {info['icms_deson']}. Confira e edite os registros.")

    def _salvar(self):
        if self.gerada is None:
            messagebox.showerror("Escrituração EFD", "Gere os registros primeiro.", parent=self)
            return
        if self._config() != self.gerada:
            messagebox.showerror("Escrituração EFD", "Os parâmetros mudaram. Gere novamente antes de salvar.", parent=self)
            return
        texto = self.texto.get("1.0", "end-1c")
        destino = self.destino("Escrituracao_EFD_registros.txt", [self.v["xml"].get()], ".txt", ("Texto", "*.txt"))
        if not destino:
            return
        self.rodar(lambda: efd.salvar(texto, destino),
                   lambda n: self.status.set(f"{n} registros salvos em {destino}. Revise o enquadramento fiscal e valide no PVA."),
                   "Salvando TXT…")


# ══════════════════════════════════════════════════════════════════════════════
#  Dashboard SF1 (classificações)
# ══════════════════════════════════════════════════════════════════════════════
class Sf1Frame(Aba):
    def __init__(self, master):
        super().__init__(master, "Dashboard SF1 — Classificações",
                         "Importe a exportação SF1 (CSV) para acompanhar as notas por dia, filial e responsável. "
                         "O autor da classificação só aparece quando vem informado no CSV.")
        self.arq = tk.StringVar()
        self.mes = tk.StringVar(value="Todos")
        self.resp = tk.StringVar(value="Todos")
        self.fil = tk.StringVar(value="Todas")
        self.esp = tk.StringVar(value="Todas")
        self.dia = None
        self.dados_dias = []
        self.mapa = {}
        self.kpis = {}

        filtros = tk.Frame(self.corpo, bg=theme.BG_APP)
        filtros.pack(fill="x")
        self.combos = {}
        for rot, var, larg in [("Arquivo importado", self.arq, 34), ("Mês/ano", self.mes, 10), ("Responsável", self.resp, 12),
                               ("Filial", self.fil, 10), ("Espécie", self.esp, 8)]:
            bloco = tk.Frame(filtros, bg=theme.BG_APP)
            bloco.pack(side="left", padx=(0, 10))
            tk.Label(bloco, text=rot, bg=theme.BG_APP, fg=theme.FG_MUTED, font=("Segoe UI", 9)).pack(anchor="w")
            cb = ttk.Combobox(bloco, textvariable=var, state="readonly", width=larg)
            cb.pack()
            cb.bind("<<ComboboxSelected>>", lambda e, r=rot: self._mudou(r))
            self.combos[rot] = cb
        botoes = tk.Frame(self.corpo, bg=theme.BG_APP)
        botoes.pack(fill="x", pady=(8, 0))
        self.botao("Importar CSV SF1", self._importar, pai=botoes).pack(side="left")
        self.botao("Exportar CSV filtrado", self._exportar, secundario=True, pai=botoes).pack(side="left", padx=8)
        self.botao("Filiais e responsáveis", self._responsaveis, secundario=True, pai=botoes).pack(side="left")
        self.status.set("Importe ou selecione um arquivo SF1.")
        self.barra_status()

        cartoes = tk.Frame(self.corpo, bg=theme.BG_APP)
        cartoes.pack(fill="x", pady=(8, 8))
        for i, (chave, rot) in enumerate([("total", "NOTAS"), ("filiais", "FILIAIS"), ("especies", "ESPÉCIES"), ("invalidos", "SEM DATA/HORA")]):
            c = tk.Frame(cartoes, bg=theme.CARD_BG, highlightbackground=theme.GRID_LINE, highlightthickness=1)
            c.grid(row=0, column=i, sticky="nsew", padx=(0, 8) if i < 3 else 0)
            cartoes.columnconfigure(i, weight=1)
            tk.Label(c, text=rot, bg=theme.CARD_BG, fg=theme.FG_MUTED, font=("Segoe UI", 8, "bold")).pack(anchor="w", padx=10, pady=(6, 0))
            var = tk.StringVar(value="—")
            self.kpis[chave] = var
            tk.Label(c, textvariable=var, bg=theme.CARD_BG, fg=theme.FG_TEXT, font=("Segoe UI", 18, "bold")).pack(anchor="w", padx=10, pady=(0, 6))

        graficos = tk.Frame(self.corpo, bg=theme.BG_APP)
        graficos.pack(fill="x")
        graficos.columnconfigure(0, weight=1)
        graficos.columnconfigure(1, weight=1)
        self.g_dias = self._canvas(graficos, "Notas por dia (clique para detalhar)", 0)
        self.g_filiais = self._canvas(graficos, "Notas por filial (top 10)", 1)
        self.g_dias.bind("<Configure>", lambda e: self._desenhar_dias())
        self.g_dias.bind("<Button-1>", self._clique_dia)
        self.g_filiais.bind("<Configure>", lambda e: self._desenhar_filiais())
        self.dados_filiais = []

        self.horas = tk.StringVar()
        tk.Label(self.corpo, textvariable=self.horas, bg=theme.BG_APP, fg=theme.FG_MUTED, font=("Segoe UI", 9),
                 wraplength=900, justify="left", anchor="w").pack(anchor="w", pady=(6, 4))
        quadro = tk.Frame(self.corpo, bg=theme.BG_APP)
        quadro.pack(fill="both", expand=True)
        cols = [("filial", "Filial", 80), ("numero", "Número", 90), ("serie", "Série", 50), ("data", "Dt. Receb.", 90),
                ("hora", "Hora", 70), ("especie", "Espécie", 70), ("chave", "Chave NF-e", 330),
                ("resp", "Responsável", 110), ("classif", "Classificado por (CSV)", 160), ("ok", "44 dígitos?", 80)]
        self.grade = ttk.Treeview(quadro, columns=[c[0] for c in cols], show="headings", height=8)
        for c, rot, larg in cols:
            self.grade.heading(c, text=rot)
            self.grade.column(c, width=larg, stretch=(c == "chave"))
        sy = ttk.Scrollbar(quadro, orient="vertical", command=self.grade.yview)
        self.grade.configure(yscrollcommand=sy.set)
        self.grade.pack(side="left", fill="both", expand=True)
        sy.pack(side="left", fill="y")
        self._recarregar()

    def _canvas(self, pai, titulo, col):
        quadro = tk.Frame(pai, bg=theme.CARD_BG, highlightbackground=theme.GRID_LINE, highlightthickness=1)
        quadro.grid(row=0, column=col, sticky="nsew", padx=(0, 6) if col == 0 else (6, 0))
        tk.Label(quadro, text=titulo, bg=theme.CARD_BG, fg=theme.FG_TEXT, font=("Segoe UI Semibold", 9)).pack(anchor="w", padx=10, pady=(6, 0))
        c = tk.Canvas(quadro, bg=theme.CARD_BG, height=130, highlightthickness=0)
        c.pack(fill="x", padx=6, pady=(0, 6))
        return c

    # ---------- dados
    def _id(self):
        return self.mapa.get(self.arq.get())

    def _recarregar(self, selecionar=None):
        regs = sf1.importacoes()
        self.mapa = {f"{r[0]} | {r[1]} | {r[2]} | {r[3]:,} notas": r[0] for r in regs}
        self.combos["Arquivo importado"].configure(values=list(self.mapa))
        if selecionar is not None:
            self.arq.set(next((k for k, v in self.mapa.items() if v == selecionar), ""))
        elif self.arq.get() not in self.mapa:
            self.arq.set(next(iter(self.mapa), ""))
        self.combos["Responsável"].configure(values=["Todos"] + sorted({r[1] for r in sf1.cadastro_responsaveis()}))
        self._ajustar()

    def _mudou(self, rotulo):
        if rotulo in ("Arquivo importado", "Responsável"):
            self._ajustar()
        else:
            self._atualizar()

    def _ajustar(self):
        ident = self._id()
        if not ident:
            return
        filiais, especies, meses = sf1.filtros(ident, self.resp.get())
        for rot, var, valores, padrao in [("Filial", self.fil, filiais, "Todas"), ("Espécie", self.esp, especies, "Todas"),
                                          ("Mês/ano", self.mes, meses, "Todos")]:
            opcoes = [padrao] + valores
            self.combos[rot].configure(values=opcoes)
            if var.get() not in opcoes:
                var.set(padrao)
        self._atualizar()

    def _filtro(self):
        return dict(filial=self.fil.get(), especie=self.esp.get(), mes=self.mes.get(), responsavel=self.resp.get())

    def _atualizar(self):
        ident = self._id()
        if not ident:
            return
        r = sf1.resumo(ident, **self._filtro())
        self.status.set(f"{r['total']} notas no filtro. Responsável: {self.resp.get()}.")
        for chave, valor in [("total", r["total"]), ("filiais", len(r["por_filial"])), ("especies", len(r["por_especie"])),
                             ("invalidos", r["sem_data_hora"])]:
            self.kpis[chave].set(f"{valor:,}".replace(",", "."))
        horas = sorted(r["por_hora"], key=lambda x: x[2], reverse=True)[:8]
        self.horas.set("Principais horários:  " + "   |   ".join(f"{d[8:10]}/{d[5:7]} {h}h: {q}" for d, h, q in horas)
                       if horas else "Sem registros com data e hora válidas.")
        self.dia = None
        self.dados_dias = self._dias(dict(r["por_dia"]))
        self.dados_filiais = r["por_filial"]
        self._desenhar_dias()
        self._desenhar_filiais()
        self._preencher()

    def _dias(self, por_dia):
        return resultados.dias_do_grafico(por_dia, self.mes.get())

    def _preencher(self):
        for i in self.grade.get_children():
            self.grade.delete(i)
        for row in sf1.notas(self._id(), dia=self.dia, limite=500, **self._filtro()):
            self.grade.insert("", "end", values=(*row[:-1], "Sim" if row[-1] else "Verificar"))

    # ---------- gráficos
    def _desenhar_dias(self):
        c = self.g_dias
        c.delete("all")
        w = max(c.winfo_width(), 300)
        h = 130
        esq, dir_, base, topo = 30, w - 12, h - 22, 14
        if not self.dados_dias:
            c.create_text(w / 2, h / 2, text="Sem datas no período", fill=theme.FG_MUTED)
            return
        maior = max(v for _, v in self.dados_dias) or 1
        pts = []
        for i, (d, v) in enumerate(self.dados_dias):
            x = esq + (dir_ - esq) * i / max(1, len(self.dados_dias) - 1)
            y = base - (base - topo) * v / maior
            pts += [x, y]
            c.create_text(x, h - 9, text=d[8:10], fill=theme.FG_MUTED, font=("Segoe UI", 7))
        c.create_line(esq, base, dir_, base, fill=theme.GRID_LINE)
        if len(pts) > 2:
            c.create_line(*pts, fill=theme.ACCENT_BLUE, width=2)
        for i in range(0, len(pts), 2):
            c.create_oval(pts[i] - 2, pts[i + 1] - 2, pts[i] + 2, pts[i + 1] + 2, fill=theme.ACCENT_CYAN, outline="")
        c.create_text(4, topo, text=str(maior), anchor="w", fill=theme.FG_MUTED, font=("Segoe UI", 8))

    def _desenhar_filiais(self):
        c = self.g_filiais
        c.delete("all")
        dados = self.dados_filiais[:10]
        w = max(c.winfo_width(), 300)
        if not dados:
            c.create_text(w / 2, 65, text="Sem filiais no filtro", fill=theme.FG_MUTED)
            return
        maior = max(v for _, v in dados) or 1
        larg = (w - 20) / len(dados)
        for i, (f, q) in enumerate(dados):
            x = 10 + i * larg + larg * .17
            bw = larg * .66
            y = 100 - 80 * q / maior
            c.create_rectangle(x, y, x + bw, 100, fill=theme.ACCENT_BLUE, outline="")
            c.create_text(x + bw / 2, y - 8, text=str(q), fill=theme.FG_TEXT, font=("Segoe UI", 8))
            c.create_text(x + bw / 2, 114, text=f[-3:], fill=theme.FG_MUTED, font=("Segoe UI", 8))

    def _clique_dia(self, ev):
        if not self.dados_dias:
            return
        w = max(self.g_dias.winfo_width(), 300)
        i = round((ev.x - 30) / max(1, w - 42) * max(1, len(self.dados_dias) - 1))
        dia, quant = self.dados_dias[max(0, min(i, len(self.dados_dias) - 1))]
        self.dia = dia
        self.status.set(f"Dia {dia[8:10]}/{dia[5:7]}/{dia[:4]}: {quant:,} notas".replace(",", "."))
        self._preencher()

    # ---------- ações
    def _importar(self):
        caminho = filedialog.askopenfilename(parent=self, title="Selecionar exportação SF1", filetypes=[("CSV", "*.csv")])
        if not caminho:
            return

        def concluir(r):
            ident, total, invalidos = r
            self._recarregar(selecionar=ident)
            ignoradas = sf1.estatisticas_importacao(ident)[2]
            self.status.set(f"Importação concluída: {total} notas; {invalidos} sem data/hora válida; "
                            f"{ignoradas} linhas de outras filiais ignoradas.")
            try:
                historico.registrar("Dashboard SF1", caminho, f"{total} notas importadas", total=total,
                                    conformes=total - invalidos, divergencias=invalidos)
            except Exception:
                pass
        self.rodar(lambda: sf1.importar(caminho), concluir, "Importando SF1 para o banco local…")

    def _exportar(self):
        ident = self._id()
        if not ident:
            messagebox.showwarning("SF1", "Importe ou selecione um arquivo.", parent=self)
            return
        destino = self.destino("Relatorio_SF1_Filtrado.csv", [], ".csv", ("CSV", "*.csv"))
        if destino:
            sf1.exportar_csv(destino, ident, **self._filtro())
            messagebox.showinfo("SF1", "Relatório exportado com todos os registros filtrados.", parent=self)

    def _responsaveis(self):
        j = tk.Toplevel(self)
        j.title("Filiais e responsáveis")
        j.geometry("380x460")
        j.configure(bg=theme.BG_APP)
        tk.Label(j, text="Vínculo por filial; não comprova autoria da classificação.", bg=theme.BG_APP,
                 fg=theme.FG_MUTED, wraplength=340).pack(padx=16, pady=10)
        t = ttk.Treeview(j, columns=("f", "r"), show="headings", height=15)
        t.heading("f", text="Filial")
        t.heading("r", text="Responsável")
        t.pack(fill="both", expand=True, padx=16, pady=(0, 16))
        for f, r in sf1.cadastro_responsaveis():
            t.insert("", "end", values=(f, r))


# ══════════════════════════════════════════════════════════════════════════════
#  Histórico e pendências
# ══════════════════════════════════════════════════════════════════════════════
class HistoricoFrame(Aba):
    def __init__(self, master):
        super().__init__(master, "Histórico e pendências",
                         "Execuções das ferramentas fiscais e acompanhamento das correções. Os dados ficam neste computador.")
        self.periodo = tk.StringVar(value="Todos")
        self.filial = tk.StringVar(value="Todas")
        self.novo_status = tk.StringVar(value="Em análise")
        self.nota = tk.StringVar()
        linha = tk.Frame(self.corpo, bg=theme.BG_APP)
        linha.pack(fill="x")
        for rot, var, vals in [("Período", self.periodo, ["Todos", "30 dias", "90 dias"]), ("Filial", self.filial, ["Todas"])]:
            bloco = tk.Frame(linha, bg=theme.BG_APP)
            bloco.pack(side="left", padx=(0, 10))
            tk.Label(bloco, text=rot, bg=theme.BG_APP, fg=theme.FG_MUTED, font=("Segoe UI", 9)).pack(anchor="w")
            cb = ttk.Combobox(bloco, textvariable=var, values=vals, state="readonly", width=14)
            cb.pack()
            cb.bind("<<ComboboxSelected>>", lambda e: self.atualizar())
            if rot == "Filial":
                self.cb_filial = cb
        self.botao("Atualizar", self.atualizar, pai=linha).pack(side="left", pady=(16, 0))
        self.botao("Exportar CSV", self._exportar, secundario=True, pai=linha).pack(side="left", padx=8, pady=(16, 0))
        self.metricas = tk.StringVar()
        tk.Label(self.corpo, textvariable=self.metricas, bg=theme.BG_APP, fg=theme.FG_TEXT, font=("Segoe UI Semibold", 10),
                 wraplength=900, justify="left").pack(anchor="w", pady=10)
        self.rotulo("Execuções")
        self.exec_grade = self._grade([("data", "Data", 130), ("modulo", "Módulo", 170), ("filial", "Filial", 90), ("total", "Analisados", 80),
                                       ("div", "Divergências", 90), ("arq", "Relatório", 280)], 6)
        self.rotulo("Pendências")
        self.pend_grade = self._grade([("id", "ID", 50), ("modulo", "Módulo", 150), ("filial", "Filial", 90), ("status", "Status", 90),
                                       ("obs", "Observação", 180), ("desc", "Descrição", 380)], 6)
        linha = tk.Frame(self.corpo, bg=theme.BG_APP)
        linha.pack(fill="x", pady=8)
        ttk.Combobox(linha, textvariable=self.novo_status, values=list(historico.STATUS), state="readonly", width=14).pack(side="left")
        ttk.Entry(linha, textvariable=self.nota, width=50).pack(side="left", padx=8, fill="x", expand=True)
        self.botao("Atualizar pendência", self._salvar, pai=linha).pack(side="left")
        self.atualizar()

    def _grade(self, cols, altura):
        quadro = tk.Frame(self.corpo, bg=theme.BG_APP)
        quadro.pack(fill="both", expand=True)
        t = ttk.Treeview(quadro, columns=[c[0] for c in cols], show="headings", height=altura)
        for c, rot, larg in cols:
            t.heading(c, text=rot)
            t.column(c, width=larg)
        sy = ttk.Scrollbar(quadro, orient="vertical", command=t.yview)
        t.configure(yscrollcommand=sy.set)
        t.pack(side="left", fill="both", expand=True)
        sy.pack(side="left", fill="y")
        return t

    def atualizar(self):
        filiais = ["Todas"] + historico.filiais()
        self.cb_filial.configure(values=filiais)
        if self.filial.get() not in filiais:
            self.filial.set("Todas")
        dados = historico.listar(self.periodo.get(), self.filial.get())
        pend = historico.pendencias(self.periodo.get(), self.filial.get())
        for g in (self.exec_grade, self.pend_grade):
            for i in g.get_children():
                g.delete(i)
        for r in dados:
            self.exec_grade.insert("", "end", values=(r[1], r[2], r[5], r[6], r[8], Path(r[3] or "").name))
        for r in pend:
            self.pend_grade.insert("", "end", iid=str(r[0]), values=(r[0], r[1], r[3], r[4], r[5], r[2]))
        abertas = sum(p[4] not in ("Corrigida", "Descartada") for p in pend)
        self.metricas.set(f"Execuções: {len(dados)}   |   Analisados: {sum(r[6] for r in dados)}   |   Conformes: {sum(r[7] for r in dados)}"
                          f"   |   Divergências: {sum(r[8] for r in dados)}   |   Alertas: {sum(r[9] for r in dados)}   |   Pendências abertas: {abertas}")

    def _salvar(self):
        sel = self.pend_grade.selection()
        if not sel:
            messagebox.showinfo("Pendência", "Selecione uma pendência.", parent=self)
            return
        historico.atualizar(int(sel[0]), self.novo_status.get(), self.nota.get())
        self.atualizar()

    def _exportar(self):
        destino = self.destino("Historico_Fiscal.csv", [], ".csv", ("CSV", "*.csv"))
        if not destino:
            return
        with open(destino, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(["ID", "Data", "Módulo", "Arquivo", "Descrição", "Filial", "Total", "Conformes", "Divergências", "Alertas"])
            w.writerows(historico.listar(self.periodo.get(), self.filial.get()))
        messagebox.showinfo("Exportação", "Histórico exportado.", parent=self)


# ══════════════════════════════════════════════════════════════════════════════
#  Janela
# ══════════════════════════════════════════════════════════════════════════════
def _build_content(win) -> None:
    win.title("Central Fiscal")
    win.geometry("1100x760")
    win.minsize(900, 600)
    win.configure(bg=theme.BG_APP)
    theme.apply_theme(win)

    from conferencia_legado_protheus import ConferenciaFrame

    nb = ttk.Notebook(win)
    nb.pack(fill="both", expand=True)
    abas = [("Dashboard SF1", Sf1Frame), ("Legado x Protheus", ConferenciaFrame), ("Compara TES", TesFrame),
            ("Contas de despesas", DespesasFrame), ("Devolução", DevolucaoFrame), ("Conversor CSV", ConversorFrame),
            ("Gerador C170", C170Frame), ("Escrituração EFD", EfdFrame), ("Histórico", HistoricoFrame)]
    quadros = {}
    for nome, classe in abas:
        quadros[nome] = classe(nb)
        nb.add(quadros[nome], text=nome)
    # O histórico é lido ao abrir a aba, para refletir as execuções feitas nas outras.
    nb.bind("<<NotebookTabChanged>>",
            lambda e: quadros["Histórico"].atualizar() if nb.tab(nb.select(), "text") == "Histórico" else None)


if __name__ == "__main__":
    root = tk.Tk()
    _build_content(root)
    root.mainloop()
