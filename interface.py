"""Interface gráfica (Tkinter). Contém apenas a camada visual: toda a lógica
está em validacao.py / processamento.py / regras.py."""
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk
from pathlib import Path

import mapeamento as m
from gravacao import gravar
from processamento import ErroValidacao, formatar_resumo, simular
from validacao import validar

TITULO = "Automação do Relatório de Qualidade"


def formatar_valor(coluna, valor):
    """Formatação só para exibição na pré-visualização."""
    if valor is None:
        return ""
    if isinstance(valor, datetime):
        return valor.strftime("%d/%m/%Y %H:%M:%S" if (valor.hour or valor.minute or valor.second)
                              else "%d/%m/%Y")
    if coluna == "CPF" and isinstance(valor, int):
        return f"{valor:011d}"
    return str(valor)


class App(ttk.Frame):
    def __init__(self, raiz):
        super().__init__(raiz, padding=12)
        self.raiz = raiz
        self.grid(sticky="nsew")
        raiz.columnconfigure(0, weight=1)
        raiz.rowconfigure(0, weight=1)
        self.columnconfigure(1, weight=1)
        self.rowconfigure(5, weight=1)

        self.var_relatorio = tk.StringVar()
        self.var_origem = tk.StringVar()
        self.var_saida = tk.StringVar()
        self._resultado_pronto = False
        for variavel in (self.var_relatorio, self.var_origem, self.var_saida):
            variavel.trace_add("write", self._entrada_alterada)

        self._linha_arquivo(0, "Relatório de Qualidade (.xlsx):", self.var_relatorio, self._escolher_relatorio)
        self._linha_arquivo(1, "ACIONAMENTOS (.xlsx):", self.var_origem, self._escolher_origem)
        self._linha_arquivo(2, "Salvar resultado como (.xlsx):", self.var_saida, self._escolher_saida)

        botoes = ttk.Frame(self)
        botoes.grid(row=3, column=0, columnspan=3, sticky="w", pady=(10, 6))
        ttk.Button(botoes, text="1. Validar arquivos", command=self._validar).pack(side="left")
        ttk.Button(botoes, text="2. Simular importação", command=self._simular).pack(side="left", padx=8)
        self.btn_gravar = ttk.Button(botoes, text="3. Gravar nova cópia", command=self._gravar, state="disabled")
        self.btn_gravar.pack(side="left")

        ttk.Label(self, foreground="#555555", text=(
            "A simulação não altera arquivos. A gravação cria uma nova cópia .xlsx do relatório.")
        ).grid(row=4, column=0, columnspan=3, sticky="w")

        self.abas = ttk.Notebook(self)
        self.abas.grid(row=5, column=0, columnspan=3, sticky="nsew", pady=(8, 0))

        self.txt_resumo = self._aba_texto("Resumo")
        self.tree_atend = self._aba_tabela(m.ABA_ATENDIMENTOS, ["Origem"] + m.COLUNAS_ATENDIMENTOS)
        self.tree_online = self._aba_tabela(m.ABA_ONLINE, ["Origem"] + m.COLUNAS_ONLINE)
        self.tree_agendamento = self._aba_tabela(m.ABA_AGENDAMENTO, ["Origem"] + m.COLUNAS_AGENDAMENTO)
        self.tree_contatos_ativos = self._aba_tabela(
            m.ABA_CONTATOS_ATIVOS, ["Origem"] + m.COLUNAS_CONTATOS_ATIVOS)
        self.tree_pend = self._aba_tabela("Pendências", ["Aba de origem", "Linha", "Motivo"])

    # ------------------------------------------------------------ construção
    def _linha_arquivo(self, linha, rotulo, variavel, comando):
        ttk.Label(self, text=rotulo).grid(row=linha, column=0, sticky="w", pady=3)
        ttk.Entry(self, textvariable=variavel).grid(row=linha, column=1, sticky="ew", padx=8)
        ttk.Button(self, text="Selecionar…", command=comando).grid(row=linha, column=2)

    def _aba_texto(self, titulo):
        quadro = ttk.Frame(self.abas)
        self.abas.add(quadro, text=titulo)
        texto = tk.Text(quadro, wrap="word", height=18, state="disabled")
        barra = ttk.Scrollbar(quadro, command=texto.yview)
        texto.configure(yscrollcommand=barra.set)
        texto.pack(side="left", fill="both", expand=True)
        barra.pack(side="right", fill="y")
        return texto

    def _aba_tabela(self, titulo, colunas):
        quadro = ttk.Frame(self.abas)
        self.abas.add(quadro, text=titulo)
        tree = ttk.Treeview(quadro, columns=colunas, show="headings")
        for c in colunas:
            tree.heading(c, text=c)
            tree.column(c, width=120, minwidth=60)
        vbar = ttk.Scrollbar(quadro, command=tree.yview)
        hbar = ttk.Scrollbar(quadro, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vbar.set, xscrollcommand=hbar.set)
        quadro.rowconfigure(0, weight=1)
        quadro.columnconfigure(0, weight=1)
        tree.grid(row=0, column=0, sticky="nsew")
        vbar.grid(row=0, column=1, sticky="ns")
        hbar.grid(row=1, column=0, sticky="ew")
        return tree

    # --------------------------------------------------------------- seleção
    def _escolher_relatorio(self):
        caminho = filedialog.askopenfilename(
            title="Selecione o Relatório de Qualidade",
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm *.xlsb"), ("Todos os arquivos", "*.*")])
        if caminho:
            self.var_relatorio.set(caminho)

    def _escolher_origem(self):
        caminho = filedialog.askopenfilename(
            title="Selecione o arquivo ACIONAMENTOS",
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm"), ("Todos os arquivos", "*.*")])
        if caminho:
            self.var_origem.set(caminho)

    def _escolher_saida(self):
        caminho = filedialog.asksaveasfilename(
            title="Salvar resultado como", defaultextension=".xlsx",
            filetypes=[("Pasta de Trabalho do Excel", "*.xlsx")])
        if caminho:
            self.var_saida.set(caminho)

    # ---------------------------------------------------------------- exibição
    def _mostrar_texto(self, conteudo):
        self.txt_resumo.configure(state="normal")
        self.txt_resumo.delete("1.0", "end")
        self.txt_resumo.insert("1.0", conteudo)
        self.txt_resumo.configure(state="disabled")
        self.abas.select(0)

    def _limpar_tabelas(self):
        for tree in (self.tree_atend, self.tree_online, self.tree_agendamento,
                     self.tree_contatos_ativos, self.tree_pend):
            tree.delete(*tree.get_children())

    def _preencher(self, tree, colunas, linhas):
        for lin in linhas:
            valores = [f"{lin.aba_origem}, linha {lin.linha_origem}"]
            valores += [formatar_valor(c, v) for c, v in zip(colunas, lin.valores)]
            tree.insert("", "end", values=valores)

    def _parametros(self):
        return (self.var_relatorio.get().strip(), self.var_origem.get().strip(),
                self.var_saida.get().strip() or None)

    def _entrada_alterada(self, *_):
        self._resultado_pronto = False
        self._atualizar_botao_gravar()

    def _atualizar_botao_gravar(self):
        habilitar = (self._resultado_pronto and bool(self.var_relatorio.get().strip())
                     and bool(self.var_origem.get().strip()) and bool(self.var_saida.get().strip()))
        self.btn_gravar.configure(state="normal" if habilitar else "disabled")

    @staticmethod
    def _texto_erros(erros, avisos=()):
        linhas = ["Não foi possível continuar. Corrija os itens abaixo e tente novamente:", ""]
        linhas += [f"  - {e}" for e in erros]
        if avisos:
            linhas += ["", "Avisos:"] + [f"  - {a}" for a in avisos]
        return "\n".join(linhas)

    # ------------------------------------------------------------------ ações
    def _validar(self):
        self._resultado_pronto = False
        self._atualizar_botao_gravar()
        self._limpar_tabelas()
        try:
            v = validar(*self._parametros())
        except Exception as exc:  # falha inesperada: nunca deixar a janela “morrer” em silêncio
            self._falha_inesperada(exc)
            return
        if v.erros:
            self._mostrar_texto(self._texto_erros(v.erros, v.avisos))
            messagebox.showerror(TITULO, "Foram encontrados problemas nos arquivos.\nVeja os detalhes na aba Resumo.")
            return
        linhas = ["Arquivos válidos. Nenhum arquivo foi alterado.", "", "Abas de origem reconhecidas:"]
        linhas += [f"  - {o.titulo} (cabeçalho na linha {o.linha_cabecalho})" for o in v.origens.values()]
        linhas += ["", "Destinos no relatório:"]
        linhas += [f"  - {d.aba}: cabeçalho na linha {d.linha_cabecalho}, "
                   f"próxima linha livre = {d.primeira_linha_livre}" for d in v.destinos.values()]
        if v.avisos:
            linhas += ["", "Avisos:"] + [f"  - {a}" for a in v.avisos]
        self._mostrar_texto("\n".join(linhas))

    def _simular(self):
        self._resultado_pronto = False
        self._atualizar_botao_gravar()
        self._limpar_tabelas()
        try:
            res = simular(*self._parametros())
        except ErroValidacao as exc:
            self._mostrar_texto(self._texto_erros(exc.erros))
            messagebox.showerror(TITULO, "Foram encontrados problemas nos arquivos.\nVeja os detalhes na aba Resumo.")
            return
        except Exception as exc:
            self._falha_inesperada(exc)
            return

        self._preencher(self.tree_atend, m.COLUNAS_ATENDIMENTOS, res.atendimentos)
        self._preencher(self.tree_online, m.COLUNAS_ONLINE, res.online)
        self._preencher(self.tree_agendamento, m.COLUNAS_AGENDAMENTO, res.agendamentos)
        self._preencher(self.tree_contatos_ativos, m.COLUNAS_CONTATOS_ATIVOS, res.contatos_ativos)
        for o in res.pendencias:
            self.tree_pend.insert("", "end", values=(o.aba_origem, o.linha_origem, o.mensagem))
        self._mostrar_texto(formatar_resumo(res))
        self._resultado_pronto = True
        self._atualizar_botao_gravar()
        if res.pendencias:
            messagebox.showwarning(TITULO, f"Simulação concluída com {len(res.pendencias)} pendência(s) "
                                           "para revisão. Veja a aba Pendências.")

    def _gravar(self):
        relatorio, origem, saida = self._parametros()
        if not self._resultado_pronto:
            messagebox.showwarning(TITULO, "Faça uma simulação válida antes de gravar.")
            return
        if not saida:
            messagebox.showwarning(TITULO, "Selecione o caminho da nova cópia .xlsx.")
            return
        caminho = Path(saida).expanduser()
        if caminho.exists() and not messagebox.askyesno(
            TITULO,
            f"O arquivo já existe:\n{caminho}\n\nDeseja substituí-lo?",
            icon="warning",
        ):
            return
        try:
            res = gravar(relatorio, origem, saida, sobrescrever=caminho.exists())
        except ErroValidacao as exc:
            self._mostrar_texto(self._texto_erros(exc.erros))
            messagebox.showerror(TITULO, "Foram encontrados problemas nos arquivos. Veja a aba Resumo.")
            self._resultado_pronto = False
            self._atualizar_botao_gravar()
            return
        except Exception as exc:
            self._falha_inesperada(exc)
            return

        self._limpar_tabelas()
        self._preencher(self.tree_atend, m.COLUNAS_ATENDIMENTOS, res.atendimentos)
        self._preencher(self.tree_online, m.COLUNAS_ONLINE, res.online)
        self._preencher(self.tree_agendamento, m.COLUNAS_AGENDAMENTO, res.agendamentos)
        self._preencher(self.tree_contatos_ativos, m.COLUNAS_CONTATOS_ATIVOS, res.contatos_ativos)
        for o in res.pendencias:
            self.tree_pend.insert("", "end", values=(o.aba_origem, o.linha_origem, o.mensagem))
        self._mostrar_texto(formatar_resumo(res) + f"\n\nArquivo criado: {caminho.resolve()}")
        messagebox.showinfo(TITULO, f"Relatório gravado com sucesso:\n{caminho.resolve()}")

    def _falha_inesperada(self, exc):
        self._mostrar_texto(f"Erro inesperado: {type(exc).__name__}: {exc}")
        messagebox.showerror(TITULO, f"Ocorreu um erro inesperado:\n{type(exc).__name__}: {exc}")


def iniciar():
    raiz = tk.Tk()
    raiz.title(TITULO)
    raiz.geometry("1100x680")
    raiz.minsize(800, 500)
    App(raiz)
    raiz.mainloop()
