"""Interface gráfica (Tkinter). Contém apenas a camada visual: toda a lógica
está em validacao.py / processamento.py / regras.py."""
import queue
import threading
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk
from pathlib import Path

import mapeamento as m
from filtro import Selecao, catalogar, grupos_do_cliente
from gravacao import gravar
from processamento import ErroValidacao, formatar_resumo, simular
from texto import normalizar
from validacao import entradas_inalteradas, validar

TITULO = "Automação do Relatório de Qualidade — v2026.10.19-streaming"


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
        self.rowconfigure(6, weight=1)

        self.var_relatorio = tk.StringVar()
        self.var_origem = tk.StringVar()
        self.var_saida = tk.StringVar()
        self.var_cliente = tk.StringVar()
        self.var_grupo = tk.StringVar()
        self._resultado_pronto = False
        self._ocupado = False
        self._catalogo = None
        self._clientes_por_rotulo = {}   # texto exibido -> filtro.InfoCliente
        self._grupos_por_rotulo = {}     # texto exibido -> nome do grupo
        self._todos_rotulos_cliente = []
        self._ultimo_resultado = None
        self._validacao_pronta = None
        self._selecao_simulada = None
        self._conectar_observadores()

        self._linha_arquivo(0, "Relatório (.xlsx, .xlsm ou .xlsb):", self.var_relatorio, self._escolher_relatorio)
        self._linha_arquivo(1, "ACIONAMENTOS (.xlsx, .xlsm ou .xlsb):", self.var_origem, self._escolher_origem)
        self._linha_arquivo(2, "Salvar resultado como (.xlsx):", self.var_saida, self._escolher_saida)
        self._montar_selecao_cliente(3)

        botoes = ttk.Frame(self)
        botoes.grid(row=4, column=0, columnspan=3, sticky="w", pady=(10, 6))
        self.btn_validar = ttk.Button(botoes, text="1. Validar arquivos", command=self._validar)
        self.btn_validar.pack(side="left")
        self.btn_simular = ttk.Button(botoes, text="2. Simular importação", command=self._simular)
        self.btn_simular.pack(side="left", padx=8)
        self.btn_gravar = ttk.Button(botoes, text="3. Gravar nova cópia", command=self._gravar, state="disabled")
        self.btn_gravar.pack(side="left")

        ttk.Label(self, foreground="#555555", wraplength=1000, justify="left", text=(
            "A simulação não altera arquivos. Modelos XLSB podem ser lidos e, com LibreOffice instalado, "
            "convertidos apenas em uma cópia temporária durante a gravação. A saída é XLSX; se necessário, "
            "converta-a manualmente para XLSB.")
        ).grid(row=5, column=0, columnspan=3, sticky="w")

        self.abas = ttk.Notebook(self)
        self.abas.grid(row=6, column=0, columnspan=3, sticky="nsew", pady=(8, 0))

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

    def _montar_selecao_cliente(self, linha):
        quadro = ttk.LabelFrame(self, text="Cliente do relatório", padding=8)
        quadro.grid(row=linha, column=0, columnspan=3, sticky="ew", pady=(8, 0))
        quadro.columnconfigure(1, weight=1)
        ttk.Label(quadro, text="Cliente:").grid(row=0, column=0, sticky="w")
        self.cb_cliente = ttk.Combobox(quadro, textvariable=self.var_cliente, width=48)
        self.cb_cliente.grid(row=0, column=1, sticky="ew", padx=8)
        self.cb_cliente.bind("<KeyRelease>", self._filtrar_clientes)
        self.cb_cliente.bind("<<ComboboxSelected>>", self._cliente_escolhido)
        self.btn_carregar = ttk.Button(quadro, text="Carregar clientes", command=self._carregar_clientes)
        self.btn_carregar.grid(row=0, column=2)
        ttk.Label(quadro, text="Contratos:").grid(row=1, column=0, sticky="w", pady=(6, 0))
        self.cb_grupo = ttk.Combobox(quadro, textvariable=self.var_grupo, state="disabled", width=48)
        self.cb_grupo.grid(row=1, column=1, sticky="ew", padx=8, pady=(6, 0))
        self.lbl_cliente_info = ttk.Label(quadro, foreground="#555555", wraplength=900, justify="left",
                                          text="Selecione o ACIONAMENTOS para listar os clientes. "
                                               "Digite no campo Cliente para filtrar a lista.")
        self.lbl_cliente_info.grid(row=2, column=0, columnspan=3, sticky="w", pady=(6, 0))

    # ------------------------------------------------------- seleção de cliente
    def _conectar_observadores(self):
        """Entradas invalidam a validação; cliente/grupo invalidam só a simulação."""
        for variavel in (self.var_relatorio, self.var_origem):
            variavel.trace_add("write", self._arquivos_alterados)
        for variavel in (self.var_cliente, self.var_grupo):
            variavel.trace_add("write", self._entrada_alterada)
        self.var_saida.trace_add("write", self._saida_alterada)
        self.var_origem.trace_add("write", self._origem_alterada)

    def _saida_alterada(self, *_):
        """Atualiza a habilitação de gravação sem invalidar a simulação válida."""
        self._atualizar_botao_gravar()

    def _origem_alterada(self, *_):
        """Trocou o arquivo ACIONAMENTOS: a lista de clientes anterior deixa de valer."""
        self._catalogo = None
        self._clientes_por_rotulo = {}
        self._grupos_por_rotulo = {}
        self._todos_rotulos_cliente = []
        self.cb_cliente.configure(values=())
        self.var_cliente.set("")
        self._configurar_grupos(None)

    def _carregar_clientes(self):
        origem = self.var_origem.get().strip()
        if not origem:
            messagebox.showwarning(TITULO, "Selecione primeiro o arquivo ACIONAMENTOS.")
            return
        self._executar(lambda: catalogar(origem), self._clientes_carregados,
                       "Lendo clientes do arquivo…")

    def _clientes_carregados(self, catalogo):
        self._catalogo = catalogo
        self._clientes_por_rotulo = {
            f"{c.rotulo}  ({c.total_selecionavel} registros)": c for c in catalogo.ordenados()}
        self._todos_rotulos_cliente = list(self._clientes_por_rotulo)
        self.cb_cliente.configure(values=self._todos_rotulos_cliente)
        self.var_cliente.set("")
        self._configurar_grupos(None)
        texto = f"{len(catalogo.clientes)} clientes encontrados em {catalogo.total_registros} registros."
        for rotulo, n in catalogo.sem_relatorio.items():
            texto += f" '{rotulo}' ({n} registros) não gera relatório próprio e foi excluído da lista."
        if catalogo.sem_cliente:
            texto += f" {catalogo.sem_cliente} linha(s) sem Cliente preenchido foram ignoradas."
        self.lbl_cliente_info.configure(text=texto + " Escolha o cliente.")

    def _filtrar_clientes(self, evento):
        """Filtra a lista conforme o texto digitado (sem acento/caixa)."""
        if getattr(evento, "keysym", "") in ("Up", "Down", "Return", "Tab", "Escape", "Left", "Right"):
            return
        digitado = normalizar(self.var_cliente.get())
        if not digitado:
            self.cb_cliente.configure(values=self._todos_rotulos_cliente)
            return
        self.cb_cliente.configure(values=[r for r in self._todos_rotulos_cliente
                                          if digitado in normalizar(r)])

    def _cliente_escolhido(self, _evento=None):
        self._configurar_grupos(self._clientes_por_rotulo.get(self.var_cliente.get()))

    def _configurar_grupos(self, info):
        """Habilita a escolha do grupo de contratos só para clientes que exigem (E+ Saúde)."""
        self._grupos_por_rotulo = {}
        self.var_grupo.set("")
        if info is None:
            self.cb_grupo.configure(values=(), state="disabled")
            return
        if info.exige_grupo:
            for grupo in grupos_do_cliente(info.chave):
                rotulo = f"{grupo.nome}  ({info.grupos.get(grupo.nome, 0)} registros)"
                self._grupos_por_rotulo[rotulo] = grupo.nome
            self.cb_grupo.configure(values=list(self._grupos_por_rotulo), state="readonly")
            detalhe = (f" {info.sem_grupo} registro(s) de contratos sem relatório serão ignorados."
                       if info.sem_grupo else "")
            self.lbl_cliente_info.configure(
                text=f"{info.rotulo}: relatórios separados por contrato. Escolha o grupo de contratos.{detalhe}")
        else:
            self.cb_grupo.configure(values=("Todos os contratos",), state="disabled")
            self.var_grupo.set("Todos os contratos")
            self.lbl_cliente_info.configure(
                text=f"{info.rotulo}: relatório único com os {len(info.contratos)} contrato(s) do cliente reunidos.")

    def _selecao_atual(self):
        """filtro.Selecao escolhida na tela, ou None se ainda incompleta."""
        info = self._clientes_por_rotulo.get(self.var_cliente.get())
        if info is None:
            return None
        grupo = ""
        if info.exige_grupo:
            grupo = self._grupos_por_rotulo.get(self.var_grupo.get(), "")
            if not grupo:
                return None
        return Selecao(info.chave, info.rotulo, grupo)

    # ---------------------------------------------------- processamento em 2º plano
    def _executar(self, tarefa, ao_concluir, mensagem):
        """Roda 'tarefa' fora da thread da janela (para não congelar com arquivos grandes).

        A tarefa não toca em widgets; o resultado volta para a thread principal.
        """
        if self._ocupado:
            return
        self._definir_ocupado(True, mensagem)
        fila = queue.Queue()

        def trabalho():
            try:
                fila.put(("ok", tarefa()))
            except BaseException as exc:  # repassa qualquer falha para a thread principal
                fila.put(("erro", exc))

        threading.Thread(target=trabalho, daemon=True).start()

        def verificar():
            try:
                tipo, valor = fila.get_nowait()
            except queue.Empty:
                self.after(100, verificar)
                return
            self._definir_ocupado(False)
            if tipo == "ok":
                ao_concluir(valor)
            else:
                self._tratar_erro(valor)

        self.after(100, verificar)

    def _definir_ocupado(self, ocupado, mensagem=""):
        self._ocupado = ocupado
        estado = "disabled" if ocupado else "normal"
        for botao in (self.btn_validar, self.btn_simular, self.btn_carregar):
            botao.configure(state=estado)
        self.raiz.configure(cursor="watch" if ocupado else "")
        if ocupado:
            self.lbl_cliente_info.configure(text=mensagem)
        self._atualizar_botao_gravar()

    def _tratar_erro(self, exc):
        self._resultado_pronto = False
        self._atualizar_botao_gravar()
        if isinstance(exc, ErroValidacao):
            self._mostrar_texto(self._texto_erros(exc.erros))
            messagebox.showerror(TITULO, "Foram encontrados problemas. Veja os detalhes na aba Resumo.")
        else:
            self._falha_inesperada(exc)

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
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm *.xlsb"), ("Todos os arquivos", "*.*")])
        if caminho:
            self.var_origem.set(caminho)
            self._carregar_clientes()

    def _escolher_saida(self):
        selecao = self._selecao_atual()
        sugestao = f"Relatório de Qualidade - {selecao.sugestao_nome_arquivo}.xlsx" if selecao else ""
        caminho = filedialog.asksaveasfilename(
            title="Salvar resultado como", defaultextension=".xlsx", initialfile=sugestao,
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
        """Cliente/grupo mudou: mantém a validação dos arquivos, invalida a simulação."""
        self._resultado_pronto = False
        self._ultimo_resultado = None
        self._selecao_simulada = None
        self._atualizar_botao_gravar()

    def _arquivos_alterados(self, *_):
        """Caminho de entrada mudou: invalida validação e simulação."""
        self._validacao_pronta = None
        self._entrada_alterada()

    def _atualizar_botao_gravar(self):
        habilitar = (self._resultado_pronto and not self._ocupado
                     and self._ultimo_resultado is not None
                     and self._ultimo_resultado.gravacao_suportada
                     and self._selecao_atual() is not None
                     and bool(self.var_relatorio.get().strip())
                     and bool(self.var_origem.get().strip()))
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
        self._ultimo_resultado = None
        self._selecao_simulada = None
        self._validacao_pronta = None
        self._atualizar_botao_gravar()
        self._limpar_tabelas()
        try:
            v = validar(*self._parametros(), somente_leitura=True)
        except Exception as exc:  # falha inesperada: nunca deixar a janela “morrer” em silêncio
            self._falha_inesperada(exc)
            return
        if v.erros:
            self._mostrar_texto(self._texto_erros(v.erros, v.avisos))
            messagebox.showerror(TITULO, "Foram encontrados problemas nos arquivos.\nVeja os detalhes na aba Resumo.")
            return
        self._validacao_pronta = v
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
        selecao = self._selecao_atual()
        if selecao is None:
            messagebox.showwarning(
                TITULO, "Selecione o cliente do relatório na lista (e o grupo de contratos, "
                        "quando solicitado) antes de simular.")
            return
        relatorio, origem, saida = self._parametros()
        validacao_previa = self._validacao_pronta
        self._executar(lambda: self._simular_com_cache(
                           relatorio, origem, saida, selecao, validacao_previa),
                       lambda res: self._simulacao_concluida(
                           res, relatorio, origem, selecao), "Simulando importação…")

    @staticmethod
    def _simular_com_cache(relatorio, origem, saida, selecao, validacao_previa):
        """Revalida em segundo plano se o fingerprint mudou; caso contrário, reutiliza-o."""
        if validacao_previa is not None and not entradas_inalteradas(
                validacao_previa, relatorio, origem):
            validacao_previa = None
        return simular(relatorio, origem, saida, selecao=selecao,
                       validacao_previa=validacao_previa)

    def _exibir_resultado(self, res):
        self._limpar_tabelas()
        self._preencher(self.tree_atend, m.COLUNAS_ATENDIMENTOS, res.atendimentos)
        self._preencher(self.tree_online, m.COLUNAS_ONLINE, res.online)
        self._preencher(self.tree_agendamento, m.COLUNAS_AGENDAMENTO, res.agendamentos)
        self._preencher(self.tree_contatos_ativos, m.COLUNAS_CONTATOS_ATIVOS, res.contatos_ativos)
        for o in res.pendencias:
            self.tree_pend.insert("", "end", values=(o.aba_origem, o.linha_origem, o.mensagem))

    def _simulacao_concluida(self, res, relatorio_snapshot=None, origem_snapshot=None,
                             selecao_snapshot=None):
        caminhos_iguais = (
            relatorio_snapshot is None
            or (self.var_relatorio.get().strip() == relatorio_snapshot
                and self.var_origem.get().strip() == origem_snapshot)
        )
        selecao_igual = selecao_snapshot is None or self._selecao_atual() == selecao_snapshot
        if not caminhos_iguais or not selecao_igual:
            self._validacao_pronta = res.validacao if caminhos_iguais else None
            self._ultimo_resultado = None
            self._selecao_simulada = None
            self._resultado_pronto = False
            self._limpar_tabelas()
            self._mostrar_texto(
                "A simulação terminou, mas foi descartada porque os arquivos de entrada ou "
                "a seleção de cliente mudaram durante o processamento. Execute a simulação novamente."
            )
            self._atualizar_botao_gravar()
            messagebox.showwarning(TITULO, "As entradas ou a seleção mudaram durante a simulação. "
                                           "O resultado foi descartado; simule novamente.")
            return
        self._exibir_resultado(res)
        self._mostrar_texto(formatar_resumo(res))
        self._ultimo_resultado = res
        self._validacao_pronta = res.validacao
        self._selecao_simulada = res.selecao
        self._resultado_pronto = True
        self._atualizar_botao_gravar()
        if res.alertas:
            messagebox.showwarning(TITULO, "ATENÇÃO antes de gravar:\n\n" + "\n\n".join(res.alertas))
        elif res.pendencias:
            messagebox.showwarning(TITULO, f"Simulação concluída com {len(res.pendencias)} pendência(s) "
                                           "para revisão. Veja a aba Pendências.")

    def _gravar(self):
        relatorio, origem, saida = self._parametros()
        res = self._ultimo_resultado
        selecao = self._selecao_simulada
        if not self._resultado_pronto or res is None or selecao is None:
            messagebox.showwarning(TITULO, "Faça uma simulação válida antes de gravar.")
            return
        if not res.gravacao_suportada:
            messagebox.showinfo(
                TITULO,
                "Não foi possível preparar o modelo para gravação. "
                "Salve uma cópia .xlsx do relatório ou instale o LibreOffice. "
                "A aplicação produzirá uma nova cópia .xlsx.",
            )
            return
        if not saida:
            messagebox.showwarning(TITULO, "Selecione o caminho da nova cópia .xlsx.")
            return
        # Confirmação explícita do cliente: última barreira contra gravar no relatório errado.
        resumo = (f"Gravar o relatório de:\n    {selecao.descricao}\n\n"
                  f"Serão acrescentados:\n"
                  f"    {m.ABA_ATENDIMENTOS}: {len(res.atendimentos)}\n"
                  f"    {m.ABA_ONLINE}: {len(res.online)}\n"
                  f"    {m.ABA_AGENDAMENTO}: {len(res.agendamentos)}\n"
                  f"    {m.ABA_CONTATOS_ATIVOS}: {len(res.contatos_ativos)}\n"
                  f"Pendências (não gravadas): {len(res.pendencias)}")
        if res.alertas:
            resumo += "\n\nATENÇÃO:\n" + "\n".join(f"  - {a}" for a in res.alertas)
        if not messagebox.askyesno(TITULO, resumo + "\n\nConfirmar gravação?",
                                   icon="warning" if res.alertas else "question"):
            return
        caminho = Path(saida).expanduser()
        existe = caminho.exists()
        if existe and not messagebox.askyesno(
            TITULO,
            f"O arquivo já existe:\n{caminho}\n\nDeseja substituí-lo?",
            icon="warning",
        ):
            return
        self._executar(
            lambda: gravar(relatorio, origem, saida, sobrescrever=existe, selecao=selecao,
                           resultado_previo=res),
            lambda resultado: self._gravacao_concluida(resultado, caminho), "Gravando nova cópia…")

    def _gravacao_concluida(self, res, caminho):
        self._exibir_resultado(res)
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
