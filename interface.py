"""Interface gráfica (Tkinter). Contém apenas a camada visual: toda a lógica
está em validacao.py / processamento.py / regras.py."""
import queue
import sys
import threading
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk
from pathlib import Path

import mapeamento as m
from filtro import Selecao, catalogar, grupos_do_cliente
from bases_adicionais import gravar_com_bases, simular_bases_adicionais
from processamento import ErroValidacao, Ocorrencia, formatar_resumo, simular
from relatorio_resumido import (
    DESTINOS as DESTINOS_RESUMIDO, extrair_clientes,
    gravar_relatorio_resumido, validar_arquivos_resumido,
)
from relatorio_lebes_pet import (
    _programa_pet, competencias_lebes_pet, gravar_relatorio_mensal_com_pet, simular_lebes_pet,
    validar_arquivos_lebes_pet,
)
from recursos_visuais import carregar_imagem_ajustada
from texto import normalizar
from validacao import entradas_inalteradas, validar
from versao import TITULO, VERSAO

# ------------------------------------------------------------------ aparência
FONTE = "Segoe UI"
FONTE_SIMBOLOS = "Segoe UI Symbol"

LATERAL = "#7A0E1C"
LATERAL_ATIVO = "#B01B2E"
VINHO = "#7B1022"
VINHO_ESCURO = "#5A0A17"
FUNDO = "#F6F5F6"
BRANCO = "#FFFFFF"
BORDA = "#E4E0E2"
TEXTO = "#1E1A1C"
CINZA = "#6B6468"
ROSA = "#F6D5DA"
BEGE = "#F1EDE8"
BEGE_BORDA = "#DDD6CF"
VERDE, VERDE_CLARO = "#2E9D57", "#DDF3E5"
AMARELO, AMARELO_CLARO = "#E69B00", "#FFF1D1"
VERMELHO, VERMELHO_CLARO = "#D32F2F", "#FBDADA"
AZUL, AZUL_CLARO = "#2F6FB0", "#EAF1FA"

PLACEHOLDER_GRUPO_VAZIO = "Selecione um cliente primeiro"
PLACEHOLDER_GRUPO = "Selecione o grupo de contratos"
LEGENDA_ERROS = "Registros que não serão processados."
LEGENDA_ERROS_VALIDACAO = "Problemas que impedem o processamento."
TEXTO_INFO_INICIAL = ("Selecione a planilha de origem e carregue a lista de clientes "
                      "para habilitar a seleção de contratos.")
TEXTO_AJUDA = (
    "1. Escolha o Relatório de Qualidade e as bases que deseja processar.\n"
    "2. Carregue os clientes, escolha o cliente (e o grupo de contratos, quando solicitado).\n"
    "3. Valide, simule e grave a nova cópia. As bases adicionais devem conter os dados de um mês.\n\n"
    "ACIONAMENTOS continua funcionando como antes. Reclamações, Telefonia e NPS/CSAT são opcionais. "
    "NPS usa Data da Pesquisa como competência; Cardif é separado pelo Plano (BRB, NEON e MAGALU). "
    "O bloco geral (RMS GERAL) recebe o quadro Rede Mais Saúde da aba Consolidado do arquivo "
    "de NPS; Realizadas e a coluna Anual continuam manuais. CSAT/Satisfação continua manual.\n\n"
    "A simulação não altera arquivos. Modelos XLSB podem ser lidos e, com LibreOffice "
    "instalado, convertidos apenas em uma cópia temporária durante a gravação. A saída é "
    "XLSX; se necessário, converta-a manualmente para XLSB."
)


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


def _milhar(n):
    return f"{n:,}".replace(",", ".")


def _abreviar(texto, limite=26):
    return texto if len(texto) <= limite else texto[: limite - 1] + "…"


def _snapshot_arquivos(caminhos):
    """Assina metadados das entradas da interface, mantendo vazios opcionais como None."""
    resultado = []
    try:
        for caminho in caminhos:
            if not caminho:
                resultado.append(None)
                continue
            arquivo = Path(caminho).expanduser().resolve(strict=True)
            stat = arquivo.stat()
            if not arquivo.is_file():
                return None
            resultado.append((str(arquivo), stat.st_size, stat.st_mtime_ns))
    except OSError:
        return None
    return tuple(resultado)


def _recurso(nome):
    """Localiza recursos tanto no código-fonte quanto no bundle do PyInstaller."""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / nome


# ------------------------------------------------------------ desenho de ícones
def _retangulo_arredondado(c, x1, y1, x2, y2, r, **kw):
    pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2, x2 - r, y2,
           x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
    return c.create_polygon(pts, smooth=True, **kw)


def _desenhar_documento(c, x, y, cor, fundo, w=26, h=32):
    dobra = w * 0.35
    c.create_polygon(x, y, x + w - dobra, y, x + w, y + dobra, x + w, y + h, x, y + h,
                     fill=fundo, outline=cor, width=2)
    c.create_line(x + w - dobra, y, x + w - dobra, y + dobra, x + w, y + dobra, fill=cor, width=2)
    for k in (0.5, 0.65, 0.8):
        c.create_line(x + 5, y + h * k, x + w - 5, y + h * k, fill=cor, width=2)


def _icone_arquivo(pai, fundo):
    c = tk.Canvas(pai, width=40, height=44, bg=fundo, highlightthickness=0)
    _desenhar_documento(c, 7, 5, VINHO, fundo)
    return c


def _icone_circular(pai, fundo_pai, fundo, glifo, cor, tam=44, fonte=15, contorno=None):
    c = tk.Canvas(pai, width=tam, height=tam, bg=fundo_pai, highlightthickness=0)
    c.create_oval(2, 2, tam - 2, tam - 2, fill=fundo, outline=contorno or fundo, width=2)
    c.create_text(tam / 2, tam / 2, text=glifo, fill=cor, font=(FONTE_SIMBOLOS, fonte, "bold"))
    return c


def _icone_pet(pai, fundo, tam=24, cor=BRANCO):
    """Cara de cachorro de frente, só contorno, no estilo de traço dos outros ícones do menu.

    Desenhada com primitivas do Canvas (sem imagem); o fundo acompanha o item do menu via
    ``configure(bg=...)``, porque nenhuma forma é preenchida com a cor de fundo.
    """
    c = tk.Canvas(pai, width=tam, height=tam, bg=fundo, highlightthickness=0, cursor="hand2")
    k = tam / 24

    def p(*coords):
        return [v * k for v in coords]

    traco = max(1.5, 2 * k)
    # Cabeça: arredondada, mais larga embaixo (bochechas).
    c.create_polygon(p(8, 4.5, 16, 4.5, 18.5, 9, 20, 15, 17.5, 20.5, 12, 21.5,
                       6.5, 20.5, 4, 15, 5.5, 9),
                     smooth=True, fill="", outline=cor, width=traco, joinstyle="round")
    # Orelhas caídas, saindo do topo e descendo até a metade da cabeça.
    for lado in (1, -1):
        x = (lambda v: v) if lado == 1 else (lambda v: 24 - v)
        c.create_polygon(p(x(8.5), 4, x(4), 3.5, x(1.5), 8, x(2), 12.5, x(4), 13, x(6), 8),
                         smooth=True, fill="", outline=cor, width=traco, joinstyle="round")
    # Olhos.
    for cx in (9.5, 14.5):
        c.create_oval(p(cx - 1.3, 10.2, cx + 1.3, 12.8), fill=cor, outline=cor)
    # Focinho: triângulo arredondado preenchido.
    c.create_polygon(p(10, 14.5, 14, 14.5, 12, 17), smooth=True, fill=cor, outline=cor,
                     width=traco, joinstyle="round")
    # Boca em "w".
    c.create_line(p(9.5, 17.8, 10.8, 19, 12, 17.6, 13.2, 19, 14.5, 17.8),
                  smooth=True, fill=cor, width=max(1.2, 1.5 * k), capstyle="round")
    return c


def _ajustar_quebra(rotulo, referencia, margem=0):
    """Faz o texto do rótulo quebrar de acordo com a largura atual do contêiner."""
    referencia.bind("<Configure>",
                    lambda e: rotulo.configure(wraplength=max(120, e.width - margem)), add="+")


def _aplicar_estilos(raiz):
    estilo = ttk.Style(raiz)
    estilo.theme_use("clam")
    raiz.configure(bg=FUNDO)
    raiz.option_add("*TCombobox*Listbox.font", (FONTE, 10))
    estilo.configure("Raiz.TFrame", background=FUNDO)

    def botao(nome, fundo, texto, borda, ativo, texto_desab="#9A9296", borda_desab=BORDA,
              fundo_desab=BRANCO):
        estilo.configure(nome, background=fundo, foreground=texto, bordercolor=borda,
                         lightcolor=fundo, darkcolor=fundo, focuscolor=fundo, focusthickness=0,
                         padding=(14, 9), font=(FONTE, 10, "bold"), relief="flat")
        estilo.map(nome, background=[("disabled", fundo_desab), ("active", ativo)],
                   foreground=[("disabled", texto_desab)],
                   bordercolor=[("disabled", borda_desab)],
                   lightcolor=[("disabled", fundo_desab), ("active", ativo)],
                   darkcolor=[("disabled", fundo_desab), ("active", ativo)])

    botao("Primario.TButton", VINHO, BRANCO, VINHO, VINHO_ESCURO,
          texto_desab=BRANCO, borda_desab="#C9A0A6", fundo_desab="#C9A0A6")
    botao("Contorno.TButton", BRANCO, VINHO, VINHO, "#FBEFF1")
    botao("Suave.TButton", BEGE, TEXTO, BEGE_BORDA, "#E8E2DB")

    estilo.configure("TCombobox", fieldbackground=BRANCO, background=BRANCO, bordercolor=BORDA,
                     lightcolor=BRANCO, darkcolor=BRANCO, arrowcolor=VINHO, padding=7,
                     foreground=TEXTO)
    estilo.map("TCombobox",
               fieldbackground=[("disabled", "#EFEDEE"), ("readonly", BRANCO)],
               foreground=[("disabled", CINZA)],
               bordercolor=[("focus", VINHO)])

    estilo.configure("Treeview", background=BRANCO, fieldbackground=BRANCO, foreground=TEXTO,
                     rowheight=28, borderwidth=0, font=(FONTE, 10))
    estilo.map("Treeview", background=[("selected", ROSA)], foreground=[("selected", TEXTO)])
    estilo.configure("Treeview.Heading", background="#F3F1F2", foreground=TEXTO, relief="flat",
                     font=(FONTE, 10), padding=(8, 6), borderwidth=0)
    estilo.map("Treeview.Heading", background=[("active", "#EAE6E8")])


# -------------------------------------------------------------- componentes
class Abas(tk.Frame):
    """Barra de abas plana (texto + traço vinho na aba ativa) com um quadro por aba."""

    def __init__(self, pai):
        super().__init__(pai, bg=BRANCO)
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)
        self._barra = tk.Frame(self, bg=BRANCO)
        self._barra.grid(row=0, column=0, sticky="w")
        tk.Frame(self, bg=BORDA, height=1).grid(row=1, column=0, sticky="ew")
        self._corpo = tk.Frame(self, bg=BRANCO)
        self._corpo.grid(row=2, column=0, sticky="nsew", pady=(12, 0))
        self._corpo.rowconfigure(0, weight=1)
        self._corpo.columnconfigure(0, weight=1)
        self._itens = []
        self._atual = None

    @property
    def quantidade(self):
        return len(self._itens)

    def novo_quadro(self, titulo):
        quadro = tk.Frame(self._corpo, bg=BRANCO)
        quadro.grid(row=0, column=0, sticky="nsew")
        quadro.grid_remove()
        indice = len(self._itens)
        celula = tk.Frame(self._barra, bg=BRANCO, cursor="hand2")
        celula.grid(row=0, column=indice, padx=(0, 26))
        rotulo = tk.Label(celula, text=titulo, bg=BRANCO, fg=TEXTO, font=(FONTE, 10),
                          cursor="hand2")
        rotulo.pack(pady=(4, 0))
        traco = tk.Frame(celula, bg=BRANCO, height=3)
        traco.pack(fill="x", pady=(8, 0))
        for w in (celula, rotulo, traco):
            w.bind("<Button-1>", lambda _e, i=indice: self.select(i))
        self._itens.append((rotulo, traco, quadro))
        if self._atual is None:
            self.select(0)
        return quadro

    def titulo(self, indice, texto):
        self._itens[indice][0].configure(text=texto)

    def select(self, indice):
        if self._atual is not None:
            rotulo, traco, quadro = self._itens[self._atual]
            quadro.grid_remove()
            rotulo.configure(fg=TEXTO, font=(FONTE, 10))
            traco.configure(bg=BRANCO)
        rotulo, traco, quadro = self._itens[indice]
        quadro.grid()
        rotulo.configure(fg=VINHO, font=(FONTE, 10, "bold"))
        traco.configure(bg=VINHO)
        self._atual = indice


class AreaRolavel(tk.Frame):
    """Contêiner com rolagem vertical para a janela caber em telas menores."""

    def __init__(self, pai, fundo):
        super().__init__(pai, bg=fundo)
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)
        self.canvas = tk.Canvas(self, bg=fundo, highlightthickness=0, yscrollincrement=24)
        barra = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=barra.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        barra.grid(row=0, column=1, sticky="ns")
        self.conteudo = tk.Frame(self.canvas, bg=fundo)
        self._janela = self.canvas.create_window((0, 0), window=self.conteudo, anchor="nw")
        self.conteudo.bind(
            "<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind(
            "<Configure>", lambda e: self.canvas.itemconfigure(self._janela, width=e.width))
        self.bind_all("<MouseWheel>", self._roda, add="+")

    def _roda(self, evento):
        alvo = evento.widget
        if isinstance(alvo, (ttk.Treeview, tk.Text, tk.Listbox)):
            return  # esses widgets rolam sozinhos
        if not str(alvo).startswith(str(self)):
            return
        if self.canvas.yview() != (0.0, 1.0):
            self.canvas.yview_scroll(-1 if evento.delta > 0 else 1, "units")


class App(ttk.Frame):
    def __init__(self, raiz):
        _aplicar_estilos(raiz)
        super().__init__(raiz, style="Raiz.TFrame")
        self.raiz = raiz
        self.grid(sticky="nsew")
        raiz.columnconfigure(0, weight=1)
        raiz.rowconfigure(0, weight=1)
        self.columnconfigure(1, weight=1)
        self.rowconfigure(0, weight=1)

        self.var_relatorio = tk.StringVar()
        self.var_origem = tk.StringVar()
        self.var_reclamacoes = tk.StringVar()
        self.var_telefonia = tk.StringVar()
        self.var_nps = tk.StringVar()
        self.var_saida = tk.StringVar()
        self.var_cliente = tk.StringVar()
        self.var_grupo = tk.StringVar()
        self.var_resumido_base = tk.StringVar()
        self.var_resumido_modelo = tk.StringVar()
        self.var_validacao_resumido = tk.StringVar(value="Arquivos ainda não validados.")
        self.var_pet_base = tk.StringVar()
        self.var_pet_saida = tk.StringVar()
        self.var_pet_modelo = tk.StringVar()
        self.var_pet_acionamentos = tk.StringVar()
        self.var_pet_reclamacoes = tk.StringVar()
        self.var_pet_telefonia = tk.StringVar()
        self.var_pet_cliente = tk.StringVar()
        self.var_pet_grupo = tk.StringVar()
        self.var_pet_mes = tk.StringVar()
        self.var_pet_status = tk.StringVar(value="Selecione os arquivos mensais para validar.")
        self._pet_validado = False
        self._pet_info = None
        self._pet_snapshot = None
        self._pet_snapshot_entradas = None
        self._pet_validacao_mensal = None
        self._pet_plano = None
        self._pet_resultado_mensal = None
        self._pet_tree = None
        self._pet_catalogo = None
        self._pet_clientes_por_rotulo = {}
        self._pet_grupos_por_rotulo = {}
        self._pet_rotulos_clientes = []
        self._resumido_validado = False
        self._resumido_snapshot = None
        self._resumido_info = None
        self._resumido_clientes = {}
        self._resumido_vars = {}
        self._resumido_lista = None
        self._resumido_canvas = None
        self._resultado_pronto = False
        self._ocupado = False
        self._catalogo = None
        self._clientes_por_rotulo = {}   # texto exibido -> filtro.InfoCliente
        self._grupos_por_rotulo = {}     # texto exibido -> nome do grupo
        self._todos_rotulos_cliente = []
        self._ultimo_resultado = None
        self._validacao_pronta = None
        self._selecao_simulada = None
        self._abas_com_contagem = []     # (índice da aba, título-base, treeview)
        self._metricas = {}
        self._conectar_observadores()

        self._montar_lateral()
        self._conteudo = tk.Frame(self, bg=FUNDO)
        self._conteudo.grid(row=0, column=1, sticky="nsew")
        self._conteudo.columnconfigure(0, weight=1)
        self._conteudo.rowconfigure(0, weight=1)
        self.tab_mensal = tk.Frame(self._conteudo, bg=FUNDO)
        self.tab_mensal.grid(row=0, column=0, sticky="nsew")
        area = AreaRolavel(self.tab_mensal, FUNDO)
        area.pack(fill="both", expand=True)
        pagina = tk.Frame(area.conteudo, bg=FUNDO)
        pagina.pack(fill="both", expand=True, padx=28, pady=(22, 24))
        pagina.columnconfigure(0, weight=7, uniform="col")
        pagina.columnconfigure(1, weight=6, uniform="col")

        self._montar_cabecalho(pagina)

        # 1. Arquivos de entrada
        cartao, corpo = self._cartao(pagina, "1", "Arquivos de entrada",
                                     "Selecione os arquivos que serão utilizados no processamento.")
        cartao.grid(row=1, column=0, sticky="nsew", pady=(18, 0), padx=(0, 9))
        corpo.columnconfigure(0, weight=1)
        self._linha_arquivo(corpo, 0, "Planilha de destino", "Relatório que será atualizado",
                            self.var_relatorio, self._escolher_relatorio)
        self._linha_arquivo(corpo, 1, "Planilha de origem", "ACIONAMENTOS (dados brutos)",
                            self.var_origem, self._escolher_origem)
        self._linha_arquivo(corpo, 2, "Base de Reclamações", "Opcional — origem da Base Reclamações",
                            self.var_reclamacoes, self._escolher_reclamacoes)
        self._linha_arquivo(corpo, 3, "Base de Telefonia", "Opcional — selecione se disponível para o cliente",
                            self.var_telefonia, self._escolher_telefonia)
        self._linha_arquivo(corpo, 4, "Base de NPS/CSAT", "Opcional — origem mensal de pesquisas",
                            self.var_nps, self._escolher_nps)
        self._linha_arquivo(corpo, 5, "Salvar resultado como", "Nome do arquivo de saída (.xlsx)",
                            self.var_saida, self._escolher_saida)

        # 2. Configuração do relatório
        cartao, corpo = self._cartao(pagina, "2", "Configuração do relatório",
                                     "Selecione o cliente e os contratos que serão processados.")
        cartao.grid(row=1, column=1, sticky="nsew", pady=(18, 0), padx=(9, 0))
        self._montar_selecao_cliente(corpo)

        # 3. Processamento
        cartao, corpo = self._cartao(pagina, "3", "Processamento",
                                     "Execute as etapas na ordem indicada para gerar o relatório.")
        cartao.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(18, 0))
        self._montar_botoes(corpo)

        # Resultado
        cartao, corpo = self._cartao(pagina, None, "Resultado do processamento", None)
        cartao.grid(row=3, column=0, columnspan=2, sticky="nsew", pady=(18, 0))
        pagina.rowconfigure(3, weight=1)
        self._montar_metricas(corpo)
        self.abas = Abas(corpo)
        self.abas.pack(fill="both", expand=True, pady=(18, 0))
        self._aba_resumo()
        self.tree_atend = self._aba_tabela(f"Detalhes {m.ABA_ATENDIMENTOS}",
                                           ["Origem"] + m.COLUNAS_ATENDIMENTOS)
        self.tree_online = self._aba_tabela(f"Detalhes {m.ABA_ONLINE}",
                                            ["Origem"] + m.COLUNAS_ONLINE)
        self.tree_agendamento = self._aba_tabela(f"Detalhes {m.ABA_AGENDAMENTO}",
                                                 ["Origem"] + m.COLUNAS_AGENDAMENTO)
        self.tree_contatos_ativos = self._aba_tabela(
            m.ABA_CONTATOS_ATIVOS, ["Origem"] + m.COLUNAS_CONTATOS_ATIVOS)
        self.tree_pend = self._aba_tabela("Pendências", ["Aba de origem", "Linha", "Motivo"])

        self._configurar_grupos(None)
        self._limpar_tabelas()

        self.tab_resumido = tk.Frame(self._conteudo, bg=FUNDO)
        self._montar_pagina_resumido(self.tab_resumido)
        self.tab_resumido.grid(row=0, column=0, sticky="nsew")
        self.tab_resumido.grid_remove()
        self.tab_pet = tk.Frame(self._conteudo, bg=FUNDO)
        self._montar_pagina_pet(self.tab_pet)
        self.tab_pet.grid(row=0, column=0, sticky="nsew")
        self.tab_pet.grid_remove()
        self._navegar("Relatório Mensal")

    # ------------------------------------------------------------ construção
    def _montar_lateral(self):
        lateral = tk.Frame(self, bg=LATERAL, width=240)
        lateral.grid(row=0, column=0, sticky="ns")
        lateral.pack_propagate(False)

        logo = tk.Frame(lateral, bg=LATERAL)
        logo.pack(fill="x", padx=20, pady=(22, 26))
        try:
            self._logo_lateral = carregar_imagem_ajustada(_recurso("RMS-logo.png"), 48)
            tk.Label(logo, image=self._logo_lateral, bg=LATERAL).pack(side="left")
        except tk.TclError:
            # Fallback para executar a aplicação sem os arquivos de recursos.
            c = tk.Canvas(logo, width=44, height=44, bg=LATERAL, highlightthickness=0)
            for i, alto in enumerate((14, 22, 30, 38)):
                c.create_rectangle(4 + i * 10, 40 - alto, 10 + i * 10, 40,
                                   fill=BRANCO, outline=BRANCO)
            c.create_line(2, 41, 44, 41, fill=BRANCO, width=2)
            c.pack(side="left")
        tk.Label(logo, text="Automação\nde Relatórios", bg=LATERAL, fg=BRANCO, justify="left",
                 font=(FONTE, 12, "bold")).pack(side="left", padx=(10, 0))

        self._nav_widgets = {}
        itens_menu = (
            ("▤", "Relatório Mensal"),
            ("▦", "Relatório Resumido"),
            (None, "Assistência Pet"),
            ("◷", "Histórico"),
            ("⚙", "Configurações"),
            ("?", "Ajuda"),
        )
        for icone, nome in itens_menu:
            fundo = LATERAL
            item = tk.Frame(lateral, bg=fundo, cursor="hand2")
            item.pack(fill="x", padx=14, pady=3)
            if icone is None:
                # Desenho de linha em Canvas: o emoji saía colorido e destoava dos glifos.
                icone_lbl = _icone_pet(item, fundo)
            else:
                icone_lbl = tk.Label(item, text=icone, bg=fundo, fg=BRANCO,
                                     width=2, cursor="hand2", font=(FONTE_SIMBOLOS, 14))
            icone_lbl.pack(side="left", padx=(12, 6), pady=10)
            nome_lbl = tk.Label(item, text=nome, bg=fundo, fg=BRANCO, cursor="hand2",
                                font=(FONTE, 10 if "Relatório" in nome else 11))
            nome_lbl.pack(side="left")
            self._nav_widgets[nome] = (item, icone_lbl, nome_lbl)
            for w in (item, *item.winfo_children()):
                w.bind("<Button-1>", lambda _e, n=nome: self._navegar(n))

        tk.Label(lateral, text=f"Automação de Planilhas\n{VERSAO}", bg=LATERAL, fg="#F0D9DC",
                 justify="left", font=(FONTE, 9)).pack(side="bottom", anchor="w", padx=22,
                                                        pady=(0, 20))

    def _navegar(self, nome):
        if nome == "Ajuda":
            messagebox.showinfo(TITULO, TEXTO_AJUDA)
            return
        if nome in {"Início", "Relatório Mensal"}:
            self.tab_resumido.grid_remove()
            self.tab_pet.grid_remove()
            self.tab_mensal.grid()
            nome_ativo = "Relatório Mensal"
        elif nome == "Relatório Resumido":
            self.tab_mensal.grid_remove()
            self.tab_pet.grid_remove()
            self.tab_resumido.grid()
            nome_ativo = nome
        elif nome == "Assistência Pet":
            self.tab_mensal.grid_remove()
            self.tab_resumido.grid_remove()
            self.tab_pet.grid()
            nome_ativo = nome
        else:
            messagebox.showinfo(TITULO, f"A área “{nome}” ainda não está disponível nesta versão.")
            return
        for rotulo, widgets in self._nav_widgets.items():
            fundo = LATERAL_ATIVO if rotulo == nome_ativo else LATERAL
            for widget in widgets:
                widget.configure(bg=fundo)

    def _montar_cabecalho(self, pagina):
        cab = tk.Frame(pagina, bg=FUNDO)
        cab.grid(row=0, column=0, columnspan=2, sticky="ew")
        try:
            self._logo_cabecalho = carregar_imagem_ajustada(_recurso("RMS-logo.png"), 64)
            tk.Label(cab, image=self._logo_cabecalho, bg=FUNDO).pack(side="left")
        except tk.TclError:
            c = tk.Canvas(cab, width=58, height=58, bg=FUNDO, highlightthickness=0)
            _retangulo_arredondado(c, 1, 1, 57, 57, 12, fill=ROSA, outline=ROSA)
            _desenhar_documento(c, 16, 12, VINHO, ROSA, w=26, h=34)
            c.pack(side="left")
        textos = tk.Frame(cab, bg=FUNDO)
        textos.pack(side="left", padx=(16, 0))
        tk.Label(textos, text="Automação de Relatórios", bg=FUNDO, fg=TEXTO,
                 font=(FONTE, 20, "bold")).pack(anchor="w")
        tk.Label(textos, text="Processamento e atualização de planilhas de forma rápida e segura",
                 bg=FUNDO, fg=CINZA, font=(FONTE, 11)).pack(anchor="w")

    def _montar_pagina_resumido(self, pai):
        area = AreaRolavel(pai, FUNDO)
        area.pack(fill="both", expand=True)
        pagina = tk.Frame(area.conteudo, bg=FUNDO)
        pagina.pack(fill="both", expand=True, padx=28, pady=(22, 24))
        pagina.columnconfigure(0, weight=1)
        tk.Label(pagina, text="Relatório Resumido", bg=FUNDO, fg=TEXTO,
                 font=(FONTE, 20, "bold")).grid(row=0, column=0, sticky="w")
        tk.Label(pagina, text=("Escolha vários clientes. A seleção de um cliente inclui todos os seus "
                              "contratos; aliases distintos não são unidos por semelhança. A saída é mensal: "
                              "mantém os cabeçalhos e não leva dados de outros meses."),
                 bg=FUNDO, fg=CINZA, font=(FONTE, 10), wraplength=850, justify="left"
                 ).grid(row=1, column=0, sticky="w", pady=(4, 14))

        card, corpo = self._cartao(
            pagina, "1", "Arquivos de entrada",
            "A base consolidada e o modelo determinam os campos. Na saída, linhas antigas serão removidas; "
            "somente a competência atual será gravada abaixo dos cabeçalhos.")
        card.grid(row=2, column=0, sticky="ew")
        corpo.columnconfigure(0, weight=1)
        self._linha_arquivo(corpo, 0, "Base consolidada", "Origem dos dados do relatório resumido",
                            self.var_resumido_base, self._escolher_resumido_base)
        self._linha_arquivo(corpo, 1, "Modelo de saída", "Arquivo XLSX canônico do relatório resumido",
                            self.var_resumido_modelo, self._escolher_resumido_modelo)
        acoes_arquivos = tk.Frame(corpo, bg=BRANCO)
        acoes_arquivos.grid(row=2, column=0, sticky="w", pady=(4, 0))
        self.btn_carregar_clientes_resumido = ttk.Button(
            acoes_arquivos, text="Carregar clientes", style="Contorno.TButton",
            command=self._carregar_clientes_resumido)
        self.btn_carregar_clientes_resumido.pack(side="left", padx=(0, 8))
        self.btn_validar_resumido = ttk.Button(
            acoes_arquivos, text="Validar arquivos", style="Primario.TButton",
            command=self._validar_arquivos_resumido)
        self.btn_validar_resumido.pack(side="left")
        self.lbl_validacao_resumido = tk.Label(
            corpo, textvariable=self.var_validacao_resumido, bg=BRANCO, fg=CINZA,
            font=(FONTE, 9), anchor="w")
        self.lbl_validacao_resumido.grid(row=3, column=0, sticky="ew", pady=(5, 0))

        card, corpo = self._cartao(
            pagina, "2", "Clientes incluídos",
            "Use as caixas de seleção; selecionar um cliente preserva todos os contratos/plano dele.")
        card.grid(row=3, column=0, sticky="ew", pady=(16, 0))
        barra = tk.Frame(corpo, bg=BRANCO)
        barra.pack(fill="x", pady=(0, 8))
        self.var_contagem_resumido = tk.StringVar(value="Carregue uma base para listar os clientes.")
        tk.Label(barra, textvariable=self.var_contagem_resumido, bg=BRANCO, fg=CINZA,
                 font=(FONTE, 10)).pack(side="left")
        ttk.Button(barra, text="Selecionar todos", style="Suave.TButton",
                   command=self._selecionar_todos_resumido).pack(side="right", padx=(8, 0))
        ttk.Button(barra, text="Limpar", style="Suave.TButton",
                   command=self._limpar_selecao_resumido).pack(side="right")

        lista = tk.Frame(corpo, bg=BRANCO, highlightthickness=1, highlightbackground=BORDA)
        lista.pack(fill="both", expand=True)
        canvas = tk.Canvas(lista, bg=BRANCO, height=280, highlightthickness=0,
                           yscrollincrement=24)
        barra_scroll = ttk.Scrollbar(lista, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=barra_scroll.set)
        barra_scroll.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        self._resumido_canvas = canvas
        self._resumido_lista = tk.Frame(canvas, bg=BRANCO)
        self._conectar_scroll_resumido(canvas)
        self._conectar_scroll_resumido(barra_scroll)
        self._conectar_scroll_resumido(self._resumido_lista)
        janela = canvas.create_window((0, 0), window=self._resumido_lista, anchor="nw")
        self._resumido_lista.bind(
            "<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(janela, width=e.width))

        self.btn_gerar_resumido = ttk.Button(
            corpo, text="Gerar relatório", state="disabled",
            command=self._gerar_relatorio_resumido)
        self.btn_gerar_resumido.pack(anchor="e", pady=(12, 0))
        tk.Label(pagina,
                 text=("A saída mantém somente os cabeçalhos do modelo e os dados da competência atual. "
                       "É necessário validar os arquivos e marcar ao menos um cliente; seleção vazia "
                       "não gera relatório."),
                 bg=FUNDO, fg=CINZA, font=(FONTE, 9), wraplength=850, justify="left"
                 ).grid(row=4, column=0, sticky="w", pady=(10, 0))

    def _montar_pagina_pet(self, pai):
        area = AreaRolavel(pai, FUNDO)
        area.pack(fill="both", expand=True)
        pagina = tk.Frame(area.conteudo, bg=FUNDO)
        pagina.pack(fill="both", expand=True, padx=28, pady=(22, 24))
        pagina.columnconfigure(0, weight=1)
        tk.Label(pagina, text="Relatório Mensal | Assistência Pet",
                 bg=FUNDO, fg=TEXTO, font=(FONTE, 20, "bold")).grid(
                     row=0, column=0, sticky="w")
        tk.Label(
            pagina,
            text=("Processa ACIONAMENTOS, Reclamações e Telefonia opcional no fluxo mensal RMS, "
                  "além dos reembolsos Pet. Esta tela não lê a base de NPS/CSAT: preencha-o manualmente. "
                  "A competência Pet é definida por Dt Pagto."),
            bg=FUNDO, fg=CINZA, font=(FONTE, 10), wraplength=980, justify="left",
        ).grid(row=1, column=0, sticky="w", pady=(4, 14))

        card, corpo = self._cartao(
            pagina, "1", "Arquivos de entrada",
            "ACIONAMENTOS é obrigatório; Telefonia e Reclamações são opcionais. "
            "Selecione também o relatório de qualidade e a exportação Análises Sinistros.")
        card.grid(row=2, column=0, sticky="ew")
        corpo.columnconfigure(0, weight=1)
        self._linha_arquivo(corpo, 0, "Relatório de qualidade", "Modelo mensal do cliente (.xlsb/.xlsx)",
                            self.var_pet_modelo, self._escolher_pet_modelo)
        self._linha_arquivo(corpo, 1, "ACIONAMENTOS", "Base principal obrigatória (.xlsx/.xlsm/.xlsb)",
                            self.var_pet_acionamentos, self._escolher_pet_acionamentos)
        self._linha_arquivo(corpo, 2, "Telefonia", "Opcional — indicadores telefônicos mensais",
                            self.var_pet_telefonia, self._escolher_pet_telefonia)
        self._linha_arquivo(corpo, 3, "Reclamações", "Opcional — base para a aba Base Reclamações",
                            self.var_pet_reclamacoes, self._escolher_pet_reclamacoes)
        self._linha_arquivo(corpo, 4, "Análises Sinistros — Assistência Pet",
                            "Base mensal de reembolsos (.xlsx/.xlsm)",
                            self.var_pet_base, self._escolher_pet_base)
        self._linha_arquivo(corpo, 5, "Salvar resultado como",
                            "Destino da cópia mensal final (.xlsx)",
                            self.var_pet_saida, self._escolher_pet_saida)

        card, corpo = self._cartao(
            pagina, "2", "Cliente e competência",
            "Carregue os clientes da base ACIONAMENTOS e selecione explicitamente o cliente e o grupo, se solicitado.")
        card.grid(row=3, column=0, sticky="ew", pady=(14, 0))
        corpo.columnconfigure(0, weight=1)
        linha_cliente = tk.Frame(corpo, bg=BRANCO)
        linha_cliente.grid(row=0, column=0, sticky="ew")
        linha_cliente.columnconfigure(1, weight=1)
        tk.Label(linha_cliente, text="Cliente", bg=BRANCO, fg=TEXTO,
                 font=(FONTE, 10, "bold")).grid(row=0, column=0, sticky="w", padx=(0, 8))
        self.cb_pet_cliente = ttk.Combobox(
            linha_cliente, textvariable=self.var_pet_cliente, font=(FONTE, 10))
        self.cb_pet_cliente.grid(row=0, column=1, sticky="ew")
        self.cb_pet_cliente.bind("<KeyRelease>", self._filtrar_clientes_pet)
        self.cb_pet_cliente.bind("<<ComboboxSelected>>", self._cliente_pet_escolhido)
        self.btn_pet_carregar = ttk.Button(
            linha_cliente, text="Carregar clientes", style="Contorno.TButton",
            command=self._carregar_clientes_pet)
        self.btn_pet_carregar.grid(row=0, column=2, padx=(10, 0))
        self.cb_pet_grupo = ttk.Combobox(
            corpo, textvariable=self.var_pet_grupo, state="disabled", font=(FONTE, 10))
        self.cb_pet_grupo.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        self.cb_pet_grupo.bind("<<ComboboxSelected>>", self._pet_selecao_alterada)
        self.lbl_pet_cliente_info = tk.Label(
            corpo, text="Carregue clientes para selecionar o cliente do relatório.",
            bg=BRANCO, fg=CINZA, font=(FONTE, 9), anchor="w", justify="left", wraplength=980)
        self.lbl_pet_cliente_info.grid(row=2, column=0, sticky="ew", pady=(7, 0))
        linha_competencia = tk.Frame(corpo, bg=BRANCO)
        linha_competencia.grid(row=3, column=0, sticky="w", pady=(10, 0))
        tk.Label(linha_competencia, text="Competência de pagamento Pet",
                 bg=BRANCO, fg=TEXTO, font=(FONTE, 10, "bold")).pack(side="left", padx=(0, 8))
        self.cbo_pet_mes = ttk.Combobox(
            linha_competencia, textvariable=self.var_pet_mes, state="readonly", width=12, values=())
        self.cbo_pet_mes.pack(side="left")

        card, corpo = self._cartao(
            pagina, "3", "Processamento",
            "Valide os arquivos, simule para revisar os totais e gere uma única nova cópia XLSX.")
        card.grid(row=4, column=0, sticky="ew", pady=(14, 0))
        acoes = tk.Frame(corpo, bg=BRANCO)
        acoes.pack(fill="x")
        self.btn_pet_validar = ttk.Button(
            acoes, text="Validar arquivos", style="Contorno.TButton", command=self._validar_pet)
        self.btn_pet_validar.pack(side="left")
        self.btn_pet_simular = ttk.Button(
            acoes, text="Simular processamento", style="Suave.TButton",
            command=self._simular_pet, state="disabled")
        self.btn_pet_simular.pack(side="left", padx=(10, 0))
        self.btn_pet_gerar = ttk.Button(
            acoes, text="Gravar nova cópia XLSX", style="Primario.TButton",
            command=self._gerar_pet, state="disabled")
        self.btn_pet_gerar.pack(side="right")
        self.lbl_pet_status = tk.Label(
            corpo, textvariable=self.var_pet_status, bg=BRANCO, fg=CINZA,
            font=(FONTE, 9), anchor="w", justify="left", wraplength=980)
        self.lbl_pet_status.pack(fill="x", pady=(10, 0))
        tk.Label(
            corpo,
            text=("REVISÃO OBRIGATÓRIA: os registros de Reembolsos Pet recebem Programa = PET + nome do cliente selecionado. "
                  "O agente deve conferir e corrigir o plano no sistema antes de finalizar."),
            bg=AMARELO_CLARO, fg=VINHO_ESCURO, font=(FONTE, 10, "bold"),
            wraplength=980, justify="left", padx=12, pady=10,
        ).pack(fill="x", pady=(10, 0))

        card, corpo = self._cartao(
            pagina, "4", "Resultado do processamento",
            "Prévia agregada do processamento mensal e dos reembolsos Pet; sem nomes, CPFs ou números de sinistro.")
        card.grid(row=5, column=0, sticky="nsew", pady=(14, 0))
        pagina.rowconfigure(5, weight=1)
        self._pet_tree = ttk.Treeview(
            corpo, columns=("etapa", "indicador", "quantidade"), show="headings", height=10)
        for col, titulo, largura, ancora in (
                ("etapa", "Etapa", 190, "w"),
                ("indicador", "Indicador", 560, "w"),
                ("quantidade", "Quantidade", 130, "e")):
            self._pet_tree.heading(col, text=titulo, anchor=ancora)
            self._pet_tree.column(col, width=largura, minwidth=90, anchor=ancora)
        self._pet_tree.pack(fill="both", expand=True)
        self._pet_resultado_texto = tk.Text(
            corpo, wrap="word", height=8, state="disabled", relief="flat",
            bg="#FBFAFB", fg=TEXTO, font=(FONTE, 9), padx=10, pady=8,
            highlightthickness=1, highlightbackground=BORDA)
        self._pet_resultado_texto.pack(fill="both", expand=True, pady=(10, 0))
        tk.Label(
            pagina,
            text=("Se já houver registros na competência Pet escolhida, a gravação será bloqueada para evitar "
                  "duplicidade. O modelo e as bases originais não são alterados."),
            bg=FUNDO, fg=CINZA, font=(FONTE, 9), wraplength=980, justify="left",
        ).grid(row=6, column=0, sticky="w", pady=(10, 0))

    def _escolher_pet_base(self):
        caminho = filedialog.askopenfilename(
            title="Selecione a exportação mensal Análises Sinistros",
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm"), ("Todos os arquivos", "*.*")])
        if caminho:
            self.var_pet_base.set(caminho)

    def _escolher_pet_saida(self):
        competencia = self._pet_competencia()
        if competencia:
            ano, mes = competencia
        else:
            agora = datetime.now()
            ano, mes = agora.year, agora.month
        sugestao = f"Relatorio-Mensal-Assistencia-Pet-{mes:02d}-{ano}.xlsx"
        atual = self.var_pet_saida.get().strip()
        kwargs = {"initialdir": str(Path(atual).expanduser().parent),
                  "initialfile": Path(atual).name} if atual else {"initialfile": sugestao}
        caminho = filedialog.asksaveasfilename(
            title="Salvar resultado como", defaultextension=".xlsx", **kwargs,
            filetypes=[("Pasta de Trabalho do Excel", "*.xlsx")])
        if caminho:
            self.var_pet_saida.set(caminho)

    def _escolher_pet_modelo(self):
        caminho = filedialog.askopenfilename(
            title="Selecione o relatório de qualidade do cliente",
            filetypes=[("Relatórios Excel", "*.xlsb *.xlsx *.xlsm"), ("Todos os arquivos", "*.*")])
        if caminho:
            self.var_pet_modelo.set(caminho)

    def _escolher_pet_acionamentos(self):
        caminho = filedialog.askopenfilename(
            title="Selecione a base ACIONAMENTOS da competência",
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm *.xlsb"), ("Todos os arquivos", "*.*")])
        if caminho:
            self.var_pet_acionamentos.set(caminho)

    def _escolher_pet_telefonia(self):
        caminho = filedialog.askopenfilename(
            title="Selecione a base de Telefonia (opcional)",
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm *.xlsb"), ("Todos os arquivos", "*.*")])
        if caminho:
            self.var_pet_telefonia.set(caminho)

    def _escolher_pet_reclamacoes(self):
        caminho = filedialog.askopenfilename(
            title="Selecione a base de Reclamações (opcional)",
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm *.xlsb"), ("Todos os arquivos", "*.*")])
        if caminho:
            self.var_pet_reclamacoes.set(caminho)

    def _pet_arquivos_alterados(self, *_):
        self._pet_validado = False
        self._pet_info = None
        self._pet_snapshot = None
        self._pet_snapshot_entradas = None
        self._pet_validacao_mensal = None
        self._pet_plano = None
        self._pet_resultado_mensal = None
        self._limpar_resultado_pet()
        self.var_pet_status.set("Arquivos alterados; valide novamente.")
        if hasattr(self, "lbl_pet_status"):
            self.lbl_pet_status.configure(fg=CINZA)
        if hasattr(self, "btn_pet_simular"):
            self._atualizar_botoes_pet()

    def _pet_base_alterada(self, *_):
        self._pet_arquivos_alterados()
        self.var_pet_mes.set("")
        self.cbo_pet_mes.configure(values=())
        caminho = self.var_pet_base.get().strip()
        if not caminho:
            self.var_pet_status.set("Selecione a base Análises Sinistros para carregar as competências.")
            return
        try:
            esperado = str(Path(caminho).expanduser().resolve())
        except OSError:
            esperado = caminho
        self.var_pet_status.set("Lendo as competências de Dt Pagto da base Pet…")

        def tarefa():
            try:
                return True, competencias_lebes_pet(caminho)
            except Exception as exc:
                return False, str(exc)

        self._executar(
            tarefa, lambda resultado: self._pet_competencias_carregadas(esperado, resultado),
            "Lendo competências da base Pet…", ao_falhar=self._erro_pet)

    def _pet_competencias_carregadas(self, caminho_esperado, resultado):
        atual = self.var_pet_base.get().strip()
        try:
            atual = str(Path(atual).expanduser().resolve())
        except OSError:
            pass
        if caminho_esperado != atual:
            return
        sucesso, valor = resultado
        if not sucesso:
            self.var_pet_status.set("Não foi possível ler as competências da base Pet.")
            self.lbl_pet_status.configure(fg=VERMELHO)
            self._mostrar_detalhes_pet(f"Falha ao carregar as competências de Dt Pagto:\n\n{valor}")
            messagebox.showerror(
                TITULO, f"Assistência Pet — não foi possível carregar as competências:\n{valor}")
            return
        rotulos = [f"{mes:02d}/{ano}" for ano, mes in valor]
        self.cbo_pet_mes.configure(values=rotulos)
        if rotulos:
            self.var_pet_mes.set(rotulos[-1])
            self.var_pet_status.set(
                f"{len(rotulos)} competência(s) encontrada(s) em Dt Pagto. Valide os demais arquivos para continuar.")
            self.lbl_pet_status.configure(fg=AZUL)
        else:
            self.var_pet_status.set("Nenhuma competência válida foi encontrada na base Pet.")
            self.lbl_pet_status.configure(fg=VERMELHO)
        self._atualizar_botoes_pet()

    def _pet_origem_alterada(self, *_):
        self._pet_catalogo = None
        self._pet_clientes_por_rotulo = {}
        self._pet_grupos_por_rotulo = {}
        self._pet_rotulos_clientes = []
        self.var_pet_cliente.set("")
        self.var_pet_grupo.set("")
        if hasattr(self, "cb_pet_cliente"):
            self.cb_pet_cliente.configure(values=())
            self.cb_pet_grupo.configure(values=(), state="disabled")
        self._pet_arquivos_alterados()

    def _pet_selecao_alterada(self, *_):
        self._pet_plano = None
        self._pet_resultado_mensal = None
        self._limpar_resultado_pet()
        if self._pet_validado:
            self.var_pet_status.set("Cliente/grupo alterado; simule novamente.")
        if hasattr(self, "btn_pet_simular"):
            self._atualizar_botoes_pet()

    def _pet_competencia_alterada(self, *_):
        self._pet_plano = None
        self._pet_resultado_mensal = None
        self._limpar_resultado_pet()
        if self._pet_validado:
            self.var_pet_status.set("Competência selecionada; simule para revisar os totais.")
        if hasattr(self, "btn_pet_simular"):
            self._atualizar_botoes_pet()

    def _pet_caminhos(self):
        return (
            self.var_pet_modelo.get().strip(),
            self.var_pet_acionamentos.get().strip(),
            self.var_pet_telefonia.get().strip(),
            self.var_pet_reclamacoes.get().strip(),
            self.var_pet_base.get().strip(),
        )

    def _pet_assinatura_atual(self):
        return _snapshot_arquivos(self._pet_caminhos())

    def _pet_arquivos_inalterados(self):
        if self._pet_snapshot_entradas is None:
            return False
        return self._pet_assinatura_atual() == self._pet_snapshot_entradas

    def _limpar_resultado_pet(self):
        if self._pet_tree is not None:
            self._pet_tree.delete(*self._pet_tree.get_children())
        area = getattr(self, "_pet_resultado_texto", None)
        if area is not None:
            area.configure(state="normal")
            area.delete("1.0", "end")
            area.configure(state="disabled")

    def _mostrar_detalhes_pet(self, texto):
        area = getattr(self, "_pet_resultado_texto", None)
        if area is not None:
            area.configure(state="normal")
            area.delete("1.0", "end")
            area.insert("1.0", texto)
            area.configure(state="disabled")

    def _carregar_clientes_pet(self):
        origem = self.var_pet_acionamentos.get().strip()
        if not origem:
            messagebox.showwarning(TITULO, "Selecione primeiro o arquivo ACIONAMENTOS.")
            return
        self._executar(lambda: catalogar(origem), self._clientes_pet_carregados,
                       "Lendo clientes de ACIONAMENTOS…", ao_falhar=self._erro_pet)

    def _clientes_pet_carregados(self, catalogo):
        self._pet_catalogo = catalogo
        self._pet_clientes_por_rotulo = {
            f"{c.rotulo}  ({c.total_selecionavel} registros)": c
            for c in catalogo.ordenados()
        }
        self._pet_rotulos_clientes = list(self._pet_clientes_por_rotulo)
        self.cb_pet_cliente.configure(values=self._pet_rotulos_clientes)
        self.var_pet_cliente.set("")
        self._configurar_grupos_pet(None)
        texto = f"{len(catalogo.clientes)} clientes encontrados em {catalogo.total_registros} registros."
        for rotulo, quantidade in catalogo.sem_relatorio.items():
            texto += f" '{rotulo}' ({quantidade} registros) não gera relatório próprio e foi excluído."
        if catalogo.sem_cliente:
            texto += f" {catalogo.sem_cliente} linha(s) sem Cliente foram ignoradas."
        self.lbl_pet_cliente_info.configure(text=texto + " Selecione explicitamente o cliente.")

    def _filtrar_clientes_pet(self, evento):
        if getattr(evento, "keysym", "") in ("Up", "Down", "Return", "Tab", "Escape", "Left", "Right"):
            return
        digitado = normalizar(self.var_pet_cliente.get())
        valores = (self._pet_rotulos_clientes if not digitado else
                   [rotulo for rotulo in self._pet_rotulos_clientes
                    if digitado in normalizar(rotulo)])
        self.cb_pet_cliente.configure(values=valores)

    def _cliente_pet_escolhido(self, _evento=None):
        self._configurar_grupos_pet(self._pet_clientes_por_rotulo.get(self.var_pet_cliente.get()))

    def _configurar_grupos_pet(self, info):
        self._pet_grupos_por_rotulo = {}
        self.var_pet_grupo.set("")
        if info is None:
            self.cb_pet_grupo.configure(values=(), state="disabled")
            self.var_pet_grupo.set(PLACEHOLDER_GRUPO_VAZIO)
            self.lbl_pet_cliente_info.configure(text="Carregue clientes e escolha o cliente do relatório.")
            return
        if info.exige_grupo:
            for grupo in grupos_do_cliente(info.chave):
                rotulo = f"{grupo.nome}  ({info.grupos.get(grupo.nome, 0)} registros)"
                self._pet_grupos_por_rotulo[rotulo] = grupo.nome
            self.cb_pet_grupo.configure(values=list(self._pet_grupos_por_rotulo), state="readonly")
            self.var_pet_grupo.set(PLACEHOLDER_GRUPO)
            detalhe = (f" {info.sem_grupo} registro(s) sem grupo serão ignorados."
                       if info.sem_grupo else "")
            self.lbl_pet_cliente_info.configure(
                text=f"{info.rotulo}: relatórios separados por contrato. Escolha o grupo.{detalhe}")
        else:
            self.cb_pet_grupo.configure(values=("Todos os contratos",), state="disabled")
            self.var_pet_grupo.set("Todos os contratos")
            self.lbl_pet_cliente_info.configure(
                text=f"{info.rotulo}: relatório único com {len(info.contratos)} contrato(s) reunidos.")

    def _selecao_pet(self):
        info = self._pet_clientes_por_rotulo.get(self.var_pet_cliente.get())
        if info is None:
            return None
        grupo = ""
        if info.exige_grupo:
            grupo = self._pet_grupos_por_rotulo.get(self.var_pet_grupo.get(), "")
            if not grupo:
                return None
        return Selecao(info.chave, info.rotulo, grupo)

    def _pet_competencia(self):
        try:
            mes, ano = self.var_pet_mes.get().split("/")
            return int(ano), int(mes)
        except (ValueError, TypeError):
            return None

    def _atualizar_botoes_pet(self):
        ocupado = bool(self._ocupado)
        validado = bool(self._pet_validado and self._pet_arquivos_inalterados())
        competencia = self._pet_competencia()
        selecao = self._selecao_pet()
        existe = (self._pet_info or {}).get("destino", {}).get(
            "linhas_existentes_por_competencia", {}).get(competencia, 0) if competencia else 0
        if hasattr(self, "btn_pet_carregar"):
            self.btn_pet_carregar.configure(state="disabled" if ocupado else "normal")
        self.btn_pet_simular.configure(
            state="normal" if validado and competencia and selecao and not ocupado else "disabled")
        habilitado = (validado and selecao and self._pet_plano is not None
                      and self._pet_resultado_mensal is not None and not ocupado
                      and self._pet_plano.total > 0 and not existe)
        self.btn_pet_gerar.configure(state="normal" if habilitado else "disabled")

    def _validar_pet(self):
        caminhos = self._pet_caminhos()
        rotulos = ("Relatório de qualidade", "ACIONAMENTOS", "Telefonia", "Reclamações",
                   "Análises Sinistros — Assistência Pet")
        if not caminhos[0] or not caminhos[1] or not caminhos[4]:
            messagebox.showwarning(
                TITULO, "Selecione o relatório de qualidade, ACIONAMENTOS e a base Análises Sinistros Pet.")
            return
        extensoes = {".xlsx", ".xlsm", ".xlsb"}
        erros = []
        for rotulo, caminho in zip(rotulos, caminhos):
            if not caminho:
                continue
            arquivo = Path(caminho).expanduser()
            if not arquivo.is_file() or arquivo.suffix.lower() not in extensoes:
                erros.append(f"{rotulo}: selecione um arquivo Excel existente ({', '.join(sorted(extensoes))}).")
        if erros:
            messagebox.showerror(TITULO, self._texto_erros(erros))
            return
        snapshot = _snapshot_arquivos(caminhos)
        if snapshot is None:
            messagebox.showerror(TITULO, "Uma ou mais entradas não puderam ser lidas. Verifique os arquivos.")
            return
        self._pet_arquivos_alterados()
        self.var_pet_status.set("Validando o relatório mensal e as entradas da Assistência Pet…")

        def tarefa():
            try:
                mensal = validar(caminhos[0], caminhos[1], None, somente_leitura=True)
                for rotulo, caminho in (("Reclamações", caminhos[3]), ("Telefonia", caminhos[2])):
                    if caminho and (not Path(caminho).is_file()
                                    or Path(caminho).suffix.lower() not in extensoes):
                        mensal.erros.append(
                            f"{rotulo}: selecione um arquivo Excel existente (.xlsx, .xlsm ou .xlsb).")
                if mensal.erros:
                    return False, self._texto_erros(mensal.erros, mensal.avisos)
                pet = validar_arquivos_lebes_pet(caminhos[0], caminhos[4])
                if _snapshot_arquivos(caminhos) != snapshot:
                    return False, "Uma ou mais entradas foram modificadas durante a validação. Tente novamente."
                return True, (caminhos, mensal, pet, snapshot)
            except Exception as exc:
                return False, str(exc)

        self._executar(tarefa, self._validacao_pet_concluida,
                       "Validando o relatório mensal e as entradas Pet…", ao_falhar=self._erro_pet)

    def _validacao_pet_concluida(self, resultado):
        sucesso, valor = resultado
        if not sucesso:
            self._pet_validado = False
            self._pet_info = None
            self._pet_snapshot = None
            self.var_pet_status.set("Validação não aprovada.")
            self.lbl_pet_status.configure(fg=VERMELHO)
            self._mostrar_detalhes_pet(f"Validação da Assistência Pet não aprovada:\n\n{valor}")
            self._atualizar_botoes_pet()
            messagebox.showerror(TITULO, f"Assistência Pet — validação não aprovada:\n{valor}")
            return
        caminhos, mensal, info, snapshot = valor
        if (caminhos != self._pet_caminhos()
                or snapshot != _snapshot_arquivos(self._pet_caminhos())):
            self._pet_arquivos_alterados()
            return
        self._pet_info = info
        self._pet_snapshot = info["assinaturas"]
        self._pet_snapshot_entradas = snapshot
        self._pet_validacao_mensal = mensal
        self._pet_validado = True
        meses = [f"{mes:02d}/{ano}" for ano, mes in info["competencias"]]
        self.cbo_pet_mes.configure(values=meses)
        ano, mes = info["competencia_padrao"]
        self.var_pet_mes.set(f"{mes:02d}/{ano}")
        self._pet_plano = None
        self._pet_resultado_mensal = None
        self._limpar_resultado_pet()
        self.var_pet_status.set(
            f"Validação aprovada — relatório mensal e {info['quantidade_fonte_valida']:,} sinistro(s) Pet "
            f"com Dt Pagto; {len(meses)} competência(s) disponível(is).".replace(",", "."))
        self.lbl_pet_status.configure(fg=VERDE)
        self._atualizar_botoes_pet()
        avisos = list(mensal.avisos) + list(info["avisos"])
        if avisos:
            messagebox.showwarning(TITULO, "Validação aprovada com avisos:\n\n" + "\n".join(avisos))

    def _simular_pet(self):
        if not self._pet_validado or not self._pet_arquivos_inalterados():
            messagebox.showwarning(TITULO, "Valide novamente os arquivos antes de simular.")
            return
        selecao = self._selecao_pet()
        if selecao is None:
            messagebox.showwarning(
                TITULO, "Carregue os clientes e selecione explicitamente o cliente e o grupo, quando solicitado.")
            return
        competencia = self._pet_competencia()
        if not competencia:
            messagebox.showwarning(TITULO, "Escolha uma competência de pagamento.")
            return
        caminhos = self._pet_caminhos()
        snapshot = self._pet_snapshot_entradas
        modelo, acionamentos, telefonia, reclamacoes, base = caminhos
        info = self._pet_info
        validacao_mensal = self._pet_validacao_mensal
        self._pet_plano = None
        self._pet_resultado_mensal = None
        self._limpar_resultado_pet()
        self._atualizar_botoes_pet()
        self.var_pet_status.set("Simulando o processamento mensal e a competência Pet…")

        def tarefa():
            try:
                if _snapshot_arquivos(caminhos) != snapshot:
                    raise ValueError("Uma ou mais entradas mudaram desde a validação. Valide novamente.")
                mensal = self._simular_com_cache(
                    modelo, acionamentos, None, selecao, validacao_mensal,
                    (reclamacoes, telefonia, None))
                pet = simular_lebes_pet(
                    modelo, base, competencia, info_prevalidada=info,
                    cliente_nome=selecao.rotulo_cliente)
                if _snapshot_arquivos(caminhos) != snapshot:
                    raise ValueError("Uma ou mais entradas foram modificadas durante a simulação.")
                return True, (caminhos, selecao, competencia, snapshot, mensal, pet)
            except Exception as exc:
                return False, str(exc)

        self._executar(tarefa, self._simulacao_pet_concluida,
                       "Simulando o fluxo mensal com Assistência Pet…", ao_falhar=self._erro_pet)

    def _simulacao_pet_concluida(self, resultado):
        sucesso, valor = resultado
        if not sucesso:
            self.var_pet_status.set("Simulação não concluída.")
            self.lbl_pet_status.configure(fg=VERMELHO)
            self._mostrar_detalhes_pet(f"Simulação da Assistência Pet não concluída:\n\n{valor}")
            self._atualizar_botoes_pet()
            messagebox.showerror(TITULO, f"Assistência Pet — não foi possível simular:\n{valor}")
            return
        caminhos, selecao, competencia, snapshot, mensal, plano = valor
        if (caminhos != self._pet_caminhos()
                or snapshot != _snapshot_arquivos(self._pet_caminhos())
                or selecao != self._selecao_pet()
                or competencia != self._pet_competencia()):
            self._pet_plano = None
            self._pet_resultado_mensal = None
            self._limpar_resultado_pet()
            self.var_pet_status.set("A simulação foi descartada: arquivos, cliente ou competência mudaram.")
            self.lbl_pet_status.configure(fg=AMARELO)
            self._atualizar_botoes_pet()
            messagebox.showwarning(TITULO, "As entradas ou a seleção mudaram durante a simulação. Simule novamente.")
            return
        self._pet_resultado_mensal = mensal
        ano, mes = plano.competencia
        self._pet_plano = plano
        tree = self._pet_tree
        tree.delete(*tree.get_children())
        extras = getattr(mensal, "bases_adicionais", None) or {}
        linhas = [
            ("Relatório Mensal", "Atendimentos", len(mensal.atendimentos)),
            ("Relatório Mensal", "Consultas online", len(mensal.online)),
            ("Relatório Mensal", "Agendamentos", len(mensal.agendamentos)),
            ("Relatório Mensal", "Contatos ativos", len(mensal.contatos_ativos)),
            ("Reclamações", "Registros", len(extras.get("reclamacoes", ()))),
            ("Telefonia", "Indicadores/células atualizados", len(extras.get("updates_telefonia", ()))),
            ("Assistência Pet", "Registros a importar", plano.total),
        ]
        linhas.extend(("Assistência Pet", categoria, plano.contagens_categorias.get(categoria, 0))
                      for categoria in ("Consulta", "Consulta Especialista",
                                        "Procedimentos Ambulatoriais", "Exame", "Cirurgia", "Internação"))
        linhas.extend((
            ("Assistência Pet", "Ignorados sem identificador", plano.ignorados_sem_id),
            ("Assistência Pet", "Ignorados por Dt Pagto inválida", plano.ignorados_data_invalida),
            ("Assistência Pet", "Já existentes na competência", plano.existentes_na_competencia),
            ("Revisão", "Pendências RMS", len(mensal.pendencias)),
        ))
        for etapa, indicador, quantidade in linhas:
            tree.insert("", "end", values=(etapa, indicador, str(quantidade).replace(",", ".")))
        texto = formatar_resumo(mensal)
        texto += (f"\n\nAssistência Pet — competência {mes:02d}/{ano}: {plano.total:,} registro(s) a importar. "
                  f"Programa provisório = {_programa_pet(selecao.rotulo_cliente)}.\n"
                  f"Sinistros sem identificador: {plano.ignorados_sem_id}; "
                  f"com Dt Pagto inválida: {plano.ignorados_data_invalida}; "
                  f"já existentes: {plano.existentes_na_competencia}.".replace(",", "."))
        if extras:
            texto += (f"\n\nBases adicionais: {len(extras.get('reclamacoes', ())) } registro(s) detalhado(s) "
                      f"de Reclamações e {len(extras.get('updates_telefonia', ())) } atualização(ões) de Telefonia.")
        self._pet_resultado_texto.configure(state="normal")
        self._pet_resultado_texto.delete("1.0", "end")
        self._pet_resultado_texto.insert("1.0", texto)
        self._pet_resultado_texto.configure(state="disabled")
        status = (f"Simulação concluída — processamento mensal e {plano.total:,} registro(s) Pet "
                  f"para {mes:02d}/{ano}. Revise o resultado antes de gravar.".replace(",", "."))
        if plano.existentes_na_competencia:
            status += " Já há dados nessa competência Pet; a gravação está bloqueada para evitar duplicidades."
            self.lbl_pet_status.configure(fg=VERMELHO)
        else:
            self.lbl_pet_status.configure(fg=AMARELO)
        self.var_pet_status.set(status)
        self._atualizar_botoes_pet()

    def _gerar_pet(self):
        if (not self._pet_validado or self._pet_plano is None
                or self._pet_resultado_mensal is None
                or not self._pet_arquivos_inalterados()):
            messagebox.showwarning(TITULO, "Valide e simule novamente antes de gerar a cópia.")
            return
        if self._pet_plano.existentes_na_competencia:
            messagebox.showwarning(TITULO, "Há dados nessa competência; geração bloqueada para evitar duplicidades.")
            return
        selecao = self._selecao_pet()
        if selecao is None:
            messagebox.showwarning(TITULO, "Selecione explicitamente o cliente e o grupo, quando solicitado.")
            return
        competencia = self._pet_competencia()
        ano, mes = competencia
        caminho = self.var_pet_saida.get().strip()
        if caminho:
            caminho = str(Path(caminho).expanduser())
            if Path(caminho).suffix.lower() != ".xlsx":
                messagebox.showwarning(TITULO, "O resultado deve ser salvo com a extensão .xlsx.")
                return
        else:
            sugestao = f"Relatorio-Mensal-Assistencia-Pet-{mes:02d}-{ano}.xlsx"
            caminho = filedialog.asksaveasfilename(
                title="Salvar a nova cópia do relatório mensal com Assistência Pet",
                initialdir=str(Path(self.var_pet_modelo.get()).expanduser().parent),
                initialfile=sugestao, defaultextension=".xlsx",
                filetypes=[("Pasta de trabalho Excel", "*.xlsx")])
        if not caminho:
            return
        substituir = Path(caminho).exists()
        if substituir and not messagebox.askyesno(
                TITULO, "O arquivo de saída já existe. Deseja substituí-lo?"):
            return
        self.var_pet_saida.set(caminho)
        resumo = (
            f"Cliente: {selecao.descricao}\n\n"
            f"Relatório Mensal — Atendimentos: {len(self._pet_resultado_mensal.atendimentos)}; "
            f"Consultas online: {len(self._pet_resultado_mensal.online)}; "
            f"Agendamentos: {len(self._pet_resultado_mensal.agendamentos)}; "
            f"Contatos ativos: {len(self._pet_resultado_mensal.contatos_ativos)}.\n"
            f"Assistência Pet — {self._pet_plano.total} registro(s) em {mes:02d}/{ano}.\n"
            "NPS/CSAT não é lido nesta tela e permanecerá manual.\n\nConfirmar processamento e gravação em uma única cópia XLSX?"
        )
        if not messagebox.askyesno(TITULO, resumo, icon="question"):
            return
        caminhos = self._pet_caminhos()
        modelo, acionamentos, _telefonia, _reclamacoes, base = caminhos
        snapshot = self._pet_snapshot_entradas
        resultado_mensal = self._pet_resultado_mensal
        assinatura_base_pet = self._pet_snapshot[1]
        plano_simulado = self._pet_plano

        def tarefa():
            try:
                if _snapshot_arquivos(caminhos) != snapshot:
                    raise ValueError("Uma ou mais entradas mudaram desde a simulação. Simule novamente.")
                mensal_gravado, pet_gravado = gravar_relatorio_mensal_com_pet(
                    modelo, acionamentos, base, caminho, competencia,
                    selecao=selecao, resultado_previo=resultado_mensal,
                    sobrescrever=substituir,
                    assinatura_base_pet_esperada=assinatura_base_pet,
                    cliente_nome=selecao.rotulo_cliente,
                )
                if pet_gravado.total != plano_simulado.total:
                    raise ValueError("A quantidade Pet gravada divergiu da simulação; confira a saída antes de usar.")
                return True, (caminho, mensal_gravado, pet_gravado,
                              selecao.rotulo_cliente)
            except Exception as exc:
                return False, str(exc)

        self._executar(tarefa, self._geracao_pet_concluida,
                       "Gravando o processamento mensal e Pet em uma única cópia…",
                       ao_falhar=self._erro_pet)

    def _geracao_pet_concluida(self, resultado):
        sucesso, valor = resultado
        if not sucesso:
            self.var_pet_status.set("Geração não concluída.")
            self.lbl_pet_status.configure(fg=VERMELHO)
            self._mostrar_detalhes_pet(f"Gravação da Assistência Pet não concluída:\n\n{valor}")
            self._atualizar_botoes_pet()
            messagebox.showerror(TITULO, f"Assistência Pet — não foi possível gravar o relatório:\n{valor}")
            return
        caminho, mensal, plano, cliente_nome = valor
        aviso = (f"Programa foi gravado como PET {cliente_nome.upper()}. Revise e corrija o plano de cada registro "
                 "no sistema antes de finalizar.")
        if not any("B3" in item for item in plano.avisos):
            aviso += " O mesmo lembrete foi inserido em B3 da aba Reembolsos Pet."
        self.var_pet_status.set(
            f"Cópia mensal gerada — {plano.total:,} registro(s) Pet para "
            f"{plano.competencia[1]:02d}/{plano.competencia[0]}.".replace(",", "."))
        self.lbl_pet_status.configure(fg=VERDE)
        self._pet_resultado_mensal = mensal
        self._atualizar_botoes_pet()
        messagebox.showwarning(
            TITULO,
            f"Relatório mensal gerado com sucesso:\n{caminho}\n\n"
            f"{plano.total:,} registro(s) Pet incluído(s).\n\n{aviso}".replace(",", "."))

    def _escolher_resumido_base(self):
        caminho = filedialog.askopenfilename(
            title="Selecione a base consolidada do Relatório Resumido",
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm *.xlsb"), ("Todos os arquivos", "*.*")])
        if caminho:
            self.var_resumido_base.set(caminho)
            self._marcar_validacao_resumido_pendente()

    def _escolher_resumido_modelo(self):
        caminho = filedialog.askopenfilename(
            title="Selecione o modelo XLSX do Relatório Resumido",
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm *.xlsb"), ("Todos os arquivos", "*.*")])
        if caminho:
            self.var_resumido_modelo.set(caminho)
            self._marcar_validacao_resumido_pendente()

    def _marcar_validacao_resumido_pendente(self):
        self._resumido_validado = False
        self._resumido_snapshot = None
        self._resumido_info = None
        self.var_validacao_resumido.set("Arquivos alterados; valide novamente.")
        if hasattr(self, "lbl_validacao_resumido"):
            self.lbl_validacao_resumido.configure(fg=CINZA)
        self._atualizar_botao_gerar_resumido()

    def _base_resumido_alterada(self, *_):
        self._marcar_validacao_resumido_pendente()
        self._resumido_clientes = {}
        self._resumido_vars = {}
        if self._resumido_lista is not None:
            for widget in self._resumido_lista.winfo_children():
                widget.destroy()
        if hasattr(self, "var_contagem_resumido"):
            self.var_contagem_resumido.set("Carregue a base para listar os clientes.")

    def _modelo_resumido_alterado(self, *_):
        self._marcar_validacao_resumido_pendente()

    def _assinatura_arquivos_resumido(self):
        caminhos = (self.var_resumido_base.get().strip(),
                    self.var_resumido_modelo.get().strip())
        if not all(caminhos):
            return None
        try:
            return tuple((str(Path(c).resolve()), Path(c).stat().st_size,
                          Path(c).stat().st_mtime_ns) for c in caminhos)
        except OSError:
            return None

    def _atualizar_botao_gerar_resumido(self):
        if not hasattr(self, "btn_gerar_resumido"):
            return
        assinatura_atual = self._assinatura_arquivos_resumido()
        tem_cliente = any(var.get() for var in getattr(self, "_resumido_vars", {}).values())
        habilitado = (self._resumido_validado and self._resumido_snapshot is not None
                      and assinatura_atual == self._resumido_snapshot and tem_cliente
                      and not self._ocupado)
        self.btn_gerar_resumido.configure(state="normal" if habilitado else "disabled")

    def _conectar_scroll_resumido(self, widget):
        widget.bind("<MouseWheel>", self._rolar_clientes_resumido, add="+")
        widget.bind("<Button-4>", self._rolar_clientes_resumido, add="+")
        widget.bind("<Button-5>", self._rolar_clientes_resumido, add="+")

    def _rolar_clientes_resumido(self, evento):
        if self._resumido_canvas is None:
            return "break"
        numero = getattr(evento, "num", None)
        if numero == 4:
            unidades = -1
        elif numero == 5:
            unidades = 1
        else:
            delta = getattr(evento, "delta", 0)
            unidades = -int(delta / 120) if delta else 0
            if not unidades and delta:
                unidades = -1 if delta > 0 else 1
        if unidades:
            self._resumido_canvas.yview_scroll(unidades, "units")
        return "break"

    def _validar_arquivos_resumido(self):
        base = self.var_resumido_base.get().strip()
        modelo = self.var_resumido_modelo.get().strip()
        if not base or not modelo:
            messagebox.showwarning(
                TITULO, "Selecione a Base consolidada e o Modelo de saída antes de validar.")
            return
        self._resumido_validado = False
        self._resumido_snapshot = None
        self._atualizar_botao_gerar_resumido()
        self.var_validacao_resumido.set("Validando a base e o modelo…")
        self.lbl_validacao_resumido.configure(fg=CINZA)

        def tarefa():
            try:
                info = validar_arquivos_resumido(base, modelo)
                return True, (base, modelo, info)
            except Exception as exc:
                return False, str(exc)

        self._executar(tarefa, self._validacao_resumido_concluida,
                       "Validando os arquivos do Relatório Resumido…")

    def _validacao_resumido_concluida(self, resultado):
        sucesso, valor = resultado
        if not sucesso:
            self._resumido_validado = False
            self._resumido_snapshot = None
            self.var_validacao_resumido.set("Validação encontrou problemas.")
            self.lbl_validacao_resumido.configure(fg=VERMELHO)
            self._atualizar_botao_gerar_resumido()
            messagebox.showerror(TITULO, f"Validação não aprovada:\n{valor}")
            return
        base_validada, modelo_validado, valor = valor
        if (base_validada != self.var_resumido_base.get().strip()
                or modelo_validado != self.var_resumido_modelo.get().strip()):
            self._marcar_validacao_resumido_pendente()
            return
        ano, mes = valor["competencia"]
        texto = (f"Validação aprovada — {valor['linhas']:,} registros, "
                 f"{valor['clientes']} clientes, competência {mes:02d}/{ano}; "
                 "abas de destino reconhecidas.")
        self._resumido_validado = True
        self._resumido_info = valor
        self._resumido_snapshot = self._assinatura_arquivos_resumido()
        self.var_validacao_resumido.set(texto)
        self.lbl_validacao_resumido.configure(fg=VERDE)
        self._atualizar_botao_gerar_resumido()
        messagebox.showinfo(
            TITULO,
            texto + "\n\nMarque um ou mais clientes para habilitar a geração. "
            "Sem clientes marcados, nenhum arquivo será criado.",
        )

    def _carregar_clientes_resumido(self):
        caminho = self.var_resumido_base.get().strip()
        if not caminho or not Path(caminho).is_file():
            messagebox.showwarning(TITULO, "Selecione primeiro a base consolidada.")
            return
        try:
            clientes = extrair_clientes(caminho)
        except ValueError as exc:
            messagebox.showwarning(TITULO, f"{exc}\nA lista permanece vazia até confirmarmos o layout da base.")
            return
        except Exception as exc:
            messagebox.showerror(TITULO, f"Não foi possível ler a lista de clientes:\n{exc}")
            return
        if not clientes:
            messagebox.showwarning(TITULO, "Nenhum Cliente preenchido foi encontrado na base selecionada.")
            return
        for widget in self._resumido_lista.winfo_children():
            widget.destroy()
        self._resumido_clientes = dict(sorted(clientes.items(), key=lambda item: item[1].casefold()))
        self._resumido_vars = {}
        for chave, rotulo in self._resumido_clientes.items():
            variavel = tk.BooleanVar(value=False)
            caixa = tk.Checkbutton(
                self._resumido_lista, text=rotulo, variable=variavel,
                bg=BRANCO, fg=TEXTO, activebackground=BRANCO,
                selectcolor=BRANCO, anchor="w", font=(FONTE, 10),
                command=self._atualizar_contagem_resumido)
            caixa.pack(fill="x", anchor="w", padx=12, pady=3)
            self._conectar_scroll_resumido(caixa)
            self._resumido_vars[chave] = variavel
        self._atualizar_contagem_resumido()

    def _atualizar_contagem_resumido(self):
        total = len(getattr(self, "_resumido_vars", {}))
        selecionados = sum(bool(var.get()) for var in getattr(self, "_resumido_vars", {}).values())
        if hasattr(self, "var_contagem_resumido"):
            self.var_contagem_resumido.set(f"{selecionados} selecionado(s) de {total} cliente(s)")
        self._atualizar_botao_gerar_resumido()

    def _selecionar_todos_resumido(self):
        for variavel in self._resumido_vars.values():
            variavel.set(True)
        self._atualizar_contagem_resumido()

    def _limpar_selecao_resumido(self):
        for variavel in self._resumido_vars.values():
            variavel.set(False)
        self._atualizar_contagem_resumido()

    def _clientes_selecionados_resumido(self):
        return tuple(self._resumido_clientes[chave]
                     for chave, variavel in self._resumido_vars.items() if variavel.get())

    def _gerar_relatorio_resumido(self):
        clientes = self._clientes_selecionados_resumido()
        if not clientes:
            messagebox.showinfo(
                TITULO, "Nenhum cliente selecionado; nenhum arquivo será gerado.")
            return
        if not self._resumido_validado or (
                self._assinatura_arquivos_resumido() != self._resumido_snapshot):
            messagebox.showwarning(
                TITULO, "Valide novamente a Base consolidada e o Modelo antes de gerar.")
            self._marcar_validacao_resumido_pendente()
            return

        base = self.var_resumido_base.get().strip()
        modelo = self.var_resumido_modelo.get().strip()
        ano, mes = self._resumido_info["competencia"]
        sugestao = f"Relatório Resumido {mes:02d}-{ano}.xlsx"
        caminho_saida = filedialog.asksaveasfilename(
            title="Salvar nova cópia do Relatório Resumido",
            initialdir=str(Path(modelo).expanduser().parent),
            initialfile=sugestao, defaultextension=".xlsx",
            filetypes=[("Pasta de trabalho Excel", "*.xlsx")])
        if not caminho_saida:
            return

        def tarefa():
            try:
                plano = gravar_relatorio_resumido(
                    base, modelo, caminho_saida, clientes)
                return True, (caminho_saida, plano)
            except Exception as exc:
                return False, str(exc)

        self._executar(
            tarefa, self._geracao_resumido_concluida,
            "Gerando o Relatório Resumido…")

    def _geracao_resumido_concluida(self, resultado):
        sucesso, valor = resultado
        if not sucesso:
            self.var_validacao_resumido.set("Geração não concluída.")
            self.lbl_validacao_resumido.configure(fg=VERMELHO)
            messagebox.showerror(TITULO, f"Não foi possível gerar o relatório:\n{valor}")
            return
        caminho, plano = valor
        ano, mes = plano.competencia
        por_aba = "\n".join(
            f"• {aba}: {len(plano.linhas[aba]):,} registro(s)"
            for aba in DESTINOS_RESUMIDO
        )
        texto = (f"Relatório Resumido gerado para {mes:02d}/{ano}: "
                 f"{plano.total_saida:,} registro(s).\n{por_aba}\n\n"
                 f"Arquivo: {caminho}")
        if plano.pendencias:
            texto += f"\n\nPendências para revisão: {len(plano.pendencias)}."
        self.var_validacao_resumido.set(
            f"Geração concluída — {plano.total_saida:,} registros em {Path(caminho).name}.")
        self.lbl_validacao_resumido.configure(fg=VERDE)
        messagebox.showinfo(TITULO, texto)

    @staticmethod
    def _cartao(pai, numero, titulo, subtitulo):
        cartao = tk.Frame(pai, bg=BRANCO, highlightthickness=1, highlightbackground=BORDA)
        cabeca = tk.Frame(cartao, bg=BRANCO)
        cabeca.pack(fill="x", padx=20, pady=(16, 0))
        if numero:
            tk.Label(cabeca, text=f"{numero}.", bg=BRANCO, fg=VINHO,
                     font=(FONTE, 15, "bold")).pack(side="left")
        tk.Label(cabeca, text=titulo, bg=BRANCO, fg=TEXTO,
                 font=(FONTE, 14, "bold")).pack(side="left", padx=(8 if numero else 0, 0))
        if subtitulo:
            tk.Label(cartao, text=subtitulo, bg=BRANCO, fg=CINZA,
                     font=(FONTE, 10)).pack(anchor="w", padx=20, pady=(2, 0))
        corpo = tk.Frame(cartao, bg=BRANCO)
        corpo.pack(fill="both", expand=True, padx=20, pady=(12, 18))
        return cartao, corpo

    def _linha_arquivo(self, pai, linha, titulo, subtitulo, variavel, comando):
        quadro = tk.Frame(pai, bg=BRANCO, highlightthickness=1, highlightbackground=BORDA)
        quadro.grid(row=linha, column=0, sticky="ew", pady=(0, 8))
        quadro.columnconfigure(2, weight=1)
        quadro.columnconfigure(3, minsize=34)
        quadro.columnconfigure(5, minsize=34)
        _icone_arquivo(quadro, BRANCO).grid(row=0, column=0, padx=(12, 8), pady=10)
        textos = tk.Frame(quadro, bg=BRANCO)
        textos.grid(row=0, column=1, sticky="w")
        tk.Label(textos, text=titulo, bg=BRANCO, fg=TEXTO,
                 font=(FONTE, 10, "bold")).pack(anchor="w")
        tk.Label(textos, text=subtitulo, bg=BRANCO, fg=CINZA, font=(FONTE, 9)).pack(anchor="w")
        nome = tk.Label(quadro, bg=BRANCO, anchor="w", width=22, font=(FONTE, 10))
        nome.grid(row=0, column=2, sticky="ew", padx=10)
        ok = _icone_circular(quadro, BRANCO, VERDE, "✔", BRANCO, tam=26, fonte=10)
        ok.grid(row=0, column=3)
        ttk.Button(quadro, text="Selecionar…", style="Suave.TButton", command=comando
                   ).grid(row=0, column=4, padx=(4, 0))
        limpar = tk.Label(quadro, text="✕", bg=BRANCO, fg=CINZA, cursor="hand2",
                          font=(FONTE_SIMBOLOS, 11))
        limpar.grid(row=0, column=5)
        limpar.bind("<Button-1>", lambda _e: variavel.set(""))

        def atualizar(*_):
            caminho = variavel.get().strip()
            if caminho:
                nome.configure(text=_abreviar(Path(caminho).name), fg=TEXTO)
                ok.grid()
                limpar.grid()
            else:
                nome.configure(text="Nenhum arquivo selecionado", fg=CINZA)
                ok.grid_remove()
                limpar.grid_remove()

        variavel.trace_add("write", atualizar)
        atualizar()

    def _montar_selecao_cliente(self, corpo):
        corpo.columnconfigure(0, weight=1)
        tk.Label(corpo, text="Cliente", bg=BRANCO, fg=TEXTO, font=(FONTE, 10)
                 ).grid(row=0, column=0, sticky="w")
        linha = tk.Frame(corpo, bg=BRANCO)
        linha.grid(row=1, column=0, sticky="ew", pady=(4, 14))
        linha.columnconfigure(0, weight=1)
        self.cb_cliente = ttk.Combobox(linha, textvariable=self.var_cliente, font=(FONTE, 10))
        self.cb_cliente.grid(row=0, column=0, sticky="ew")
        self.cb_cliente.bind("<KeyRelease>", self._filtrar_clientes)
        self.cb_cliente.bind("<<ComboboxSelected>>", self._cliente_escolhido)
        self.btn_carregar = ttk.Button(linha, text="Carregar clientes", style="Contorno.TButton",
                                       command=self._carregar_clientes)
        self.btn_carregar.grid(row=0, column=1, padx=(10, 0))

        tk.Label(corpo, text="Contratos", bg=BRANCO, fg=TEXTO, font=(FONTE, 10)
                 ).grid(row=2, column=0, sticky="w")
        self.cb_grupo = ttk.Combobox(corpo, textvariable=self.var_grupo, state="disabled",
                                     font=(FONTE, 10))
        self.cb_grupo.grid(row=3, column=0, sticky="ew", pady=(4, 14))

        info = tk.Frame(corpo, bg=AZUL_CLARO, highlightthickness=1, highlightbackground="#D5E2F2")
        info.grid(row=4, column=0, sticky="ew")
        _icone_circular(info, AZUL_CLARO, AZUL_CLARO, "i", AZUL, tam=28, fonte=11,
                        contorno=AZUL).pack(side="left", padx=(12, 10), pady=12)
        self.lbl_cliente_info = tk.Label(info, bg=AZUL_CLARO, fg=TEXTO, justify="left",
                                         anchor="w", font=(FONTE, 10), text=TEXTO_INFO_INICIAL)
        self.lbl_cliente_info.pack(side="left", fill="x", expand=True, padx=(0, 12), pady=10)
        _ajustar_quebra(self.lbl_cliente_info, info, margem=70)

    def _montar_botoes(self, corpo):
        for col in range(3):
            corpo.columnconfigure(col, weight=1, uniform="proc")
        definicoes = (
            ("✔  Validar arquivos", "Contorno.TButton", self._validar, "normal",
             "Verifica se os arquivos e abas estão corretos."),
            ("▷  Simular importação", "Contorno.TButton", self._simular, "normal",
             "Mostra uma prévia das alterações sem modificar os arquivos."),
            ("⬇  Gravar nova cópia", "Primario.TButton", self._gravar, "disabled",
             "Gera uma nova cópia do relatório com as alterações aplicadas."),
        )
        botoes = []
        for col, (texto, estilo, comando, estado, descricao) in enumerate(definicoes):
            quadro = tk.Frame(corpo, bg=BRANCO)
            quadro.grid(row=0, column=col, sticky="nsew", padx=(0 if col == 0 else 8, 0))
            b = ttk.Button(quadro, text=texto, style=estilo, command=comando, state=estado)
            b.pack(fill="x")
            d = tk.Label(quadro, text=descricao, bg=BRANCO, fg=CINZA, font=(FONTE, 9),
                         justify="center")
            d.pack(pady=(8, 0))
            _ajustar_quebra(d, quadro, margem=8)
            botoes.append(b)
        self.btn_validar, self.btn_simular, self.btn_gravar = botoes

    def _montar_metricas(self, corpo):
        linha = tk.Frame(corpo, bg=BRANCO)
        linha.pack(fill="x")
        definicoes = (
            ("identificados", "Registros identificados", "Total de registros lidos nos arquivos.",
             VERDE_CLARO, VERDE, "▤"),
            ("importar", "Registros para importar", "Registros que serão incluídos na planilha.",
             VERDE_CLARO, VERDE, "✔"),
            ("avisos", "Avisos", "Informações que precisam de atenção.",
             AMARELO_CLARO, AMARELO, "⚠"),
            ("erros", "Erros", LEGENDA_ERROS, VERMELHO_CLARO, VERMELHO, "✖"),
        )
        for col, (chave, titulo, legenda, fundo, cor, glifo) in enumerate(definicoes):
            linha.columnconfigure(col, weight=1, uniform="metrica")
            cartao = tk.Frame(linha, bg=BRANCO, highlightthickness=1, highlightbackground=BORDA)
            cartao.grid(row=0, column=col, sticky="nsew", padx=(0 if col == 0 else 8, 0))
            _icone_circular(cartao, BRANCO, fundo, glifo, cor).pack(
                side="left", anchor="n", padx=(14, 12), pady=14)
            textos = tk.Frame(cartao, bg=BRANCO)
            textos.pack(side="left", fill="both", expand=True, pady=12, padx=(0, 10))
            valor, texto_legenda = tk.StringVar(value="–"), tk.StringVar(value=legenda)
            tk.Label(textos, text=titulo, bg=BRANCO, fg=TEXTO, font=(FONTE, 10)
                     ).pack(anchor="w")
            tk.Label(textos, textvariable=valor, bg=BRANCO, fg=TEXTO,
                     font=(FONTE, 22, "bold")).pack(anchor="w")
            rotulo = tk.Label(textos, textvariable=texto_legenda, bg=BRANCO, fg=CINZA,
                              font=(FONTE, 8), justify="left", anchor="w")
            rotulo.pack(anchor="w", fill="x")
            _ajustar_quebra(rotulo, textos, margem=4)
            self._metricas[chave] = (valor, texto_legenda)

    def _aba_resumo(self):
        """Aba Resumo: tabela de totais + texto detalhado (validação, erros, resumo)."""
        quadro = self.abas.novo_quadro("Resumo")
        quadro.columnconfigure(0, weight=1)
        self.tree_resumo = ttk.Treeview(quadro, columns=("tipo", "descricao", "qtd"),
                                        show="headings", height=5)
        self.tree_resumo.heading("tipo", text="Tipo", anchor="w")
        self.tree_resumo.heading("descricao", text="Descrição", anchor="w")
        self.tree_resumo.heading("qtd", text="Quantidade", anchor="e")
        self.tree_resumo.column("tipo", width=170, stretch=False)
        self.tree_resumo.column("descricao", width=500, stretch=True)
        self.tree_resumo.column("qtd", width=130, stretch=False, anchor="e")
        self.tree_resumo.tag_configure("aviso", foreground="#9A6400")
        self.tree_resumo.tag_configure("erro", foreground=VERMELHO)
        self.tree_resumo.grid(row=0, column=0, sticky="ew")

        tk.Label(quadro, text="Detalhes", bg=BRANCO, fg=TEXTO, font=(FONTE, 10, "bold")
                 ).grid(row=1, column=0, sticky="w", pady=(14, 4))
        caixa = tk.Frame(quadro, bg=BRANCO, highlightthickness=1, highlightbackground=BORDA)
        caixa.grid(row=2, column=0, sticky="nsew")
        caixa.columnconfigure(0, weight=1)
        caixa.rowconfigure(0, weight=1)
        quadro.rowconfigure(2, weight=1)
        self.txt_resumo = tk.Text(caixa, wrap="word", height=9, state="disabled", relief="flat",
                                  bg=BRANCO, fg=TEXTO, font=(FONTE, 10), padx=12, pady=10,
                                  highlightthickness=0)
        barra = ttk.Scrollbar(caixa, command=self.txt_resumo.yview)
        self.txt_resumo.configure(yscrollcommand=barra.set)
        self.txt_resumo.grid(row=0, column=0, sticky="nsew")
        barra.grid(row=0, column=1, sticky="ns")

    def _aba_tabela(self, titulo, colunas):
        indice = self.abas.quantidade
        quadro = self.abas.novo_quadro(titulo)
        tree = ttk.Treeview(quadro, columns=colunas, show="headings", height=8)
        for c in colunas:
            tree.heading(c, text=c, anchor="w")
            tree.column(c, width=120, minwidth=60)
        vbar = ttk.Scrollbar(quadro, command=tree.yview)
        hbar = ttk.Scrollbar(quadro, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vbar.set, xscrollcommand=hbar.set)
        quadro.rowconfigure(0, weight=1)
        quadro.columnconfigure(0, weight=1)
        tree.grid(row=0, column=0, sticky="nsew")
        vbar.grid(row=0, column=1, sticky="ns")
        hbar.grid(row=1, column=0, sticky="ew")
        self._abas_com_contagem.append((indice, titulo, tree))
        return tree

    # ------------------------------------------------------- seleção de cliente
    def _conectar_observadores(self):
        """Entradas invalidam a validação; cliente/grupo invalidam só a simulação."""
        for variavel in (self.var_relatorio, self.var_origem,
                         self.var_reclamacoes, self.var_telefonia, self.var_nps):
            variavel.trace_add("write", self._arquivos_alterados)
        for variavel in (self.var_cliente, self.var_grupo):
            variavel.trace_add("write", self._entrada_alterada)
        self.var_saida.trace_add("write", self._saida_alterada)
        for variavel in (self.var_pet_modelo, self.var_pet_telefonia, self.var_pet_reclamacoes):
            variavel.trace_add("write", self._pet_arquivos_alterados)
        self.var_pet_base.trace_add("write", self._pet_base_alterada)
        self.var_pet_acionamentos.trace_add("write", self._pet_origem_alterada)
        for variavel in (self.var_pet_cliente, self.var_pet_grupo):
            variavel.trace_add("write", self._pet_selecao_alterada)
        self.var_pet_mes.trace_add("write", self._pet_competencia_alterada)
        self.var_origem.trace_add("write", self._origem_alterada)
        self.var_resumido_base.trace_add("write", self._base_resumido_alterada)
        self.var_resumido_modelo.trace_add("write", self._modelo_resumido_alterado)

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
        """Habilita a escolha do grupo de contratos só para clientes que exigem (E+ Saúde).

        Os textos de orientação ('Selecione…') ficam na própria variável, mas nunca
        coincidem com um rótulo real, então _selecao_atual os trata como 'sem grupo'.
        """
        self._grupos_por_rotulo = {}
        self.var_grupo.set("")
        if info is None:
            self.cb_grupo.configure(values=(), state="disabled")
            self.var_grupo.set(PLACEHOLDER_GRUPO_VAZIO)
            return
        if info.exige_grupo:
            for grupo in grupos_do_cliente(info.chave):
                rotulo = f"{grupo.nome}  ({info.grupos.get(grupo.nome, 0)} registros)"
                self._grupos_por_rotulo[rotulo] = grupo.nome
            self.cb_grupo.configure(values=list(self._grupos_por_rotulo), state="readonly")
            self.var_grupo.set(PLACEHOLDER_GRUPO)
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
    def _executar(self, tarefa, ao_concluir, mensagem, ao_falhar=None):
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
                if ao_falhar is not None:
                    ao_falhar(valor)
                else:
                    self._tratar_erro(valor)

        self.after(100, verificar)

    def _definir_ocupado(self, ocupado, mensagem=""):
        self._ocupado = ocupado
        estado = "disabled" if ocupado else "normal"
        botoes = [self.btn_validar, self.btn_simular, self.btn_carregar]
        botoes.extend(getattr(self, nome) for nome in (
            "btn_validar_resumido", "btn_carregar_clientes_resumido",
            "btn_pet_validar", "btn_pet_carregar", "btn_pet_simular", "btn_pet_gerar")
            if hasattr(self, nome))
        for botao in botoes:
            botao.configure(state=estado)
        if hasattr(self, "btn_gerar_resumido"):
            self.btn_gerar_resumido.configure(state="disabled")
        self.raiz.configure(cursor="watch" if ocupado else "")
        if ocupado:
            self.lbl_cliente_info.configure(text=mensagem)
        self._atualizar_botao_gravar()
        self._atualizar_botao_gerar_resumido()
        if hasattr(self, "btn_pet_simular"):
            self._atualizar_botoes_pet()

    def _tratar_erro(self, exc):
        self._resultado_pronto = False
        self._atualizar_botao_gravar()
        if isinstance(exc, ErroValidacao):
            self._mostrar_texto(self._texto_erros(exc.erros))
            self._definir_metricas(erros=len(exc.erros), legenda_erros=LEGENDA_ERROS_VALIDACAO)
            messagebox.showerror(TITULO, "Foram encontrados problemas. Veja os detalhes na aba Resumo.")
        else:
            self._falha_inesperada(exc)

    def _erro_pet(self, exc):
        """Mostra falhas do fluxo Pet na própria tela, sem direcionar à aba Resumo mensal."""
        detalhe = self._texto_erros(exc.erros) if isinstance(exc, ErroValidacao) else str(exc)
        self.var_pet_status.set("O processamento Pet não foi concluído. Consulte os detalhes abaixo.")
        if hasattr(self, "lbl_pet_status"):
            self.lbl_pet_status.configure(fg=VERMELHO)
        self._mostrar_detalhes_pet(f"Falha no fluxo Assistência Pet:\n\n{detalhe}")
        self._atualizar_botoes_pet()
        messagebox.showerror(TITULO, f"Assistência Pet — ocorreu um erro:\n\n{detalhe}")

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

    def _escolher_reclamacoes(self):
        caminho = filedialog.askopenfilename(
            title="Selecione a base de Reclamações",
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm *.xlsb"), ("Todos os arquivos", "*.*")])
        if caminho:
            self.var_reclamacoes.set(caminho)

    def _escolher_telefonia(self):
        caminho = filedialog.askopenfilename(
            title="Selecione a base de Telefonia",
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm *.xlsb"), ("Todos os arquivos", "*.*")])
        if caminho:
            self.var_telefonia.set(caminho)

    def _escolher_nps(self):
        caminho = filedialog.askopenfilename(
            title="Selecione a base de NPS/CSAT",
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm *.xlsb"), ("Todos os arquivos", "*.*")])
        if caminho:
            self.var_nps.set(caminho)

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

    def _definir_metricas(self, identificados=None, importar=None, avisos=None, erros=None,
                          legenda_erros=LEGENDA_ERROS):
        for chave, valor in (("identificados", identificados), ("importar", importar),
                             ("avisos", avisos), ("erros", erros)):
            self._metricas[chave][0].set("–" if valor is None else _milhar(valor))
        self._metricas["erros"][1].set(legenda_erros)

    def _atualizar_contagens(self):
        for indice, titulo, tree in self._abas_com_contagem:
            self.abas.titulo(indice, f"{titulo} ({_milhar(len(tree.get_children()))})")

    def _limpar_tabelas(self):
        for tree in (self.tree_atend, self.tree_online, self.tree_agendamento,
                     self.tree_contatos_ativos, self.tree_pend, self.tree_resumo):
            tree.delete(*tree.get_children())
        self._definir_metricas()
        self._atualizar_contagens()

    def _preencher(self, tree, colunas, linhas):
        for lin in linhas:
            valores = [f"{lin.aba_origem}, linha {lin.linha_origem}"]
            valores += [formatar_valor(c, v) for c, v in zip(colunas, lin.valores)]
            tree.insert("", "end", values=valores)

    def _preencher_resumo(self, res, importar):
        glifos = {"sucesso": "✔  Sucesso", "aviso": "⚠  Aviso", "erro": "✖  Erro"}
        linhas = [("sucesso", "Registros que serão importados", importar)]
        for aba, itens in ((m.ABA_ATENDIMENTOS, res.atendimentos), (m.ABA_ONLINE, res.online),
                           (m.ABA_AGENDAMENTO, res.agendamentos),
                           (m.ABA_CONTATOS_ATIVOS, res.contatos_ativos)):
            linhas.append(("sucesso", f"Registros de {aba}", len(itens)))
        if res.pendencias:
            linhas.append(("aviso", "Pendências para revisão (não serão gravadas)",
                           len(res.pendencias)))
        alertas = getattr(res, "alertas", None) or ()
        if alertas:
            linhas.append(("aviso", "Alertas que exigem atenção antes de gravar", len(alertas)))
        extra = getattr(res, "bases_adicionais", None) or {}
        if extra:
            linhas.append(("sucesso", "Registros da Base Reclamações",
                           len(extra.get("reclamacoes", ()))) )
            if extra.get("updates_reclamacoes"):
                linhas.append(("sucesso", "Indicadores da aba Reclamações a atualizar",
                               len(extra["updates_reclamacoes"])))
            if extra.get("updates_telefonia"):
                linhas.append(("sucesso", "Indicadores telefônicos a preencher",
                               len(extra["updates_telefonia"])))
            nps = extra.get("nps")
            if nps:
                linhas.append(("sucesso", "Registros da Base NPS/CSAT", len(nps.registros)))
                if nps.updates_resumo:
                    linhas.append(("sucesso", "Indicadores específicos NPS/CSAT",
                                   len(nps.updates_resumo)))
            if extra.get("avisos"):
                linhas.append(("aviso", "Avisos das bases adicionais", len(extra["avisos"])))
        for tipo, descricao, qtd in linhas:
            self.tree_resumo.insert("", "end", values=(glifos[tipo], descricao, _milhar(qtd)),
                                    tags=(tipo,) if tipo != "sucesso" else ())

    def _parametros(self):
        return (self.var_relatorio.get().strip(), self.var_origem.get().strip(),
                self.var_saida.get().strip() or None)

    def _bases_adicionais_atuais(self):
        return (self.var_reclamacoes.get().strip(), self.var_telefonia.get().strip(),
                self.var_nps.get().strip())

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
            for rotulo, caminho in (("Reclamações", self.var_reclamacoes.get().strip()),
                                    ("Telefonia", self.var_telefonia.get().strip()),
                                    ("NPS/CSAT", self.var_nps.get().strip())):
                if caminho and (not Path(caminho).is_file()
                                or Path(caminho).suffix.lower() not in {".xlsx", ".xlsm", ".xlsb"}):
                    v.erros.append(f"{rotulo}: selecione um arquivo Excel existente (.xlsx, .xlsm ou .xlsb).")
        except Exception as exc:  # falha inesperada: nunca deixar a janela “morrer” em silêncio
            self._falha_inesperada(exc)
            return
        if v.erros:
            self._mostrar_texto(self._texto_erros(v.erros, v.avisos))
            self._definir_metricas(avisos=len(v.avisos), erros=len(v.erros),
                                   legenda_erros=LEGENDA_ERROS_VALIDACAO)
            messagebox.showerror(TITULO, "Foram encontrados problemas nos arquivos.\nVeja os detalhes na aba Resumo.")
            return
        self._validacao_pronta = v
        self._definir_metricas(avisos=len(v.avisos), erros=0)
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
        adicionais = self._bases_adicionais_atuais()
        validacao_previa = self._validacao_pronta
        self._executar(lambda: self._simular_com_cache(
                           relatorio, origem, saida, selecao, validacao_previa, adicionais),
                       lambda res: self._simulacao_concluida(
                           res, relatorio, origem, selecao, adicionais), "Simulando importação…")

    @staticmethod
    def _simular_com_cache(relatorio, origem, saida, selecao, validacao_previa, adicionais=()):
        """Revalida em segundo plano se o fingerprint mudou; caso contrário, reutiliza-o."""
        if validacao_previa is not None and not entradas_inalteradas(
                validacao_previa, relatorio, origem, completa=False):
            validacao_previa = None
        res = simular(relatorio, origem, saida, selecao=selecao,
                      validacao_previa=validacao_previa)
        caminhos = tuple(adicionais) + (None, None, None)
        caminho_reclamacoes, caminho_telefonia, caminho_nps = caminhos[:3]
        if caminho_reclamacoes or caminho_telefonia or caminho_nps:
            extra = simular_bases_adicionais(
                relatorio, caminho_reclamacoes or None, caminho_telefonia or None,
                selecao, caminho_nps or None, resultado_principal=res)
            extra["paths"] = (caminho_reclamacoes or None, caminho_telefonia or None,
                               caminho_nps or None)
            res.bases_adicionais = extra
            res.pendencias.extend(extra.get("pendencias", ()))
            res.avisos.extend(
                Ocorrencia("(bases adicionais)", 0, aviso)
                for aviso in extra.get("avisos", ()))
        else:
            res.bases_adicionais = None
        return res

    def _exibir_resultado(self, res):
        self._limpar_tabelas()
        self._preencher(self.tree_atend, m.COLUNAS_ATENDIMENTOS, res.atendimentos)
        self._preencher(self.tree_online, m.COLUNAS_ONLINE, res.online)
        self._preencher(self.tree_agendamento, m.COLUNAS_AGENDAMENTO, res.agendamentos)
        self._preencher(self.tree_contatos_ativos, m.COLUNAS_CONTATOS_ATIVOS, res.contatos_ativos)
        for o in res.pendencias:
            self.tree_pend.insert("", "end", values=(o.aba_origem, o.linha_origem, o.mensagem))

        importar = (len(res.atendimentos) + len(res.online) + len(res.agendamentos)
                    + len(res.contatos_ativos))
        extra = getattr(res, "bases_adicionais", None) or {}
        importar += len(extra.get("reclamacoes", ()))
        nps_extra = extra.get("nps")
        if nps_extra:
            importar += len(nps_extra.registros)
        pendencias = len(res.pendencias)
        avisos_validacao = getattr(getattr(res, "validacao", None), "avisos", None) or ()
        avisos = (len(getattr(res, "alertas", None) or ())
                  + len(getattr(res, "avisos", None) or ()) + len(avisos_validacao))
        # "Identificados" = o que será importado + o que ficou de fora como pendência.
        self._definir_metricas(importar + pendencias, importar, avisos, pendencias)
        self._preencher_resumo(res, importar)
        self._atualizar_contagens()

    def _simulacao_concluida(self, res, relatorio_snapshot=None, origem_snapshot=None,
                             selecao_snapshot=None, adicionais_snapshot=()):
        caminhos_iguais = (
            relatorio_snapshot is None
            or (self.var_relatorio.get().strip() == relatorio_snapshot
                and self.var_origem.get().strip() == origem_snapshot)
        )
        selecao_igual = selecao_snapshot is None or self._selecao_atual() == selecao_snapshot
        try:
            adicionais_iguais = not adicionais_snapshot or self._bases_adicionais_atuais() == adicionais_snapshot
        except ValueError:
            adicionais_iguais = False
        if not caminhos_iguais or not selecao_igual or not adicionais_iguais:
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
        texto = formatar_resumo(res)
        if res.bases_adicionais:
            extra = res.bases_adicionais
            texto += ("\n\nBases adicionais — competência inferida pelas datas dos arquivos:\n"
                      f"Reclamações: {len(extra.get('reclamacoes', ())) } registro(s) detalhado(s).\n"
                      f"Telefonia: {len(extra.get('telefonia', {}))} grupo(s) calculado(s).")
            for grupo, stats in extra.get("telefonia", {}).items():
                tme = "—" if stats.get("tme") is None else f"{stats['tme'] * 86400:.1f}s"
                tma = "—" if stats.get("tma") is None else f"{stats['tma'] * 86400:.1f}s"
                texto += (f"\n{grupo}: recebidas {stats['recebidas']}, atendidas {stats['atendidas']}, "
                          f"abandonadas {stats['abandonadas']}, atendidas ≤60 s {stats['ate60']}, "
                          f"abandono {stats['abandono']:.1%}, TME {tme}, TMA {tma}.")
            nps = extra.get("nps")
            if nps:
                if nps.registros:
                    met = nps.metricas
                    nps_valor = "—" if met.get("nps") is None else f"{met['nps'] * 100:.2f}"
                    retorno = "—" if met.get("taxa_retorno") is None else f"{met['taxa_retorno']:.1%}"
                    tentativas = met.get("tentativas")
                    retorno_contagem = (f"{met['respondidas']}/{tentativas:g} tentativa(s)"
                                        if tentativas is not None else "tentativas indisponíveis")
                    texto += (f"\nNPS/CSAT: {len(nps.registros)} registro(s) detalhado(s), "
                              f"competência {nps.mes_nome}/{nps.periodo[0]}, "
                              f"{met['respondidas']} pesquisa(s) respondida(s), NPS {nps_valor}, "
                              f"retorno estimado {retorno} ({retorno_contagem}). "
                              "CSAT/Satisfação permanece manual.")
                    if nps.bloco_resumo:
                        texto += f"\nBloco NPS específico validado: {nps.bloco_resumo}."
                elif nps.avisos:
                    texto += "\nNPS/CSAT: nenhum registro foi aplicado."
                if nps.bloco_geral:
                    texto += f"\nBloco NPS geral: {nps.bloco_geral}."
                if nps.exige_confirmacao:
                    texto += "\nA gravação pedirá confirmação antes de substituir dados NPS existentes do mês."
            if extra.get("avisos"):
                texto += "\nAvisos: " + " | ".join(extra["avisos"])
        self._mostrar_texto(texto)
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
        extra = getattr(res, "bases_adicionais", None) or {}
        if extra:
            resumo += (f"\n    Base Reclamações: {len(extra.get('reclamacoes', ())) } registro(s)\n"
                       f"    Indicadores de Telefonia: {len(extra.get('updates_telefonia', ())) } célula(s)")
            nps = extra.get("nps")
            if nps and (nps.registros or nps.updates_resumo):
                resumo += f"\n    Base NPS/CSAT: {len(nps.registros)} registro(s), competência {nps.mes_nome}/{nps.periodo[0]}"
                if nps.updates_resumo:
                    resumo += f"\n    Resumo NPS/CSAT: {len(nps.updates_resumo)} célula(s)"
                if nps.exige_confirmacao:
                    detalhes = "\n".join(f"  - {item}" for item in nps.conflitos[:6])
                    if len(nps.conflitos) > 6:
                        detalhes += f"\n  - … e mais {len(nps.conflitos) - 6} conflito(s)"
                    substituir = messagebox.askyesno(
                        TITULO,
                        "Já existem dados NPS/CSAT para a competência selecionada.\n\n"
                        f"{detalhes}\n\n"
                        "Sim: substituir somente as linhas detalhadas e as células do mês escolhido "
                        "(bloco do cliente e, quando houver, bloco geral); outros meses, Realizadas "
                        "do bloco geral e a coluna Anual permanecem intactos.\n"
                        "Não: continuar a gravação sem aplicar NPS/CSAT.",
                        icon="warning",
                    )
                    if substituir:
                        nps.autorizar_substituicao = True
                    else:
                        extra["nps"] = None
                        extra["avisos"].append(
                            "NPS/CSAT não aplicado porque a substituição de dados existentes não foi autorizada.")
                        resumo += "\n    NPS/CSAT: não aplicado (substituição não autorizada)"
            if extra.get("paths"):
                resumo += "\n\nArquivos adicionais selecionados:"
                resumo += "\n" + "\n".join(Path(p).name for p in extra["paths"] if p)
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
        autorizar_nps = bool(extra.get("nps") and extra["nps"].autorizar_substituicao)
        self._executar(
            lambda: gravar_com_bases(
                relatorio, origem, saida, res.bases_adicionais,
                sobrescrever=existe, selecao=selecao, resultado_previo=res,
                autorizar_substituicao_nps=autorizar_nps),
            lambda resultado: self._gravacao_concluida(resultado, caminho), "Gravando nova cópia…")

    def _gravacao_concluida(self, res, caminho):
        self._exibir_resultado(res)
        texto = formatar_resumo(res)
        extra = getattr(res, "bases_adicionais", None)
        if extra:
            texto += ("\n\nBases adicionais\n"
                      f"Reclamações: {len(extra.get('reclamacoes', ())) } registro(s).\n"
                      f"Telefonia: {len(extra.get('updates_telefonia', ())) } célula(s) atualizada(s).")
            nps = extra.get("nps")
            if nps and nps.registros:
                met = nps.metricas
                retorno = "—" if met.get("taxa_retorno") is None else f"{met['taxa_retorno']:.1%}"
                tentativas = met.get("tentativas")
                base_retorno = f"{met['respondidas']}/{tentativas:g}" if tentativas is not None else "tentativas indisponíveis"
                texto += (f"\nNPS/CSAT: {len(nps.registros)} registro(s) detalhado(s), "
                          f"competência {nps.mes_nome}/{nps.periodo[0]}, "
                          f"retorno estimado {retorno} ({base_retorno}).")
        self._mostrar_texto(texto + f"\n\nArquivo criado: {caminho.resolve()}")
        messagebox.showinfo(TITULO, f"Relatório gravado com sucesso:\n{caminho.resolve()}")

    def _falha_inesperada(self, exc):
        if isinstance(exc, PermissionError):
            mensagem = str(exc)
            self._mostrar_texto(f"Não foi possível publicar o arquivo:\n{mensagem}")
            messagebox.showerror(TITULO, mensagem)
            return
        self._mostrar_texto(f"Erro inesperado: {type(exc).__name__}: {exc}")
        messagebox.showerror(TITULO, f"Ocorreu um erro inesperado:\n{type(exc).__name__}: {exc}")


def iniciar():
    try:  # nitidez em telas de alta densidade no Windows
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    raiz = tk.Tk()
    raiz.title(TITULO)
    raiz.geometry("1320x900")
    raiz.minsize(1040, 640)
    try:
        raiz._rms_icon = carregar_imagem_ajustada(_recurso("RMS-logo.png"), 64)
        raiz.iconphoto(True, raiz._rms_icon)
    except tk.TclError:
        try:
            raiz.iconbitmap(str(_recurso("RMS-logo.ico")))
        except tk.TclError:
            pass
    App(raiz)
    raiz.mainloop()
