"""Validação dos arquivos ANTES de qualquer processamento.

Nada aqui altera arquivos: os arquivos são apenas abertos para leitura.
"""
import warnings
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries

import mapeamento as m
from planilhas import abrir_excel, ler_aba, linhas_dataframe, valor_python
from texto import normalizar, vazio

LINHAS_BUSCA_CABECALHO = 30


class ErroValidacao(Exception):
    def __init__(self, erros):
        self.erros = list(erros)
        super().__init__("; ".join(self.erros))


@dataclass
class DestinoInfo:
    aba: str
    tabela: str            # nome da tabela do Excel ('' se não houver)
    linha_cabecalho: int
    colunas: dict          # nome da coluna de destino -> nº da coluna (1 = A)
    primeira_linha_livre: int
    programas: frozenset = frozenset()   # 'Programa' já presentes (normalizados); histórico do relatório


@dataclass
class OrigemInfo:
    titulo: str
    linha_cabecalho: int
    colunas: dict          # campo lógico -> índice (0 = primeira coluna)


@dataclass
class Validacao:
    erros: list = field(default_factory=list)
    avisos: list = field(default_factory=list)
    destinos: dict = field(default_factory=dict)   # 'ATENDIMENTOS'/'ONLINE' -> DestinoInfo
    origens: dict = field(default_factory=dict)    # chave normalizada -> OrigemInfo
    gravacao_suportada: bool = True                 # formato/layout aceito pelo gravador atual

    @property
    def ok(self) -> bool:
        return not self.erros

    def levantar_se_erro(self):
        if self.erros:
            raise ErroValidacao(self.erros)


# ------------------------------------------------------------------ arquivos
def _checar_arquivo(caminho, rotulo, extensoes, dica_xlsb=False):
    """Devolve mensagem de erro ou None."""
    if not caminho:
        return f"{rotulo}: nenhum arquivo selecionado."
    p = Path(caminho)
    if not p.is_file():
        return f"{rotulo}: arquivo não encontrado ({p})."
    ext = p.suffix.lower()
    if ext in (".xlsb", ".xls") and dica_xlsb:
        return (f"{rotulo}: o formato '{ext}' ainda não é lido diretamente. "
                "Abra o arquivo no Excel e use 'Salvar como' > 'Pasta de Trabalho do Excel (.xlsx)'.")
    if ext not in extensoes:
        return f"{rotulo}: formato '{ext}' não suportado (use {', '.join(extensoes)})."
    return None


def _abrir(caminho, rotulo, **kwargs):
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            return load_workbook(caminho, **kwargs), None
    except PermissionError:
        return None, f"{rotulo}: sem permissão de leitura. Verifique se o arquivo está bloqueado."
    except Exception as exc:  # arquivo corrompido, senha, etc.
        return None, f"{rotulo}: não foi possível abrir o arquivo ({type(exc).__name__}: {exc})."


# ----------------------------------------------------------------- relatório
def _localizar_cabecalho(ws, colunas_esperadas):
    """Acha o cabeçalho pelos NOMES das colunas (não por posição fixa).

    Devolve (tabela, linha, {coluna_destino: nº_coluna}, faltantes).
    Se não achar, 'linha' é None e 'faltantes' lista o que falta na melhor linha candidata.
    """
    esperadas = {
        c: tuple(normalizar(a) for a in m.ALIAS_DESTINO.get(c, (c,)))
        for c in colunas_esperadas
    }
    candidatos = []  # (tabela, linha, {normalizado: coluna})

    for tabela in ws.tables.values():
        min_col, min_lin, max_col, _ = range_boundaries(tabela.ref)
        cab = {normalizar(ws.cell(min_lin, c).value): c for c in range(min_col, max_col + 1)}
        candidatos.append((tabela.name, min_lin, cab))

    for lin in range(1, min(ws.max_row, LINHAS_BUSCA_CABECALHO) + 1):
        cab = {normalizar(c.value): c.column for c in ws[lin] if not vazio(c.value)}
        if cab:
            candidatos.append(("", lin, cab))

    melhor = None
    for tabela, lin, cab in candidatos:
        achadas = [c for c, aliases in esperadas.items() if any(n in cab for n in aliases)]
        if len(achadas) == len(esperadas):
            return tabela, lin, {
                c: next(cab[n] for n in aliases if n in cab)
                for c, aliases in esperadas.items()
            }, []
        if melhor is None or len(achadas) > melhor[0]:
            melhor = (len(achadas), [c for c in esperadas if c not in achadas])
    return "", None, {}, (melhor[1] if melhor else list(esperadas))


def _primeira_linha_livre(ws, linha_cab, colunas):
    ultima = linha_cab
    cols = list(colunas.values())
    for lin in range(linha_cab + 1, ws.max_row + 1):
        if any(not vazio(ws.cell(lin, c).value) for c in cols):
            ultima = lin
    return ultima + 1


def _programas_existentes(ws, linha_cab, colunas):
    """Valores de 'Programa' já gravados no destino (usado para detectar relatório trocado)."""
    coluna = colunas.get("Programa")
    if not coluna:
        return frozenset()
    valores = (normalizar(ws.cell(lin, coluna).value) for lin in range(linha_cab + 1, ws.max_row + 1))
    return frozenset(v for v in valores if v)


def validar_relatorio(caminho, v: Validacao):
    erro = _checar_arquivo(caminho, "Relatório de Qualidade", (".xlsx", ".xlsm"), dica_xlsb=True)
    if erro:
        v.erros.append(erro)
        return
    wb, erro = _abrir(caminho, "Relatório de Qualidade")
    if erro:
        v.erros.append(erro)
        return

    for chave, (nome_aba, colunas) in m.DESTINOS.items():
        ws = next((w for w in wb.worksheets if normalizar(w.title) == normalizar(nome_aba)), None)
        if ws is None:
            v.erros.append(f"Relatório: aba '{nome_aba}' não encontrada.")
            continue
        tabela, linha, mapa, faltantes = _localizar_cabecalho(ws, colunas)
        if linha is None:
            v.erros.append(f"Relatório, aba '{nome_aba}': colunas obrigatórias não encontradas: "
                           f"{', '.join(faltantes)}.")
            continue
        v.destinos[chave] = DestinoInfo(
            aba=ws.title, tabela=tabela, linha_cabecalho=linha, colunas=mapa,
            primeira_linha_livre=_primeira_linha_livre(ws, linha, mapa),
            programas=_programas_existentes(ws, linha, mapa))
        if not tabela:
            v.avisos.append(f"Relatório, aba '{nome_aba}': cabeçalho encontrado na linha {linha}, "
                            "mas sem tabela do Excel associada.")
    wb.close()


def _cabecalho_relatorio_leitura(dataframe, chave):
    """Localiza um cabeçalho por seus campos mínimos, sem impor o layout XLSX antigo."""
    esquema = m.ESQUEMA_LEITURA_DESTINO[chave]
    melhor = (-1, None, {}, list(esquema))
    for numero, valores in enumerate(linhas_dataframe(dataframe.head(LINHAS_BUSCA_CABECALHO)), 1):
        cab = {}
        for indice, valor in enumerate(valores):
            nome = normalizar(valor)
            if nome and nome not in cab:
                cab[nome] = indice
        encontrados = {}
        for campo, aliases in esquema.items():
            for alias in aliases:
                chave_alias = normalizar(alias)
                if chave_alias in cab:
                    encontrados[campo] = cab[chave_alias]
                    break
        faltantes = [campo for campo in esquema if campo not in encontrados]
        if not faltantes:
            return numero, {campo: indice + 1 for campo, indice in encontrados.items()}, []
        pontos = len(encontrados)
        if pontos > melhor[0]:
            melhor = (pontos, numero, encontrados, faltantes)
    return None, {}, melhor[3]


def _layout_gravavel(dataframe, linha_cabecalho, colunas_esperadas):
    """Confere se o layout corresponde ao contrato já aceito pelo gravador XLSX."""
    if not linha_cabecalho or linha_cabecalho > len(dataframe):
        return False
    valores = next(linhas_dataframe(dataframe.iloc[[linha_cabecalho - 1]]), ())
    cab = {}
    for indice, valor in enumerate(valores):
        nome = normalizar(valor)
        if nome and nome not in cab:
            cab[nome] = indice + 1
    for coluna in colunas_esperadas:
        aliases = tuple(normalizar(a) for a in m.ALIAS_DESTINO.get(coluna, (coluna,)))
        if not any(alias in cab for alias in aliases):
            return False
    return True


def _primeira_linha_livre_dataframe(dataframe, linha_cabecalho):
    ultima = linha_cabecalho
    for indice in range(linha_cabecalho, len(dataframe)):
        if any(not vazio(valor_python(v)) for v in dataframe.iloc[indice].tolist()):
            ultima = indice + 1  # índice zero-based -> linha Excel
    return ultima + 1


def _programas_dataframe(dataframe, linha_cabecalho, colunas):
    coluna = colunas.get("Programa")
    if not coluna:
        return frozenset()
    valores = (normalizar(valor_python(dataframe.iat[indice, coluna - 1]))
               for indice in range(linha_cabecalho, len(dataframe)))
    return frozenset(valor for valor in valores if valor)


def _programas_planilha(ws, linha_cabecalho, colunas):
    coluna = next((n for nome, n in colunas.items()
                   if normalizar(nome) in {"programa", "plano"}), None)
    if not coluna:
        return frozenset()
    return frozenset(
        chave for linha in range(linha_cabecalho + 1, ws.max_row + 1)
        if (chave := normalizar(ws.cell(linha, coluna).value))
    )


def _localizar_cabecalho_xlsx(ws, chave):
    """Localiza o cabeçalho pelo esquema mínimo e retorna todas as colunas reais."""
    esperadas = m.ESQUEMA_LEITURA_DESTINO[chave]
    tabelas_por_linha = {}
    for tabela in ws.tables.values():
        min_col, min_row, max_col, _ = range_boundaries(tabela.ref)
        tabelas_por_linha.setdefault(min_row, (tabela.name, min_col, max_col))

    linhas = list(tabelas_por_linha)
    linhas.extend(n for n in range(1, min(ws.max_row, LINHAS_BUSCA_CABECALHO) + 1)
                  if n not in tabelas_por_linha)
    melhor = (-1, None, {}, list(esperadas), "")
    for linha in linhas:
        tabela, min_col, max_col = tabelas_por_linha.get(
            linha, ("", 1, max(1, ws.max_column)))
        cabecalhos = {}
        duplicados = set()
        for coluna in range(min_col, max_col + 1):
            valor = ws.cell(linha, coluna).value
            nome = normalizar(valor)
            if not nome:
                continue
            if nome in cabecalhos:
                duplicados.add(nome)
            else:
                cabecalhos[nome] = (str(valor).strip(), coluna)
        encontrados = {}
        for campo, aliases in esperadas.items():
            for alias in aliases:
                nome = normalizar(alias)
                if nome in cabecalhos:
                    encontrados[campo] = cabecalhos[nome][1]
                    break
        faltantes = [campo for campo in esperadas if campo not in encontrados]
        pontos = len(encontrados)
        if not faltantes:
            if duplicados:
                return "", None, {}, [], f"cabeçalhos duplicados: {', '.join(sorted(duplicados))}"
            colunas = {nome: coluna for nome, coluna in cabecalhos.values()}
            return tabela, linha, colunas, [], ""
        if pontos > melhor[0]:
            melhor = (pontos, linha, encontrados, faltantes, tabela)
    return "", None, {}, melhor[3], ""


def _validar_relatorio_xlsx(caminho, v):
    """Valida e coleta metadados de gravação sem salvar o arquivo original."""
    wb, erro = _abrir(caminho, "Relatório de Qualidade", data_only=False)
    if erro:
        v.erros.append(erro)
        return
    layout_gravavel = True
    try:
        titulos = list(wb.sheetnames)
        for chave, (nome_aba, _) in m.DESTINOS.items():
            nomes_aceitos = {normalizar(nome) for nome in m.ALIAS_ABA_DESTINO[chave]}
            correspondencias = [titulo for titulo in titulos if normalizar(titulo) in nomes_aceitos]
            if not correspondencias:
                aliases = " / ".join(m.ALIAS_ABA_DESTINO[chave])
                v.erros.append(f"Relatório: nenhuma aba correspondente a '{nome_aba}' foi encontrada "
                               f"(aceitos: {aliases}).")
                layout_gravavel = False
                continue
            if len(correspondencias) > 1:
                v.erros.append(f"Relatório: mais de uma aba corresponde ao destino '{nome_aba}': "
                               f"{', '.join(correspondencias)}.")
                layout_gravavel = False
                continue

            titulo = correspondencias[0]
            ws = wb[titulo]
            tabela, linha, colunas, faltantes, ambiguidade = _localizar_cabecalho_xlsx(ws, chave)
            if linha is None:
                detalhe = (f" ({ambiguidade})" if ambiguidade else
                           f"; campos mínimos ausentes: {', '.join(faltantes)}")
                v.erros.append(f"Relatório, aba '{titulo}': cabeçalho não reconhecido{detalhe}.")
                layout_gravavel = False
                continue

            v.destinos[chave] = DestinoInfo(
                aba=titulo, tabela=tabela, linha_cabecalho=linha, colunas=colunas,
                primeira_linha_livre=_primeira_linha_livre(ws, linha, colunas),
                programas=_programas_planilha(ws, linha, colunas),
            )
            desconhecidas = [nome for nome in colunas if m.campo_gravacao(chave, nome) is None]
            if desconhecidas:
                v.avisos.append(
                    f"Relatório, aba '{titulo}': coluna(s) sem regra de mapeamento serão deixadas "
                    f"em branco: {', '.join(desconhecidas)}.")
            if not tabela:
                v.avisos.append(f"Relatório, aba '{titulo}': cabeçalho encontrado na linha {linha}, "
                                "mas sem tabela do Excel associada.")
    except Exception as exc:
        v.erros.append(f"Relatório de Qualidade: falha ao ler a estrutura XLSX "
                       f"({type(exc).__name__}: {exc}).")
        layout_gravavel = False
    finally:
        wb.close()
    v.gravacao_suportada = layout_gravavel and not v.erros


def validar_relatorio_leitura(caminho, v: Validacao):
    """Valida abas e cabeçalhos para leitura/simulação nos modelos fornecidos."""
    erro = _checar_arquivo(caminho, "Relatório de Qualidade", (".xlsx", ".xlsm", ".xlsb"))
    if erro:
        v.erros.append(erro)
        v.gravacao_suportada = False
        return

    # A gravação XML preservadora é restrita ao formato XLSX. Para esse formato,
    # coletamos também tabelas e todas as colunas reais com openpyxl, sem salvar.
    if Path(caminho).suffix.lower() == ".xlsx":
        _validar_relatorio_xlsx(caminho, v)
        return

    v.gravacao_suportada = False
    try:
        workbook = abrir_excel(caminho)
    except PermissionError:
        v.erros.append("Relatório de Qualidade: sem permissão de leitura. Verifique se o arquivo está bloqueado.")
        v.gravacao_suportada = False
        return
    except Exception as exc:
        v.erros.append(f"Relatório de Qualidade: não foi possível abrir o arquivo "
                       f"({type(exc).__name__}: {exc}).")
        v.gravacao_suportada = False
        return

    layout_gravavel = False
    try:
        titulos = list(workbook.sheet_names)
        for chave, (nome_aba, colunas_esperadas) in m.DESTINOS.items():
            nomes_aceitos = {normalizar(nome) for nome in m.ALIAS_ABA_DESTINO[chave]}
            correspondencias = [titulo for titulo in titulos if normalizar(titulo) in nomes_aceitos]
            if not correspondencias:
                aliases = " / ".join(m.ALIAS_ABA_DESTINO[chave])
                v.erros.append(f"Relatório: nenhuma aba correspondente a '{nome_aba}' foi encontrada "
                               f"(aceitos: {aliases}).")
                layout_gravavel = False
                continue
            if len(correspondencias) > 1:
                v.erros.append(f"Relatório: mais de uma aba corresponde ao destino '{nome_aba}': "
                               f"{', '.join(correspondencias)}.")
                layout_gravavel = False
                continue

            titulo = correspondencias[0]
            dataframe = ler_aba(workbook, titulo)
            linha, colunas_leitura, faltantes = _cabecalho_relatorio_leitura(dataframe, chave)
            if linha is None:
                v.erros.append(f"Relatório, aba '{titulo}': não foi possível identificar o cabeçalho; "
                               f"campos mínimos ausentes: {', '.join(faltantes)}.")
                layout_gravavel = False
                continue

            # XLSB/XLSM permanecem somente para leitura e simulação. Não há
            # conversão automática de um modelo binário durante a gravação.
            v.destinos[chave] = DestinoInfo(
                aba=titulo,
                tabela="",
                linha_cabecalho=linha,
                colunas=colunas_leitura,
                primeira_linha_livre=_primeira_linha_livre_dataframe(dataframe, linha),
                programas=_programas_dataframe(dataframe, linha, colunas_leitura),
            )
    except Exception as exc:
        v.erros.append(f"Relatório de Qualidade: falha ao ler as abas ({type(exc).__name__}: {exc}).")
        layout_gravavel = False
    finally:
        workbook.close()

    if not v.gravacao_suportada:
        if Path(caminho).suffix.lower() == ".xlsb":
            v.avisos.append("O relatório .xlsb pode ser lido e simulado, mas deve ser salvo como "
                            ".xlsx no Excel antes da gravação.")
        else:
            v.avisos.append("Este formato pode ser lido e simulado, mas a gravação requer um "
                            "relatório .xlsx.")


# -------------------------------------------------------------------- origem
def _mapear_origem(linhas, chave):
    """Escolhe a linha de cabeçalho pelos nomes. Devolve (linha, {campo: idx}, faltantes)."""
    obrigatorios = m.OBRIGATORIOS[chave]
    melhor = (-1, None, {}, list(obrigatorios))
    for num, valores in linhas:
        cab = {}
        for idx, valor in enumerate(valores):
            n = normalizar(valor)
            if n and n not in cab:
                cab[n] = idx
        encontrados = {}
        for campo in m.campos_da_aba(chave):
            for alias in m.CAMPOS_ORIGEM[campo]:
                if alias in cab:
                    encontrados[campo] = cab[alias]
                    break
        faltantes = [c for c in obrigatorios if c not in encontrados]
        if not faltantes:
            return num, encontrados, []
        pontos = len(obrigatorios) - len(faltantes)
        if pontos > melhor[0]:
            melhor = (pontos, num, encontrados, faltantes)
    return melhor[1], {}, melhor[3]


def validar_origem(caminho, v: Validacao):
    erro = _checar_arquivo(caminho, "ACIONAMENTOS", (".xlsx", ".xlsm", ".xlsb"))
    if erro:
        v.erros.append(erro)
        return
    try:
        workbook = abrir_excel(caminho)
    except PermissionError:
        v.erros.append("ACIONAMENTOS: sem permissão de leitura. Verifique se o arquivo está bloqueado.")
        return
    except Exception as exc:
        v.erros.append(f"ACIONAMENTOS: não foi possível abrir o arquivo "
                       f"({type(exc).__name__}: {exc}).")
        return

    presentes = set()
    try:
        for titulo in workbook.sheet_names:
            chave = m.chave_aba_origem(titulo)
            if not chave:
                continue
            presentes.add(chave)
            dataframe = ler_aba(workbook, titulo, nrows=10)
            linhas = list(enumerate(linhas_dataframe(dataframe), 1))
            linha, campos, faltantes = _mapear_origem(linhas, chave)
            if faltantes:
                v.erros.append(f"ACIONAMENTOS, aba '{titulo}': colunas obrigatórias não "
                               f"encontradas: {', '.join(_rotulo_campo(c) for c in faltantes)}.")
            else:
                v.origens[chave] = OrigemInfo(titulo, linha, campos)
    except Exception as exc:
        v.erros.append(f"ACIONAMENTOS: falha ao ler as abas ({type(exc).__name__}: {exc}).")
    finally:
        workbook.close()

    if not presentes:
        v.erros.append("ACIONAMENTOS: nenhuma das abas esperadas foi encontrada "
                       f"({', '.join(m.ABAS_ORIGEM.values())}).")
    for chave, nome in m.ABAS_ORIGEM_ESPERADAS.items():
        if chave not in presentes and presentes:
            v.avisos.append(f"ACIONAMENTOS: aba '{nome}' não encontrada; nada será importado dela.")


def _rotulo_campo(campo):
    return m.CAMPOS_ORIGEM[campo][0].title() + f" (campo '{campo}')"


# ------------------------------------------------------------------ conjunto
def validar(caminho_relatorio, caminho_origem, caminho_saida=None, *, somente_leitura=False) -> Validacao:
    v = Validacao()
    if somente_leitura:
        validar_relatorio_leitura(caminho_relatorio, v)
    else:
        validar_relatorio(caminho_relatorio, v)
    validar_origem(caminho_origem, v)
    if caminho_saida and not somente_leitura:
        saida = Path(caminho_saida).resolve()
        if saida.suffix.lower() != ".xlsx":
            v.erros.append("Arquivo de saída: use a extensão .xlsx.")
        for rotulo, orig in (("Relatório", caminho_relatorio), ("ACIONAMENTOS", caminho_origem)):
            if orig and saida == Path(orig).resolve():
                v.erros.append(f"Arquivo de saída: não pode ser o mesmo arquivo de {rotulo} "
                               "(o original deve permanecer intacto).")
        if saida.exists():
            v.avisos.append("Arquivo de saída já existe e será sobrescrito somente se você confirmar.")
    return v
