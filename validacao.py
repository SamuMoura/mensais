"""Validação dos arquivos ANTES de qualquer processamento.

Nada aqui altera arquivos: os arquivos são apenas abertos para leitura.
"""
import hashlib
import posixpath
from xml.etree import ElementTree as ET
from zipfile import ZipFile
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl.utils.cell import column_index_from_string, range_boundaries

import mapeamento as m
from conversao import conversao_xlsb_disponivel
from ooxml import _NS_MAIN, _NS_REL_DOC, _NS_REL_PKG, _caminho_relacionado, _q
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
    assinaturas_entrada: tuple = ()                 # caminhos/metadados/SHA-256 dos dois arquivos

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


def _assinatura_arquivo(caminho):
    """Assina um arquivo em blocos, sem carregá-lo inteiro na memória."""
    try:
        arquivo = Path(caminho).expanduser().resolve(strict=True)
        if not arquivo.is_file():
            return None
        antes = arquivo.stat()
        digest = hashlib.sha256()
        with arquivo.open("rb") as fluxo:
            for bloco in iter(lambda: fluxo.read(1024 * 1024), b""):
                digest.update(bloco)
        depois = arquivo.stat()
        identidade_antes = (antes.st_dev, antes.st_ino, antes.st_size, antes.st_mtime_ns)
        identidade_depois = (depois.st_dev, depois.st_ino, depois.st_size, depois.st_mtime_ns)
        if identidade_antes != identidade_depois:
            return None
        return (str(arquivo), *identidade_depois, digest.hexdigest())
    except (OSError, RuntimeError, ValueError):
        return None


def assinaturas_arquivos(caminho_relatorio, caminho_origem):
    """Retorna fingerprints completos, com uso de memória constante."""
    return (_assinatura_arquivo(caminho_relatorio), _assinatura_arquivo(caminho_origem))


def _metadados_arquivo(caminho):
    """Assinatura sem o SHA-256 (caminho, dispositivo, inode, tamanho e modificação)."""
    try:
        arquivo = Path(caminho).expanduser().resolve(strict=True)
        stat = arquivo.stat()
        return (str(arquivo), stat.st_dev, stat.st_ino, stat.st_size, stat.st_mtime_ns)
    except (OSError, RuntimeError, ValueError):
        return None


def entradas_inalteradas(validacao, caminho_relatorio, caminho_origem, *, completa=True):
    """Confirma que o snapshot validado ainda corresponde às entradas.

    completa=False compara só os metadados, sem reler os arquivos. Serve para
    checagens intermediárias; antes de publicar a saída, use sempre a completa.
    """
    if validacao is None or len(validacao.assinaturas_entrada) != 2:
        return False
    if not completa:
        return all(
            assinatura is not None and _metadados_arquivo(caminho) == assinatura[:-1]
            for caminho, assinatura in zip((caminho_relatorio, caminho_origem),
                                           validacao.assinaturas_entrada))
    atuais = assinaturas_arquivos(caminho_relatorio, caminho_origem)
    return all(atuais) and atuais == validacao.assinaturas_entrada


# ----------------------------------------------------------------- relatório
def validar_relatorio(caminho, v: Validacao):
    erro = _checar_arquivo(caminho, "Relatório de Qualidade", (".xlsx", ".xlsm"), dica_xlsb=True)
    if erro:
        v.erros.append(erro)
        return
    _validar_relatorio_xlsx(caminho, v, somente_leitura=False)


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


def _primeira_linha_livre_dataframe(dataframe, linha_cabecalho, colunas=None):
    """Acha a última linha com conteúdo no DataFrame, sem visitar a área formatada vazia.

    ``linha_cabecalho`` e os índices em ``colunas`` são 1-based, como no Excel.
    Se ``colunas`` for omitido, considera todas as colunas lidas (comportamento dos
    modelos XLSB/XLSM). Para XLSX, Calamine omite a cauda que contém apenas estilos.
    """
    indices = (sorted({n - 1 for n in colunas.values()}) if colunas
               else list(range(dataframe.shape[1])))
    ultima = linha_cabecalho
    for indice in range(linha_cabecalho, len(dataframe)):
        linha = dataframe.iloc[indice]
        if any(not vazio(valor_python(linha.iloc[col])) for col in indices if col < len(linha)):
            ultima = indice + 1  # índice zero-based -> linha Excel
    return ultima + 1


def _programas_dataframe(dataframe, linha_cabecalho, colunas):
    coluna = next((indice for nome, indice in colunas.items()
                   if normalizar(nome) in {"programa", "plano"}), None)
    if not coluna:
        return frozenset()
    valores = (normalizar(valor_python(dataframe.iat[indice, coluna - 1]))
               for indice in range(linha_cabecalho, len(dataframe)))
    return frozenset(valor for valor in valores if valor)


def _tabelas_por_aba_xlsx(caminho):
    """Lê apenas workbook.xml e os pequenos XMLs de tabela; não abre células do livro."""
    por_aba = {}
    with ZipFile(caminho, "r") as pacote:
        workbook = ET.fromstring(pacote.read("xl/workbook.xml"))
        rels = ET.fromstring(pacote.read("xl/_rels/workbook.xml.rels"))
        relacoes = {rel.get("Id"): rel.get("Target")
                    for rel in rels.findall(_q(_NS_REL_PKG, "Relationship"))}
        sheets = workbook.find(_q(_NS_MAIN, "sheets"))
        for sheet in sheets.findall(_q(_NS_MAIN, "sheet")):
            nome = sheet.get("name", "")
            rid = sheet.get(_q(_NS_REL_DOC, "id"))
            target = relacoes.get(rid)
            if not target:
                por_aba[nome] = {"caminho": "", "tabelas": []}
                continue
            caminho_planilha = _caminho_relacionado("xl/workbook.xml", target)
            rel_path = posixpath.join(
                posixpath.dirname(caminho_planilha), "_rels",
                posixpath.basename(caminho_planilha) + ".rels",
            )
            tabelas = []
            if rel_path in pacote.namelist():
                rels_aba = ET.fromstring(pacote.read(rel_path))
                for rel in rels_aba.findall(_q(_NS_REL_PKG, "Relationship")):
                    if not (rel.get("Type") or "").endswith("/table"):
                        continue
                    caminho_tabela = _caminho_relacionado(caminho_planilha, rel.get("Target", ""))
                    if caminho_tabela not in pacote.namelist():
                        continue
                    root = ET.fromstring(pacote.read(caminho_tabela))
                    ref = root.get("ref")
                    nome_tabela = root.get("displayName") or root.get("name") or ""
                    if ref:
                        tabelas.append((nome_tabela, ref))
            por_aba[nome] = {"caminho": caminho_planilha, "tabelas": tabelas}
    return por_aba


def _ultima_formula_ate_linha(caminho, caminho_aba, colunas, linha_limite, linha_inicio):
    """Procura fórmulas por streaming XML, limitando-se às colunas/dados reais.

    O corte em ``linha_limite`` (última linha de valor ou fim da tabela) evita percorrer
    a cauda de centenas de milhares de linhas vazias que contém somente formatação.
    """
    if not caminho_aba or not colunas or linha_limite < linha_inicio:
        return 0
    indices = {n for n in colunas.values()}
    ultima = 0
    with ZipFile(caminho, "r") as pacote, pacote.open(caminho_aba) as fluxo:
        pilha = []
        for evento, elemento in ET.iterparse(fluxo, events=("start", "end")):
            if evento == "start":
                pilha.append(elemento)
                continue
            if elemento.tag == _q(_NS_MAIN, "row"):
                numero = elemento.get("r", "")
                if numero.isdigit():
                    numero = int(numero)
                    if numero > linha_limite:
                        break
                    if numero >= linha_inicio:
                        for celula in elemento.findall(_q(_NS_MAIN, "c")):
                            if celula.find(_q(_NS_MAIN, "f")) is None:
                                continue
                            letras = "".join(ch for ch in celula.get("r", "") if ch.isalpha())
                            if letras and column_index_from_string(letras) in indices:
                                ultima = max(ultima, numero)
                if len(pilha) > 1:
                    pilha[-2].remove(elemento)
                elemento.clear()
            pilha.pop()
    return ultima


def _localizar_cabecalho_dataframe(dataframe, chave, tabelas, *, somente_leitura):
    """Localiza o cabeçalho e suas colunas usando linhas efetivas de Calamine."""
    if somente_leitura:
        esperadas = m.ESQUEMA_LEITURA_DESTINO[chave]
    else:
        esperadas = {
            coluna: m.ALIAS_DESTINO.get(coluna, (coluna,))
            for coluna in m.DESTINOS[chave][1]
        }

    tabelas_por_linha = {}
    for nome, ref in tabelas:
        min_col, min_row, max_col, _ = range_boundaries(ref)
        tabelas_por_linha.setdefault(min_row, (nome, min_col, max_col))
    linhas = list(tabelas_por_linha)
    linhas.extend(n for n in range(1, min(len(dataframe), LINHAS_BUSCA_CABECALHO) + 1)
                  if n not in tabelas_por_linha)

    melhor = (-1, None, {}, list(esperadas), "")
    for linha in linhas:
        if linha < 1 or linha > len(dataframe):
            continue
        tabela, min_col, max_col = tabelas_por_linha.get(
            linha, ("", 1, max(1, dataframe.shape[1])))
        valores = dataframe.iloc[linha - 1].tolist()
        cabecalhos = {}
        duplicados = set()
        for coluna in range(min_col, max_col + 1):
            indice = coluna - 1
            valor = valor_python(valores[indice]) if indice < len(valores) else None
            nome = normalizar(valor)
            if not nome:
                continue
            if nome in cabecalhos:
                duplicados.add(nome)
                if not somente_leitura:
                    cabecalhos[nome] = (str(valor).strip(), coluna)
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
        if not faltantes:
            if somente_leitura and duplicados:
                return "", None, {}, [], f"cabeçalhos duplicados: {', '.join(sorted(duplicados))}"
            if somente_leitura:
                colunas = {nome: coluna for nome, coluna in cabecalhos.values()}
            else:
                colunas = encontrados
            return tabela, linha, colunas, [], ""
        pontos = len(encontrados)
        if pontos > melhor[0]:
            melhor = (pontos, linha, encontrados, faltantes, tabela)
    return "", None, {}, melhor[3], ""


def _online_opcional_para_modelo(caminho, titulos=()):
    """O Topmed não tem aba Online porque usa serviço próprio de telemedicina."""
    if "topmed" in normalizar(Path(caminho).stem):
        return True
    nomes = {normalizar(titulo) for titulo in titulos}
    return {"detalhado geral", "agendamentos e orcamentos"} <= nomes


def _validar_relatorio_xlsx(caminho, v, *, somente_leitura=True):
    """Valida XLSX/XLSM sem materializar células de formatação residual.

    Calamine fornece as células efetivas; os nomes/referências de tabelas vêm dos
    pequenos XMLs de metadados do pacote. O arquivo nunca é salvo nem limpo.
    """
    extensao = Path(caminho).suffix.lower()
    try:
        tabelas_aba = _tabelas_por_aba_xlsx(caminho)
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

    layout_gravavel = extensao == ".xlsx"
    try:
        titulos = list(workbook.sheet_names)
        for chave, (nome_aba, _) in m.DESTINOS.items():
            if somente_leitura:
                nomes_aceitos = {normalizar(nome) for nome in m.ALIAS_ABA_DESTINO[chave]}
                correspondencias = [titulo for titulo in titulos
                                    if normalizar(titulo) in nomes_aceitos]
            else:
                correspondencias = [titulo for titulo in titulos
                                    if normalizar(titulo) == normalizar(nome_aba)]
            if not correspondencias:
                if chave == "CONTATOS_ATIVOS":
                    v.avisos.append(
                        "Relatório: a aba 'Contatos Ativos' não foi encontrada; "
                        "a simulação verificará se há registros que dependam desse destino."
                    )
                    continue
                if chave == "ONLINE" and _online_opcional_para_modelo(caminho, titulos):
                    v.avisos.append(
                        "Relatório Topmed: a aba de Consultas Online não se aplica ao modelo "
                        "de telemedicina próprio; a simulação bloqueará se encontrar registros Online."
                    )
                    continue
                if somente_leitura:
                    aliases = " / ".join(m.ALIAS_ABA_DESTINO[chave])
                    v.erros.append(f"Relatório: nenhuma aba correspondente a '{nome_aba}' foi encontrada "
                                   f"(aceitos: {aliases}).")
                else:
                    v.erros.append(f"Relatório: aba '{nome_aba}' não encontrada.")
                layout_gravavel = False
                continue
            if len(correspondencias) > 1:
                v.erros.append(f"Relatório: mais de uma aba corresponde ao destino '{nome_aba}': "
                               f"{', '.join(correspondencias)}.")
                layout_gravavel = False
                continue

            titulo = correspondencias[0]
            dataframe = ler_aba(workbook, titulo)
            metadados_aba = tabelas_aba.get(titulo, {})
            tabelas = metadados_aba.get("tabelas", ())
            tabela, linha, colunas, faltantes, ambiguidade = _localizar_cabecalho_dataframe(
                dataframe, chave, tabelas, somente_leitura=somente_leitura)
            if linha is None:
                layout_gravavel = False
                if somente_leitura:
                    detalhe = (f" ({ambiguidade})" if ambiguidade else
                               f"; campos mínimos ausentes: {', '.join(faltantes)}")
                    v.erros.append(f"Relatório, aba '{titulo}': cabeçalho não reconhecido{detalhe}.")
                else:
                    v.erros.append(f"Relatório, aba '{nome_aba}': colunas obrigatórias não encontradas: "
                                   f"{', '.join(faltantes)}.")
                continue

            primeira_livre = _primeira_linha_livre_dataframe(dataframe, linha, colunas)
            fim_tabela = max((range_boundaries(ref)[3] for nome, ref in tabelas
                              if nome == tabela), default=0)
            limite_formula = max(primeira_livre - 1, fim_tabela)
            ultima_formula = _ultima_formula_ate_linha(
                caminho, metadados_aba.get("caminho", ""), colunas,
                limite_formula, linha + 1)
            primeira_livre = max(primeira_livre, ultima_formula + 1)
            v.destinos[chave] = DestinoInfo(
                aba=titulo,
                tabela=tabela,
                linha_cabecalho=linha,
                colunas=colunas,
                primeira_linha_livre=primeira_livre,
                programas=_programas_dataframe(dataframe, linha, colunas),
            )
            if somente_leitura:
                desconhecidas = [nome for nome in colunas if m.campo_gravacao(chave, nome) is None]
                if desconhecidas:
                    v.avisos.append(
                        f"Relatório, aba '{titulo}': coluna(s) sem regra de mapeamento serão deixadas "
                        f"em branco: {', '.join(desconhecidas)}.")
            if not tabela:
                v.avisos.append(f"Relatório, aba '{titulo}': cabeçalho encontrado na linha {linha}, "
                                "mas sem tabela do Excel associada.")
    except Exception as exc:
        v.erros.append(f"Relatório de Qualidade: falha ao ler as abas ({type(exc).__name__}: {exc}).")
        layout_gravavel = False
    finally:
        workbook.close()

    v.gravacao_suportada = layout_gravavel and not v.erros
    if extensao != ".xlsx":
        v.gravacao_suportada = False
        v.avisos.append("Este formato pode ser lido e simulado, mas a gravação requer um relatório .xlsx.")


def validar_relatorio_leitura(caminho, v: Validacao):
    """Valida abas e cabeçalhos para leitura/simulação nos modelos fornecidos."""
    erro = _checar_arquivo(caminho, "Relatório de Qualidade", (".xlsx", ".xlsm", ".xlsb"))
    if erro:
        v.erros.append(erro)
        v.gravacao_suportada = False
        return

    # XLSX/XLSM são lidos com Calamine e metadados OOXML; XLSB permanece no
    # caminho Calamine abaixo, somente para leitura/simulação.
    if Path(caminho).suffix.lower() in (".xlsx", ".xlsm"):
        _validar_relatorio_xlsx(caminho, v, somente_leitura=True)
        return

    v.gravacao_suportada = conversao_xlsb_disponivel()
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

    try:
        titulos = list(workbook.sheet_names)
        for chave, (nome_aba, colunas_esperadas) in m.DESTINOS.items():
            nomes_aceitos = {normalizar(nome) for nome in m.ALIAS_ABA_DESTINO[chave]}
            correspondencias = [titulo for titulo in titulos if normalizar(titulo) in nomes_aceitos]
            if not correspondencias:
                if chave == "CONTATOS_ATIVOS":
                    v.avisos.append(
                        "Relatório: a aba 'Contatos Ativos' não foi encontrada; "
                        "a simulação verificará se há registros que dependam desse destino."
                    )
                    continue
                if chave == "ONLINE" and _online_opcional_para_modelo(caminho, titulos):
                    v.avisos.append(
                        "Relatório Topmed: a aba de Consultas Online não se aplica ao modelo "
                        "de telemedicina próprio; a simulação bloqueará se encontrar registros Online."
                    )
                    continue
                aliases = " / ".join(m.ALIAS_ABA_DESTINO[chave])
                v.erros.append(f"Relatório: nenhuma aba correspondente a '{nome_aba}' foi encontrada "
                               f"(aceitos: {aliases}).")
                continue
            if len(correspondencias) > 1:
                v.erros.append(f"Relatório: mais de uma aba corresponde ao destino '{nome_aba}': "
                               f"{', '.join(correspondencias)}.")
                continue

            titulo = correspondencias[0]
            dataframe = ler_aba(workbook, titulo)
            linha, colunas_leitura, faltantes = _cabecalho_relatorio_leitura(dataframe, chave)
            if linha is None:
                v.erros.append(f"Relatório, aba '{titulo}': não foi possível identificar o cabeçalho; "
                               f"campos mínimos ausentes: {', '.join(faltantes)}.")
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
    finally:
        workbook.close()

    if not v.gravacao_suportada:
        if Path(caminho).suffix.lower() == ".xlsb":
            v.avisos.append("O relatório .xlsb pode ser lido e simulado, mas a gravação requer "
                            "LibreOffice para criar uma cópia temporária .xlsx ou uma conversão "
                            "manual do modelo.")
        else:
            v.avisos.append("Este formato pode ser lido e simulado, mas a gravação requer um "
                            "relatório .xlsx.")
    elif Path(caminho).suffix.lower() == ".xlsb":
        v.avisos.append("O relatório .xlsb será convertido apenas em uma cópia temporária .xlsx "
                        "durante a gravação; o arquivo de entrada permanecerá intacto.")


# -------------------------------------------------------------------- origem
def _mapear_origem(linhas, chave):
    """Escolhe a linha de cabeçalho pelos nomes. Devolve (linha, {campo: idx}, faltantes)."""
    obrigatorios = m.OBRIGATORIOS[chave]
    melhor = (-1, None, {}, list(obrigatorios))
    for num, valores in linhas:
        cab = {}
        for idx, valor in enumerate(valores):
            n = m.normalizar_cabecalho(valor)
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
    assinaturas_antes = assinaturas_arquivos(caminho_relatorio, caminho_origem)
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
    assinaturas_depois = assinaturas_arquivos(caminho_relatorio, caminho_origem)
    if all(assinaturas_antes) and all(assinaturas_depois):
        if assinaturas_antes != assinaturas_depois:
            v.erros.append("Um arquivo de entrada foi alterado durante a validação. Tente novamente.")
        else:
            v.assinaturas_entrada = assinaturas_depois
    return v
