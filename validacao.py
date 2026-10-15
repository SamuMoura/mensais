"""Validação dos arquivos ANTES de qualquer processamento.

Nada aqui altera arquivos: os arquivos são apenas abertos para leitura.
"""
import warnings
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries

import mapeamento as m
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
    erro = _checar_arquivo(caminho, "ACIONAMENTOS", (".xlsx", ".xlsm"))
    if erro:
        v.erros.append(erro)
        return
    wb, erro = _abrir(caminho, "ACIONAMENTOS", read_only=True, data_only=True)
    if erro:
        v.erros.append(erro)
        return

    presentes = set()
    for ws in wb.worksheets:
        chave = m.chave_aba_origem(ws.title)
        if not chave:
            continue
        presentes.add(chave)
        linhas = [(n, row) for n, row in
                  enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), 1)]
        linha, campos, faltantes = _mapear_origem(linhas, chave)
        if faltantes:
            v.erros.append(f"ACIONAMENTOS, aba '{ws.title}': colunas obrigatórias não "
                           f"encontradas: {', '.join(_rotulo_campo(c) for c in faltantes)}.")
        else:
            v.origens[chave] = OrigemInfo(ws.title, linha, campos)
    wb.close()

    if not presentes:
        v.erros.append("ACIONAMENTOS: nenhuma das abas esperadas foi encontrada "
                       f"({', '.join(m.ABAS_ORIGEM.values())}).")
    for chave, nome in m.ABAS_ORIGEM_ESPERADAS.items():
        if chave not in presentes and presentes:
            v.avisos.append(f"ACIONAMENTOS: aba '{nome}' não encontrada; nada será importado dela.")


def _rotulo_campo(campo):
    return m.CAMPOS_ORIGEM[campo][0].title() + f" (campo '{campo}')"


# ------------------------------------------------------------------ conjunto
def validar(caminho_relatorio, caminho_origem, caminho_saida=None) -> Validacao:
    v = Validacao()
    validar_relatorio(caminho_relatorio, v)
    validar_origem(caminho_origem, v)
    if caminho_saida:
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
