"""Importação dedicada de reembolsos da Assistência Pet.

A fonte é a exportação mensal Análises Sinistros, filtrada por Dt Pagto.
O relatório original nunca é alterado: a gravação cria uma cópia XLSX e
escreve PET <CLIENTE> como programa provisório, com aviso no relatório para revisão.
"""
from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
import hashlib
import os
import posixpath
import tempfile
import warnings
from zipfile import BadZipFile, ZipFile, ZIP_DEFLATED

from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel

from conversao import converter_xlsb_para_xlsx, diretorio_temporario
from gravacao import (
    _aplicar_updates_xml, _atualizar_planilha_em_fluxo, _forcar_recalculo,
    _mapear_abas, _preparar_estilos_data,
)
from ooxml import _NS_REL_PKG, _caminho_relacionado, _q, _xml_ler
from texto import normalizar
from validacao import DestinoInfo

ABA_DESTINO = "Reembolsos Pet"
PROGRAMA_PADRAO = "PET LEBES"
AVISO_PROGRAMA = (
    "ATENÇÃO — Programa preenchido como PET LEBES (padrão provisório). "
    "O agente deve conferir e corrigir o plano de cada registro no sistema antes de finalizar."
)


def _programa_pet(cliente_nome=None):
    """Formata o programa provisório com o cliente selecionado."""
    nome = " ".join(str(cliente_nome or "LEBES").split()).strip()
    return f"PET {nome.upper()}" if nome else PROGRAMA_PADRAO


def _aviso_programa(programa):
    return (
        f"ATENÇÃO — Programa preenchido como {programa} (padrão provisório). "
        "O agente deve conferir e corrigir o plano de cada registro no sistema antes de finalizar."
    )
COLUNAS_DESTINO = (
    "Data", "Programa", "Nome", "CPF", "Consulta", "Consulta Especialista",
    "Procedimentos Ambulatoriais", "Exame", "Cirurgia", "Internação",
)
CATEGORIAS_ORIGEM = {
    "Consulta": ("Consulta",),
    "Consulta Especialista": ("Consulta Especialista",),
    "Procedimentos Ambulatoriais": ("Proced.Ambulatoriais", "Procedimentos Ambulatoriais"),
    "Exame": ("Exame",),
    "Cirurgia": ("Cirurgia",),
    "Internação": ("Internação", "Internacao"),
}
CAMPOS_ORIGEM = {
    "sinistro": ("Sinistro", "Nº Sinistro", "Numero Sinistro"),
    "data_pagamento": ("Dt Pagto", "Data Pagamento", "Data de Pagamento"),
    "nome": ("Sinistrado", "Beneficiário", "Beneficiario"),
    "cpf": ("CPF",),
}


@dataclass
class RegistroPet:
    campos: dict
    sinistro: str
    linha_origem: int


@dataclass
class PlanoPet:
    competencia: tuple[int, int]
    registros: list[RegistroPet]
    contagens_categorias: dict[str, int] = field(default_factory=dict)
    ignorados_sem_id: int = 0
    ignorados_data_invalida: int = 0
    existentes_na_competencia: int = 0
    avisos: list[str] = field(default_factory=list)

    @property
    def total(self):
        return len(self.registros)


class ErroRelatorioPet(ValueError):
    """Erro controlado de validação ou gravação da rotina Lebes Pet."""


def _assinatura(caminho):
    p = Path(caminho).expanduser().resolve(strict=True)
    stat = p.stat()
    h = hashlib.sha256()
    with p.open("rb") as f:
        for bloco in iter(lambda: f.read(1024 * 1024), b""):
            h.update(bloco)
    stat_depois = p.stat()
    if (stat.st_size, stat.st_mtime_ns) != (stat_depois.st_size, stat_depois.st_mtime_ns):
        raise ErroRelatorioPet(f"O arquivo foi alterado durante a leitura: {p.name}.")
    return (str(p), stat_depois.st_size, stat_depois.st_mtime_ns, h.hexdigest())


def assinaturas_arquivos(caminho_relatorio, caminho_base):
    return (_assinatura(caminho_relatorio), _assinatura(caminho_base))


def _data_excel(valor, epoch=None):
    if isinstance(valor, datetime):
        return valor
    if isinstance(valor, date):
        return datetime(valor.year, valor.month, valor.day)
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        try:
            convertido = from_excel(valor, epoch=epoch) if epoch is not None else from_excel(valor)
            if isinstance(convertido, datetime):
                return convertido
            if isinstance(convertido, date):
                return datetime(convertido.year, convertido.month, convertido.day)
        except (TypeError, ValueError, OverflowError):
            return None
    if isinstance(valor, str):
        texto = valor.strip()
        for formato in (
            "%d/%m/%Y", "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M",
            "%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S",
            "%d-%m-%Y", "%m/%d/%Y",
        ):
            try:
                return datetime.strptime(texto, formato)
            except ValueError:
                pass
        try:
            return datetime.fromisoformat(texto)
        except ValueError:
            return None
    return None


def _cabecalho(ws, obrigatorios, limite=35):
    obrigatorios_norm = {normalizar(campo): campo for campo in obrigatorios}
    for linha in range(1, min(ws.max_row or 0, limite) + 1):
        encontrados = {}
        for coluna in range(1, (ws.max_column or 0) + 1):
            valor = ws.cell(linha, coluna).value
            chave = normalizar(valor)
            if chave and chave not in encontrados:
                encontrados[chave] = coluna
        mapeado = {}
        for canonical, aliases in obrigatorios.items():
            for alias in aliases:
                idx = encontrados.get(normalizar(alias))
                if idx:
                    mapeado[canonical] = idx
                    break
        if len(mapeado) == len(obrigatorios_norm):
            return linha, mapeado
    return None, {}


def _ler_fonte(caminho_base):
    caminho = Path(caminho_base).expanduser()
    if caminho.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ErroRelatorioPet("A base de sinistros deve estar em .xlsx ou .xlsm.")
    try:
        wb = load_workbook(caminho, read_only=True, data_only=True)
    except Exception as exc:
        raise ErroRelatorioPet(f"Não foi possível abrir a base de sinistros: {type(exc).__name__}.") from exc
    try:
        achou = None
        for ws in wb.worksheets:
            linha, colunas = _cabecalho(ws, CAMPOS_ORIGEM)
            if linha:
                cabecalhos = {
                    normalizar(ws.cell(linha, coluna).value): coluna
                    for coluna in range(1, (ws.max_column or 0) + 1)
                    if ws.cell(linha, coluna).value not in (None, "")
                }
                for destino, aliases in CATEGORIAS_ORIGEM.items():
                    for alias in aliases:
                        indice = cabecalhos.get(normalizar(alias))
                        if indice:
                            colunas[alias] = indice
                            break
                achou = (ws, linha, colunas)
                break
        if achou is None:
            raise ErroRelatorioPet(
                "A fonte não corresponde à exportação Análises Sinistros: faltam cabeçalhos "
                "Sinistro, Dt Pagto, Sinistrado, CPF ou colunas das categorias de reembolso."
            )
        ws, linha_cabecalho, colunas = achou
        registros = []
        sem_id = 0
        data_invalida = 0
        campos_categorias = {}
        for destino, aliases in CATEGORIAS_ORIGEM.items():
            campos_categorias[destino] = next(
                (colunas[alias] for alias in aliases if alias in colunas), None)
        for numero, row in enumerate(
                ws.iter_rows(min_row=linha_cabecalho + 1, values_only=True),
                linha_cabecalho + 1):
            if not any(valor not in (None, "") for valor in row):
                continue
            idx_id = colunas["sinistro"] - 1
            sinistro = row[idx_id] if idx_id < len(row) else None
            if sinistro in (None, ""):
                sem_id += 1
                continue
            idx_data = colunas["data_pagamento"] - 1
            pagamento = row[idx_data] if idx_data < len(row) else None
            data = _data_excel(pagamento, wb.epoch)
            if data is None:
                data_invalida += 1
                continue
            def valor(campo):
                indice = colunas[campo] - 1
                return row[indice] if indice < len(row) else None
            cpf = valor("cpf")
            if isinstance(cpf, float) and cpf.is_integer():
                cpf = str(int(cpf))
            registro_campos = {
                "data": data,
                "programa": PROGRAMA_PADRAO,
                "nome": valor("nome"),
                "cpf": cpf,
            }
            for destino, indice in campos_categorias.items():
                registro_campos[normalizar(destino)] = (
                    row[indice - 1] if indice and indice - 1 < len(row) else None
                )
            registros.append(RegistroPet(
                campos=registro_campos,
                sinistro=str(sinistro).strip(),
                linha_origem=numero,
            ))
        if not registros:
            raise ErroRelatorioPet("A base não contém sinistros com identificador e data de pagamento válidos.")
        meses = Counter((r.campos["data"].year, r.campos["data"].month) for r in registros)
        return {
            "aba": ws.title,
            "linha_cabecalho": linha_cabecalho,
            "registros": registros,
            "meses": dict(meses),
            "sem_id": sem_id,
            "data_invalida": data_invalida,
            "categorias_presentes": {k: v is not None for k, v in campos_categorias.items()},
        }
    finally:
        wb.close()


def _headers_destino(caminho_relatorio):
    extensao = Path(caminho_relatorio).suffix.lower()
    if extensao not in {".xlsx", ".xlsm", ".xlsb"}:
        raise ErroRelatorioPet("O modelo deve estar em .xlsx, .xlsm ou .xlsb.")
    diretorio = None
    caminho_efetivo = Path(caminho_relatorio).expanduser().resolve()
    try:
        if extensao == ".xlsb":
            diretorio = diretorio_temporario()
            caminho_efetivo = converter_xlsb_para_xlsx(caminho_efetivo, diretorio.name)
        wb = load_workbook(caminho_efetivo, read_only=True, data_only=True)
        try:
            ws = next((s for s in wb.worksheets
                       if normalizar(s.title) == normalizar(ABA_DESTINO)), None)
            if ws is None:
                raise ErroRelatorioPet(f"A aba '{ABA_DESTINO}' não existe no relatório.")
            linha, colunas = _cabecalho(
                ws, {c: (c,) for c in COLUNAS_DESTINO}, limite=40)
            if not linha:
                raise ErroRelatorioPet(
                    f"Não foi encontrado o cabeçalho completo de '{ABA_DESTINO}'."
                )
            # Resolve a posição de todos os cabeçalhos exigidos na linha reconhecida.
            celulas = {normalizar(ws.cell(linha, c).value): c
                       for c in range(1, ws.max_column + 1)
                       if ws.cell(linha, c).value not in (None, "")}
            cols = {nome: celulas[normalizar(nome)] for nome in COLUNAS_DESTINO}
            mes_rows = Counter()
            ultima_linha = linha
            for numero, row in enumerate(ws.iter_rows(min_row=linha + 1, values_only=True), linha + 1):
                if not any(row[c - 1] not in (None, "") for c in cols.values() if c <= len(row)):
                    continue
                ultima_linha = numero
                data = _data_excel(row[cols["Data"] - 1], wb.epoch)
                if data:
                    mes_rows[(data.year, data.month)] += 1
            b3_vazio = ws["B3"].value in (None, "")
            return {
                "aba": ws.title, "linha_cabecalho": linha, "colunas": cols,
                "primeira_linha_livre": max(linha + 1, ultima_linha + 1),
                "linhas_existentes_por_competencia": dict(mes_rows),
                "total_existente": sum(mes_rows.values()),
                "b3_vazio": b3_vazio,
            }
        finally:
            wb.close()
    finally:
        if diretorio is not None:
            diretorio.cleanup()


def _preparar_modelo(caminho_relatorio, diretorio):
    p = Path(caminho_relatorio).expanduser().resolve()
    if p.suffix.lower() == ".xlsb":
        return converter_xlsb_para_xlsx(p, diretorio)
    return p


def validar_arquivos_lebes_pet(caminho_relatorio, caminho_base):
    relatorio = Path(caminho_relatorio).expanduser().resolve()
    base = Path(caminho_base).expanduser().resolve()
    if not relatorio.is_file() or not base.is_file():
        raise ErroRelatorioPet("Selecione o relatório de qualidade e a base mensal de sinistros.")
    if relatorio == base:
        raise ErroRelatorioPet("O modelo e a base de sinistros devem ser arquivos diferentes.")
    fonte = _ler_fonte(base)
    with tempfile.TemporaryDirectory(prefix="lebes_pet_validacao_") as td:
        modelo = _preparar_modelo(relatorio, td)
        destino = _headers_destino(modelo)
    meses = sorted(fonte["meses"])
    if not meses:
        raise ErroRelatorioPet("Nenhuma competência com data de pagamento foi encontrada.")
    avisos = []
    if fonte["sem_id"]:
        avisos.append(f"{fonte['sem_id']} linha(s) sem identificador de sinistro foram ignoradas.")
    if fonte["data_invalida"]:
        avisos.append(f"{fonte['data_invalida']} sinistro(s) com data de pagamento inválida foram ignorados.")
    categorias_ausentes = [k for k, presente in fonte["categorias_presentes"].items() if not presente]
    if categorias_ausentes:
        avisos.append("Categoria(s) ausente(s) na fonte e gravada(s) em branco: " + ", ".join(categorias_ausentes))
    categorias_por_competencia = {}
    for registro in fonte["registros"]:
        chave = (registro.campos["data"].year, registro.campos["data"].month)
        resumo = categorias_por_competencia.setdefault(chave, Counter())
        for categoria in CATEGORIAS_ORIGEM:
            if registro.campos.get(normalizar(categoria)) not in (None, ""):
                resumo[categoria] += 1
    return {
        "competencias": meses,
        "competencia_padrao": meses[-1],
        "quantidade_por_competencia": fonte["meses"],
        "categorias_por_competencia": {
            chave: dict(valores) for chave, valores in categorias_por_competencia.items()
        },
        "quantidade_fonte_valida": len(fonte["registros"]),
        "linhas_ignoradas_sem_id": fonte["sem_id"],
        "linhas_ignoradas_data_invalida": fonte["data_invalida"],
        "categorias_presentes": fonte["categorias_presentes"],
        "aba_fonte": fonte["aba"],
        "destino": destino,
        "avisos": avisos,
        "assinaturas": assinaturas_arquivos(relatorio, base),
        "caminho_relatorio": str(relatorio),
        "caminho_base": str(base),
    }


def competencias_lebes_pet(caminho_base):
    """Retorna competências únicas de Dt Pagto para seleção antes da validação geral."""
    fonte = _ler_fonte(caminho_base)
    return sorted(fonte["meses"])


def simular_lebes_pet(caminho_relatorio, caminho_base, competencia, *, info_prevalidada=None,
                      cliente_nome=None):
    info = info_prevalidada or validar_arquivos_lebes_pet(caminho_relatorio, caminho_base)
    caminhos = (str(Path(caminho_relatorio).expanduser().resolve()),
                str(Path(caminho_base).expanduser().resolve()))
    if caminhos != (info["caminho_relatorio"], info["caminho_base"]):
        raise ErroRelatorioPet("Os caminhos mudaram desde a validação. Valide novamente antes de simular.")
    if assinaturas_arquivos(caminho_relatorio, caminho_base) != info["assinaturas"]:
        raise ErroRelatorioPet("Um ou mais arquivos foram alterados após a validação. Valide novamente.")
    ano, mes = int(competencia[0]), int(competencia[1])
    if (ano, mes) not in info["competencias"]:
        raise ErroRelatorioPet("A competência escolhida não aparece nas datas de pagamento da base.")
    fonte = _ler_fonte(caminho_base)
    programa = _programa_pet(cliente_nome)
    registros = [r for r in fonte["registros"]
                 if (r.campos["data"].year, r.campos["data"].month) == (ano, mes)]
    for registro in registros:
        registro.campos["programa"] = programa
    existentes = info["destino"]["linhas_existentes_por_competencia"].get((ano, mes), 0)
    categorias = Counter()
    for registro in registros:
        for nome in CATEGORIAS_ORIGEM:
            if registro.campos.get(normalizar(nome)) not in (None, ""):
                categorias[nome] += 1
    avisos = list(info["avisos"])
    avisos.append(
        f"Programa será preenchido como '{programa}' em {len(registros)} registro(s); "
        "o agente deverá revisar e corrigir o plano no sistema."
    )
    if existentes:
        avisos.append(
            f"O destino já contém {existentes} registro(s) de {mes:02d}/{ano}. "
            "A gravação será bloqueada para evitar duplicidades."
        )
    return PlanoPet(
        competencia=(ano, mes), registros=registros,
        contagens_categorias=dict(categorias),
        ignorados_sem_id=fonte["sem_id"],
        ignorados_data_invalida=fonte["data_invalida"],
        existentes_na_competencia=existentes,
        avisos=avisos,
    )


def _tabela_da_aba(zipfile, caminho_planilha):
    caminho_rels = posixpath.join(
        posixpath.dirname(caminho_planilha), "_rels",
        posixpath.basename(caminho_planilha) + ".rels")
    if caminho_rels not in zipfile.namelist():
        return ""
    root = _xml_ler(zipfile.read(caminho_rels))
    for rel in root.findall(_q(_NS_REL_PKG, "Relationship")):
        if not (rel.get("Type") or "").endswith("/table"):
            continue
        caminho = _caminho_relacionado(caminho_planilha, rel.get("Target", ""))
        if caminho in zipfile.namelist():
            return _xml_ler(zipfile.read(caminho)).get("name", "")
    return ""


def gravar_relatorio_lebes_pet(caminho_relatorio, caminho_base, caminho_saida,
                                competencia, *, sobrescrever=False, assinaturas_esperadas=None,
                                cliente_nome=None):
    saida = Path(caminho_saida).expanduser().resolve()
    relatorio = Path(caminho_relatorio).expanduser().resolve()
    base = Path(caminho_base).expanduser().resolve()
    if saida.suffix.lower() != ".xlsx":
        raise ErroRelatorioPet("A saída da tela Assistência Pet deve ser .xlsx.")
    if saida in {relatorio, base}:
        raise ErroRelatorioPet("A saída deve ser um novo arquivo, diferente dos dois arquivos de entrada.")
    if not saida.parent.is_dir():
        raise ErroRelatorioPet("A pasta escolhida para a saída não existe.")
    if saida.exists() and not sobrescrever:
        raise FileExistsError(f"O arquivo de saída já existe: {saida}")
    assinaturas = assinaturas_arquivos(relatorio, base)
    if assinaturas_esperadas is not None and assinaturas != assinaturas_esperadas:
        raise ErroRelatorioPet("Um dos arquivos mudou desde a validação. Valide novamente antes de gravar.")
    programa = _programa_pet(cliente_nome)
    aviso_programa = _aviso_programa(programa)
    plano = simular_lebes_pet(
        relatorio, base, competencia, cliente_nome=cliente_nome)
    if plano.existentes_na_competencia:
        raise ErroRelatorioPet(
            f"Já existem {plano.existentes_na_competencia} registros em Reembolsos Pet para "
            f"{plano.competencia[1]:02d}/{plano.competencia[0]}; gravação bloqueada para evitar duplicidades."
        )
    if not plano.registros:
        raise ErroRelatorioPet("Não há sinistros válidos para a competência escolhida.")

    avisos_gravacao = []
    with tempfile.TemporaryDirectory(prefix="lebes_pet_gravacao_") as td:
        modelo = _preparar_modelo(relatorio, td)
        destino = _headers_destino(modelo)
        if not destino["b3_vazio"]:
            avisos_gravacao.append(
                "A célula B3 da aba Reembolsos Pet já possui conteúdo; o aviso do programa ficou apenas na tela."
            )
        with ZipFile(modelo, "r") as origem_zip:
            abas, epoch = _mapear_abas(origem_zip)
            aba = abas.get(normalizar(ABA_DESTINO))
            if aba is None:
                raise ErroRelatorioPet(f"Não foi possível localizar '{ABA_DESTINO}' no pacote XLSX.")
            caminho_xml = aba[1]
            info = DestinoInfo(
                aba=ABA_DESTINO,
                tabela=_tabela_da_aba(origem_zip, caminho_xml),
                linha_cabecalho=destino["linha_cabecalho"],
                colunas=destino["colunas"],
                primeira_linha_livre=destino["primeira_linha_livre"],
            )
            # _atualizar_planilha_em_fluxo usa o mesmo resolvedor de cabeçalhos
            # do gravador principal e conserva estilos/tabelas sem regravar o livro.
            from types import SimpleNamespace
            registros_writer = [SimpleNamespace(campos=r.campos) for r in plano.registros]
            contexto = SimpleNamespace(selecao=None, avisos=[])
            styles_atualizados, resolver_estilo_data = _preparar_estilos_data(origem_zip)
            substituicoes = _atualizar_planilha_em_fluxo(
                origem_zip, caminho_xml, info, registros_writer,
                "REEMBOLSOS_PET", epoch, resolver_estilo_data, contexto)
            # B3 é uma célula vazia, fora de mesclagens e logo acima da tabela:
            # mantém o lembrete junto dos dados para a revisão manual do programa.
            if destino["b3_vazio"]:
                substituicoes.update(_aplicar_updates_xml(
                    origem_zip, substituicoes, abas,
                    [(ABA_DESTINO, "B3", aviso_programa)], epoch,
                    resolver_estilo_data))
            _forcar_recalculo(origem_zip, substituicoes)
            if styles_atualizados is not None:
                styles = styles_atualizados()
                if styles is not None:
                    substituicoes["xl/styles.xml"] = styles
            fd, temporario = tempfile.mkstemp(
                prefix=f".{saida.stem}.", suffix=".xlsx", dir=saida.parent)
            os.close(fd)
            try:
                with ZipFile(temporario, "w", ZIP_DEFLATED) as destino_zip:
                    for entrada in origem_zip.infolist():
                        conteudo = substituicoes.get(entrada.filename)
                        if conteudo is None:
                            conteudo = origem_zip.read(entrada.filename)
                        destino_zip.writestr(entrada, conteudo)
                with ZipFile(temporario, "r") as verificador:
                    problema = verificador.testzip()
                    if problema:
                        raise BadZipFile(f"Componente corrompido após gravação: {problema}")
                    for nome, xml in substituicoes.items():
                        if nome.endswith(".xml") or nome.endswith(".rels"):
                            _xml_ler(xml)
                with warnings.catch_warnings():
                    warnings.simplefilter("ignore")
                    check = load_workbook(temporario, read_only=True, data_only=False)
                try:
                    if ABA_DESTINO not in check.sheetnames:
                        raise ErroRelatorioPet("A saída não preservou a aba Reembolsos Pet.")
                    ws = check[ABA_DESTINO]
                    # Verificação independente: os registros recém-adicionados devem
                    # permanecer com a competência selecionada e programa provisório.
                    n = 0
                    for row in ws.iter_rows(
                            min_row=destino["primeira_linha_livre"],
                            max_row=destino["primeira_linha_livre"] + plano.total - 1,
                            values_only=True):
                        if not any(v not in (None, "") for v in row):
                            continue
                        data = _data_excel(row[destino["colunas"]["Data"] - 1], check.epoch)
                        programa = row[destino["colunas"]["Programa"] - 1]
                        if (not data or (data.year, data.month) != plano.competencia
                                or programa != _programa_pet(cliente_nome)):
                            raise ErroRelatorioPet("A verificação pós-gravação encontrou divergência nos novos registros.")
                        n += 1
                    if n != plano.total:
                        raise ErroRelatorioPet(
                            f"A verificação pós-gravação encontrou {n} de {plano.total} linhas esperadas."
                        )
                    if destino["b3_vazio"] and ws["B3"].value != aviso_programa:
                        raise ErroRelatorioPet("O aviso de revisão do Programa não foi preservado na saída.")
                finally:
                    check.close()
                if assinaturas_arquivos(relatorio, base) != assinaturas:
                    raise ErroRelatorioPet("Um arquivo de entrada mudou durante a gravação; a cópia não foi publicada.")
                if saida.exists() and not sobrescrever:
                    raise FileExistsError(f"O arquivo de saída já existe: {saida}")
                os.replace(temporario, saida)
            finally:
                if os.path.exists(temporario):
                    os.unlink(temporario)
    plano.avisos.extend(avisos_gravacao)
    return plano


def gravar_relatorio_mensal_com_pet(caminho_relatorio, caminho_acionamentos,
                                    caminho_base_pet, caminho_saida, competencia, *,
                                    selecao, resultado_previo, sobrescrever=False,
                                    assinatura_base_pet_esperada=None, cliente_nome=None):
    """Gera o relatório mensal RMS e acrescenta Reembolsos Pet à mesma saída.

    O estágio mensal é temporário. Só a gravação Pet publica atomicamente o
    arquivo final; falhas em qualquer etapa não deixam uma saída parcial.
    """
    saida = Path(caminho_saida).expanduser().resolve()
    entradas = {
        Path(caminho_relatorio).expanduser().resolve(),
        Path(caminho_acionamentos).expanduser().resolve(),
        Path(caminho_base_pet).expanduser().resolve(),
    }
    if saida in entradas:
        raise ErroRelatorioPet(
            "A saída deve ser um novo arquivo, diferente do modelo e das bases de entrada.")
    if saida.suffix.lower() != ".xlsx" or not saida.parent.is_dir():
        raise ErroRelatorioPet("Escolha uma pasta existente e um destino com extensão .xlsx.")
    if saida.exists() and not sobrescrever:
        raise FileExistsError(f"O arquivo de saída já existe: {saida}")

    from bases_adicionais import gravar_com_bases
    from validacao import entradas_inalteradas

    adicional_previo = getattr(resultado_previo, "bases_adicionais", None) or {}
    caminhos_adicionais = tuple(p for p in adicional_previo.get("paths", ()) if p)
    if saida in {Path(p).expanduser().resolve() for p in caminhos_adicionais}:
        raise ErroRelatorioPet("A saída não pode substituir uma base adicional selecionada.")
    assinaturas_adicionais = tuple(_assinatura(p) for p in caminhos_adicionais)

    with tempfile.TemporaryDirectory(prefix="rms_lebes_mensal_") as pasta:
        intermediario = Path(pasta) / f"{saida.stem}-mensal.xlsx"
        saida_temporaria = Path(pasta) / f"{saida.stem}-com-pet.xlsx"
        resultado_mensal = gravar_com_bases(
            caminho_relatorio, caminho_acionamentos, intermediario,
            getattr(resultado_previo, "bases_adicionais", None),
            selecao=selecao, sobrescrever=False,
            resultado_previo=resultado_previo,
            autorizar_substituicao_nps=False,
        )
        if (assinatura_base_pet_esperada is not None
                and _assinatura(caminho_base_pet) != assinatura_base_pet_esperada):
            raise ErroRelatorioPet(
                "A base de sinistros Pet mudou desde a validação. Valide novamente antes de gravar.")
        info_pet = validar_arquivos_lebes_pet(intermediario, caminho_base_pet)
        resultado_pet = gravar_relatorio_lebes_pet(
            intermediario, caminho_base_pet, saida_temporaria, competencia,
            sobrescrever=False,
            assinaturas_esperadas=info_pet["assinaturas"],
            cliente_nome=cliente_nome,
        )
        validacao_previa = getattr(resultado_previo, "validacao", None)
        if (validacao_previa is not None
                and not entradas_inalteradas(
                    validacao_previa, caminho_relatorio, caminho_acionamentos)):
            raise ErroRelatorioPet(
                "O modelo ou a base ACIONAMENTOS mudou durante a gravação; nenhuma cópia foi publicada.")
        if tuple(_assinatura(p) for p in caminhos_adicionais) != assinaturas_adicionais:
            raise ErroRelatorioPet(
                "Uma base adicional mudou durante a gravação; nenhuma cópia foi publicada.")
        if (assinatura_base_pet_esperada is not None
                and _assinatura(caminho_base_pet) != assinatura_base_pet_esperada):
            raise ErroRelatorioPet(
                "A base de sinistros Pet mudou durante a gravação; nenhuma cópia foi publicada.")
        if saida.exists() and not sobrescrever:
            raise FileExistsError(f"O arquivo de saída já existe: {saida}")
        os.replace(saida_temporaria, saida)
    return resultado_mensal, resultado_pet


__all__ = [
    "ABA_DESTINO", "PROGRAMA_PADRAO", "AVISO_PROGRAMA", "COLUNAS_DESTINO",
    "RegistroPet", "PlanoPet", "ErroRelatorioPet", "assinaturas_arquivos",
    "competencias_lebes_pet", "validar_arquivos_lebes_pet", "simular_lebes_pet", "gravar_relatorio_lebes_pet",
    "gravar_relatorio_mensal_com_pet",
]
