"""Gravação segura de uma nova cópia XLSX, preservando partes não editadas.

Em vez de regravar a pasta de trabalho inteira com openpyxl (o que pode remover
extensões, formas ou regras que a biblioteca não suporta), altera somente o XML
das planilhas de destino e as referências das respectivas tabelas.
"""
from copy import deepcopy
from datetime import date, datetime
import os
from pathlib import Path
import posixpath
import re
import tempfile
import warnings
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from openpyxl import load_workbook
from openpyxl.utils.cell import column_index_from_string, get_column_letter, range_boundaries
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, to_excel

import mapeamento as m
from processamento import (Ocorrencia, converter_cpf, converter_data,
                           converter_dias_uteis, simular)
from texto import limpar, normalizar
from validacao import ErroValidacao, validar

_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_REL_DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_REL_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
_NS_XML = "http://www.w3.org/XML/1998/namespace"


def _q(ns, nome):
    return f"{{{ns}}}{nome}"


def _xml_ler(conteudo):
    """Parseia XML registrando os prefixos originais antes da serialização."""
    import io
    for _, (prefixo, uri) in ET.iterparse(io.BytesIO(conteudo), events=("start-ns",)):
        try:
            ET.register_namespace(prefixo or "", uri)
        except ValueError:
            pass
    return ET.fromstring(conteudo)


def _xml_serializar(raiz, original=None):
    """Serializa preservando namespaces declarados mas citados em mc:Ignorable.

    ElementTree remove declarações não referenciadas por tags/atributos, mesmo
    quando os prefixos continuam listados no atributo mc:Ignorable. O Excel
    considera esse XML inválido; recolocamos todas as declarações do elemento raiz.
    """
    conteudo = ET.tostring(raiz, encoding="utf-8", xml_declaration=True)
    if not original:
        return conteudo
    original_bytes = original.encode("utf-8") if isinstance(original, str) else original
    original_abertura = re.search(rb"<[^!?][^>]*>", original_bytes)
    nova_abertura = re.search(rb"<[^!?][^>]*>", conteudo)
    if not original_abertura or not nova_abertura:
        return conteudo
    declaracoes = re.findall(
        rb"\sxmlns(?::([A-Za-z_][\w.:-]*))?=([\"'])(.*?)\2",
        original_abertura.group(0),
    )
    abertura = nova_abertura.group(0)
    prefixos_existentes = {
        prefixo.decode("ascii") if prefixo else ""
        for prefixo, _, _ in re.findall(
            rb"\sxmlns(?::([A-Za-z_][\w.:-]*))?=([\"'])(.*?)\2", abertura
        )
    }
    faltantes = []
    for prefixo, aspas, uri in declaracoes:
        nome = prefixo.decode("ascii") if prefixo else ""
        if nome in prefixos_existentes:
            continue
        chave = b"xmlns" + (b":" + prefixo if prefixo else b"")
        faltantes.append(b" " + chave + b"=" + aspas + uri + aspas)
        prefixos_existentes.add(nome)
    if not faltantes:
        return conteudo
    atualizado = abertura[:-1] + b"".join(faltantes) + b">"
    inicio, fim = nova_abertura.span()
    return conteudo[:inicio] + atualizado + conteudo[fim:]


def _relacoes_pacote(zipfile, arquivo_relacoes):
    raiz = _xml_ler(zipfile.read(arquivo_relacoes))
    return {
        rel.get("Id"): rel.get("Target")
        for rel in raiz.findall(_q(_NS_REL_PKG, "Relationship"))
    }


def _caminho_relacionado(base, target):
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(base), target))


def _mapear_abas(zipfile):
    workbook = _xml_ler(zipfile.read("xl/workbook.xml"))
    relacoes = _relacoes_pacote(zipfile, "xl/_rels/workbook.xml.rels")
    resultado = {}
    sheets = workbook.find(_q(_NS_MAIN, "sheets"))
    for sheet in sheets.findall(_q(_NS_MAIN, "sheet")):
        rid = sheet.get(_q(_NS_REL_DOC, "id"))
        target = relacoes.get(rid)
        if target:
            caminho = _caminho_relacionado("xl/workbook.xml", target)
            resultado[normalizar(sheet.get("name"))] = (sheet.get("name"), caminho)
    props = workbook.find(_q(_NS_MAIN, "workbookPr"))
    epoch = MAC_EPOCH if props is not None and props.get("date1904", "0").lower() in ("1", "true") else WINDOWS_EPOCH
    return resultado, epoch


def _arquivo_tabela(zipfile, caminho_planilha, nome_tabela):
    rel_path = posixpath.join(
        posixpath.dirname(caminho_planilha), "_rels",
        posixpath.basename(caminho_planilha) + ".rels",
    )
    if rel_path not in zipfile.namelist():
        return None
    root = _xml_ler(zipfile.read(rel_path))
    for rel in root.findall(_q(_NS_REL_PKG, "Relationship")):
        if not (rel.get("Type") or "").endswith("/table"):
            continue
        target = _caminho_relacionado(caminho_planilha, rel.get("Target", ""))
        if target not in zipfile.namelist():
            continue
        table_root = _xml_ler(zipfile.read(target))
        if normalizar(table_root.get("name")) == normalizar(nome_tabela):
            return target
    return None


def _atualizar_referencia(referencia, fim_novo):
    min_col, min_row, max_col, max_row = range_boundaries(referencia)
    fim = max(max_row, fim_novo)
    return f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{fim}"


def _preparar_estilos_data(zipfile):
    """Devolve (styles.xml alterado|None, resolvedor) para manter datas como datas."""
    caminho = "xl/styles.xml"
    if caminho not in zipfile.namelist():
        return None, lambda style: style or "0"
    original = zipfile.read(caminho)
    root = _xml_ler(original)
    numfmts = root.find(_q(_NS_MAIN, "numFmts"))
    codigos = {}
    if numfmts is not None:
        codigos = {
            int(fmt.get("numFmtId")): fmt.get("formatCode", "")
            for fmt in numfmts.findall(_q(_NS_MAIN, "numFmt"))
        }
    cell_xfs = root.find(_q(_NS_MAIN, "cellXfs"))
    if cell_xfs is None:
        return None, lambda style: style or "0"

    def eh_data(fmt_id):
        if fmt_id in {14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47}:
            return True
        code = codigos.get(fmt_id, "")
        import re
        code = re.sub(r'"[^"\\]*(?:\\.[^"\\]*)*"', "", code)
        code = re.sub(r"\\.", "", code)
        return bool(re.search(r"[ydhs]", code, re.I) or (re.search(r"m", code, re.I) and re.search(r"[/:-]", code)))

    styles = list(cell_xfs.findall(_q(_NS_MAIN, "xf")))
    data_fmt_id = next(
        (int(style.get("numFmtId", "0")) for style in styles if eh_data(int(style.get("numFmtId", "0")))),
        14,
    )
    mapped = {}
    alterado = False

    def resolver(style_id):
        nonlocal alterado
        original = int(style_id or 0)
        if original in mapped:
            return str(mapped[original])
        if original < len(styles) and eh_data(int(styles[original].get("numFmtId", "0"))):
            mapped[original] = original
            return str(original)
        modelo = styles[original] if original < len(styles) else (styles[0] if styles else None)
        if modelo is None:
            return str(original)
        novo = deepcopy(modelo)
        novo.set("numFmtId", str(data_fmt_id))
        novo.set("applyNumberFormat", "1")
        indice = len(cell_xfs)
        cell_xfs.append(novo)
        cell_xfs.set("count", str(indice + 1))
        styles.append(novo)
        mapped[original] = indice
        alterado = True
        return str(indice)

    def styles_atualizados():
        return _xml_serializar(root, original) if alterado else None

    return styles_atualizados, resolver


class FormulaExcel(str):
    """Fórmula OOXML sem o sinal de igual inicial."""


def _valor_gravacao(destino, cabecalho, registro, info, numero_linha, resultado):
    """Resolve um cabeçalho do modelo sem presumir a ordem das colunas."""
    campo = m.campo_gravacao(destino, cabecalho)
    if campo is None or campo == "campo_vazio":
        return None
    campos = registro.campos or {}

    if campo == "observacoes_medicfacil":
        if normalizar(campos.get("motivo")) != normalizar("DÚVIDAS E INFORMAÇÕES"):
            return None
        campo = "submotivo"
    elif campo == "submotivo_duvidas":
        if normalizar(campos.get("motivo")) != normalizar("DÚVIDAS E INFORMAÇÕES"):
            return None
        campo = "submotivo"
    elif campo == "comentario_calculado":
        campo = "comentario_calculado"

    valor = campos.get(campo)
    if campo == "reducao_formula":
        colunas = {normalizar(nome): indice for nome, indice in info.colunas.items()}
        coluna_particular = colunas.get("valor particular")
        coluna_rede = next((colunas[n] for n in (
            "valor e+", "valor rms", "valor redemais - (confirmado)") if n in colunas), None)
        if coluna_particular is None or coluna_rede is None:
            raise ValueError(
                f"Não foi possível calcular a redução em '{info.aba}': "
                "faltam as colunas Valor Particular e Valor E+/RMS/Redemais."
            )
        letra_particular = get_column_letter(coluna_particular)
        letra_rede = get_column_letter(coluna_rede)
        return FormulaExcel(
            f"({letra_particular}{numero_linha}-{letra_rede}{numero_linha})/"
            f"{letra_particular}{numero_linha}"
        )

    if campo == "cpf":
        valor, _ = converter_cpf(valor)
    elif campo in {"data", "data_resposta", "data_confirmada", "data_hora_pne"}:
        valor, aviso = converter_data(valor)
        if aviso:
            resultado.avisos.append(Ocorrencia(registro.aba_origem, registro.linha_origem, aviso))
    elif campo == "tempo_resposta":
        valor, aviso = converter_dias_uteis(valor)
        if aviso:
            resultado.avisos.append(Ocorrencia(registro.aba_origem, registro.linha_origem, aviso))
    return limpar(valor)


def _atualizar_celula(celula, valor, epoch, resolver_estilo_data):
    """Preserva coordenada/estilo e substitui apenas o conteúdo da célula."""
    for chave in ("cm", "vm", "ph"):
        celula.attrib.pop(chave, None)
    for filho in list(celula):
        celula.remove(filho)
    celula.attrib.pop("t", None)

    if valor is None:
        return
    if isinstance(valor, FormulaExcel):
        ET.SubElement(celula, _q(_NS_MAIN, "f")).text = str(valor)
    elif isinstance(valor, (datetime, date)):
        celula.set("s", resolver_estilo_data(celula.get("s", "0")))
        ET.SubElement(celula, _q(_NS_MAIN, "v")).text = str(to_excel(valor, epoch))
    elif isinstance(valor, bool):
        celula.set("t", "b")
        ET.SubElement(celula, _q(_NS_MAIN, "v")).text = "1" if valor else "0"
    elif isinstance(valor, (int, float)):
        ET.SubElement(celula, _q(_NS_MAIN, "v")).text = str(valor)
    else:
        celula.set("t", "inlineStr")
        inline = ET.SubElement(celula, _q(_NS_MAIN, "is"))
        texto = ET.SubElement(inline, _q(_NS_MAIN, "t"))
        conteudo = str(valor)
        if conteudo[:1].isspace() or conteudo[-1:].isspace():
            texto.set(_q(_NS_XML, "space"), "preserve")
        texto.text = conteudo


def _celula_tem_conteudo(celula):
    for filho in list(celula):
        nome = filho.tag.rsplit("}", 1)[-1]
        if nome in ("f", "is"):
            return True
        if nome == "v" and filho.text not in (None, ""):
            return True
    return False


def _linha_para_xml(sheet_root, numero, colunas_destino, valores, modelo, nomes_colunas, epoch,
                    resolver_estilo_data, celulas_modelo):
    sheet_data = sheet_root.find(_q(_NS_MAIN, "sheetData"))
    existentes = {
        int(row.get("r")): row
        for row in sheet_data.findall(_q(_NS_MAIN, "row"))
        if row.get("r", "").isdigit()
    }
    row = existentes.get(numero)
    if row is None:
        row = deepcopy(modelo) if modelo is not None else ET.Element(_q(_NS_MAIN, "row"))
        row.set("r", str(numero))
        # A linha anterior serve só de molde: não copiar seus valores/formulas.
        for celula in list(row.findall(_q(_NS_MAIN, "c"))):
            row.remove(celula)
        existentes[numero] = row
        sheet_data.append(row)

    celulas = {}
    for celula in row.findall(_q(_NS_MAIN, "c")):
        letras = "".join(ch for ch in celula.get("r", "") if ch.isalpha())
        if letras:
            celulas[column_index_from_string(letras)] = celula

    for nome, valor in zip(nomes_colunas, valores):
        coluna = colunas_destino[nome]
        anterior = celulas.get(coluna)
        if anterior is not None and _celula_tem_conteudo(anterior):
            raise ValueError(
                f"A célula {get_column_letter(coluna)}{numero} contém dados, embora a linha tenha sido marcada como livre."
            )
        molde = celulas_modelo.get(coluna)
        if molde is None:
            molde = anterior
        celula = deepcopy(molde) if molde is not None else ET.Element(_q(_NS_MAIN, "c"))
        celula.set("r", f"{get_column_letter(coluna)}{numero}")
        if anterior is not None:
            row.remove(anterior)
        row.append(celula)
        celulas[coluna] = celula
        _atualizar_celula(celula, valor, epoch, resolver_estilo_data)

    # Excel exige as células e linhas em ordem crescente.
    cells = row.findall(_q(_NS_MAIN, "c"))
    for cell in cells:
        row.remove(cell)
    cells.sort(key=lambda c: column_index_from_string(
        "".join(ch for ch in c.get("r", "") if ch.isalpha())
    ))
    row.extend(cells)
    if cells:
        cols = [column_index_from_string("".join(ch for ch in c.get("r", "") if ch.isalpha())) for c in cells]
        row.set("spans", f"{min(cols)}:{max(cols)}")

    linhas = list(sheet_data.findall(_q(_NS_MAIN, "row")))
    for item in linhas:
        sheet_data.remove(item)
    linhas.sort(key=lambda item: int(item.get("r", "0")))
    sheet_data.extend(linhas)


def _atualizar_planilha(zipfile, caminho, info, registros, destino, epoch,
                        resolver_estilo_data, resultado):
    original_xml = zipfile.read(caminho)
    root = _xml_ler(original_xml)
    sheet_data = root.find(_q(_NS_MAIN, "sheetData"))
    por_numero = {
        int(row.get("r")): row
        for row in sheet_data.findall(_q(_NS_MAIN, "row"))
        if row.get("r", "").isdigit()
    }
    primeira = info.primeira_linha_livre
    modelo = por_numero.get(primeira - 1)
    if modelo is None:
        anteriores = [n for n in por_numero if n < primeira]
        modelo = por_numero[max(anteriores)] if anteriores else None

    nomes_colunas = list(info.colunas)
    celulas_modelo = {}
    # Encontra, por coluna, o estilo da última célula que tinha valor real.
    # A planilha contém linhas vazias pré-formatadas com formatos inconsistentes
    # (ex.: células de texto formatadas como horas); elas não devem ser o molde.
    for numero in sorted(n for n in por_numero if info.linha_cabecalho < n < primeira):
        row = por_numero[numero]
        for cell in row.findall(_q(_NS_MAIN, "c")):
            letras = "".join(ch for ch in cell.get("r", "") if ch.isalpha())
            if letras and _celula_tem_conteudo(cell):
                celulas_modelo[column_index_from_string(letras)] = cell
    for indice, registro in enumerate(registros):
        linha_destino = primeira + indice
        valores = [
            _valor_gravacao(destino, nome, registro, info, linha_destino, resultado)
            for nome in nomes_colunas
        ]
        _linha_para_xml(
            root, linha_destino, info.colunas, valores,
            modelo, nomes_colunas, epoch, resolver_estilo_data, celulas_modelo,
        )

    ultimo_novo = primeira + len(registros) - 1 if registros else primeira - 1
    dimension = root.find(_q(_NS_MAIN, "dimension"))
    if dimension is not None and dimension.get("ref"):
        min_col, min_row, max_col, max_row = range_boundaries(dimension.get("ref"))
        if ultimo_novo > max_row:
            dimension.set("ref", f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{ultimo_novo}")

    arquivo_tabela = _arquivo_tabela(zipfile, caminho, info.tabela) if info.tabela else None
    alteracoes = {caminho: _xml_serializar(root, original_xml)}
    if arquivo_tabela:
        original_table = zipfile.read(arquivo_tabela)
        table_root = _xml_ler(original_table)
        ref = table_root.get("ref")
        if ref and ultimo_novo > range_boundaries(ref)[3]:
            nova_ref = _atualizar_referencia(ref, ultimo_novo)
            table_root.set("ref", nova_ref)
            auto_filter = table_root.find(_q(_NS_MAIN, "autoFilter"))
            if auto_filter is not None:
                auto_filter.set("ref", nova_ref)
        alteracoes[arquivo_tabela] = _xml_serializar(table_root, original_table)
    return alteracoes


def gravar(caminho_relatorio, caminho_origem, caminho_saida, sobrescrever=False, selecao=None):
    """Acrescenta dados em uma cópia .xlsx e devolve o resultado processado.

    O relatório e a origem nunca são alterados. Para um destino já existente,
    sobrescrever=True deve ser passado somente após confirmação explícita do usuário.
    'selecao' (filtro.Selecao) é obrigatória: define o cliente/grupo de contratos do
    relatório e impede que registros de outros clientes sejam gravados.
    """
    saida = Path(caminho_saida).expanduser().resolve()
    relatorio = Path(caminho_relatorio).expanduser().resolve()
    origem = Path(caminho_origem).expanduser().resolve()
    if saida.suffix.lower() != ".xlsx":
        raise ValueError("O arquivo de saída precisa ter extensão .xlsx.")
    if saida == relatorio or saida == origem:
        raise ErroValidacao(["O arquivo de saída não pode ser igual a nenhum dos arquivos de entrada."])
    if relatorio.suffix.lower() != ".xlsx":
        raise ValueError("Para preservar todos os componentes, o relatório de entrada precisa estar em .xlsx.")
    if saida.exists() and not sobrescrever:
        raise FileExistsError(f"O arquivo de saída já existe: {saida}")
    if not saida.parent.is_dir():
        raise FileNotFoundError(f"A pasta de saída não existe: {saida.parent}")

    resultado = simular(str(relatorio), str(origem), str(saida), selecao=selecao)
    validacao = validar(str(relatorio), str(origem), str(saida), somente_leitura=True)
    validacao.levantar_se_erro()
    if not validacao.gravacao_suportada:
        raise ErroValidacao(validacao.avisos or [
            "A gravação exige um relatório de entrada .xlsx compatível com os quatro layouts reconhecidos."
        ])

    try:
        with ZipFile(relatorio, "r") as origem_zip:
            abas, epoch = _mapear_abas(origem_zip)
            substituicoes = {}
            styles_atualizados, resolver_estilo_data = _preparar_estilos_data(origem_zip)
            for chave, registros in (
                ("ATENDIMENTOS", resultado.atendimentos),
                ("ONLINE", resultado.online),
                ("AGENDAMENTO", resultado.agendamentos),
                ("CONTATOS_ATIVOS", resultado.contatos_ativos),
            ):
                if not registros:
                    continue
                info = validacao.destinos[chave]
                correspondencia = abas.get(normalizar(info.aba))
                if correspondencia is None:
                    raise ValueError(f"Não foi possível localizar a aba XML '{info.aba}'.")
                _, caminho_planilha = correspondencia
                substituicoes.update(_atualizar_planilha(
                    origem_zip, caminho_planilha, info, registros, chave, epoch,
                    resolver_estilo_data, resultado,
                ))
            styles_xml = styles_atualizados()
            if styles_xml is not None:
                substituicoes["xl/styles.xml"] = styles_xml

            fd, temporario = tempfile.mkstemp(prefix=f".{saida.stem}.", suffix=".xlsx", dir=saida.parent)
            os.close(fd)
            try:
                with ZipFile(temporario, "w") as destino_zip:
                    for entrada in origem_zip.infolist():
                        conteudo = substituicoes.get(entrada.filename)
                        if conteudo is None:
                            conteudo = origem_zip.read(entrada.filename)
                        destino_zip.writestr(entrada, conteudo)
                with ZipFile(temporario, "r") as teste_zip:
                    corrompido = teste_zip.testzip()
                    if corrompido:
                        raise BadZipFile(f"Entrada corrompida após gravação: {corrompido}")
                    for conteudo in substituicoes.values():
                        _xml_ler(conteudo)
                # Verificação final de estrutura XLSX sem salvar novamente com openpyxl.
                with warnings.catch_warnings():
                    warnings.simplefilter("ignore")
                    check = load_workbook(temporario, read_only=True, data_only=False)
                check.close()
                if saida.exists() and not sobrescrever:
                    raise FileExistsError(f"O arquivo de saída já existe: {saida}")
                os.replace(temporario, saida)
            finally:
                if os.path.exists(temporario):
                    os.unlink(temporario)
    except (BadZipFile, KeyError, ET.ParseError) as exc:
        raise ValueError(f"Não foi possível preservar a estrutura do arquivo XLSX: {exc}") from exc

    return resultado


__all__ = ["gravar"]
