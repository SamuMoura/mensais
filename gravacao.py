"""Gravação segura de uma nova cópia XLSX, preservando partes não editadas.

Em vez de regravar a pasta de trabalho inteira com openpyxl (o que pode remover
extensões, formas ou regras que a biblioteca não suporta), altera somente o XML
das planilhas de destino e as referências das respectivas tabelas.
"""
from copy import deepcopy
from collections import defaultdict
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
from openpyxl.utils.cell import (column_index_from_string, coordinate_from_string,
                                 get_column_letter, range_boundaries)
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, to_excel

import mapeamento as m
from conversao import (ConversaoFormatoError, converter_xlsb_para_xlsx,
                       diretorio_temporario)
from processamento import (Ocorrencia, converter_cpf, converter_data,
                           converter_dias_uteis, simular)
from texto import limpar, normalizar
from validacao import ErroValidacao, entradas_inalteradas, validar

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


def _forcar_recalculo(zipfile, substituicoes):
    """Solicita ao Excel recálculo completo de fórmulas na cópia gerada."""
    caminho = "xl/workbook.xml"
    original = zipfile.read(caminho)
    workbook = _xml_ler(original)
    calc = workbook.find(_q(_NS_MAIN, "calcPr"))
    if calc is None:
        calc = ET.SubElement(workbook, _q(_NS_MAIN, "calcPr"))
    calc.set("calcMode", "auto")
    calc.set("fullCalcOnLoad", "1")
    calc.set("forceFullCalc", "1")
    calc.set("calcOnSave", "1")
    substituicoes[caminho] = _xml_serializar(workbook, original)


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


def _desanexar_querytables(zipfile, substituicoes, removidas):
    """Converte tabelas externas alteradas em tabelas estáticas na cópia gerada.

    O original permanece intacto. Só são desanexadas tabelas do tipo queryTable
    que serão escritas; as demais consultas, conexões e tabelas do modelo ficam
    preservadas. A correspondência usa os IDs de campos OOXML, não a ordem/nome
    dos arquivos queryTableN.xml.
    """
    arquivos_tabelas = sorted(
        nome for nome in substituicoes
        if nome.startswith("xl/tables/") and nome.endswith(".xml")
    )
    arquivos_query = sorted(
        nome for nome in zipfile.namelist()
        if nome.startswith("xl/queryTables/queryTable") and nome.endswith(".xml")
    )
    partes_remover = set()
    quantidade = 0

    for caminho_tabela in arquivos_tabelas:
        original = substituicoes[caminho_tabela]
        tabela = _xml_ler(original)
        if tabela.get("tableType") != "queryTable":
            continue
        colunas = tabela.find(_q(_NS_MAIN, "tableColumns"))
        ids_tabela = [
            coluna.get("queryTableFieldId")
            for coluna in (list(colunas) if colunas is not None else [])
            if coluna.get("queryTableFieldId") is not None
        ]
        correspondencias = []
        for caminho_query in arquivos_query:
            query = _xml_ler(zipfile.read(caminho_query))
            refresh = query.find(_q(_NS_MAIN, "queryTableRefresh"))
            campos = refresh.find(_q(_NS_MAIN, "queryTableFields")) if refresh is not None else None
            ids_query = [
                campo.get("id") for campo in (list(campos) if campos is not None else [])
                if campo.get("id") is not None
            ]
            if ids_tabela and len(ids_tabela) == len(ids_query) and set(ids_tabela) == set(ids_query):
                correspondencias.append(caminho_query)

        if len(correspondencias) != 1:
            raise ValueError(
                f"Não foi possível identificar com segurança a consulta externa da tabela "
                f"'{tabela.get('displayName') or tabela.get('name')}'. "
                "A cópia não foi publicada para evitar uma remoção incorreta."
            )

        caminho_query = correspondencias[0]
        tabela.attrib.pop("tableType", None)
        if colunas is not None:
            for coluna in list(colunas):
                coluna.attrib.pop("queryTableFieldId", None)
        substituicoes[caminho_tabela] = _xml_serializar(tabela, original)
        partes_remover.add(caminho_query)
        relacionamento_query = posixpath.join(
            posixpath.dirname(caminho_query), "_rels",
            posixpath.basename(caminho_query) + ".rels",
        )
        if relacionamento_query in zipfile.namelist():
            partes_remover.add(relacionamento_query)
        quantidade += 1

    if not partes_remover:
        return 0

    # Retira os Overrides das partes que deixam de existir.
    tipos_path = "[Content_Types].xml"
    tipos_original = substituicoes.get(tipos_path, zipfile.read(tipos_path))
    tipos_root = _xml_ler(tipos_original)
    ns_ct = "http://schemas.openxmlformats.org/package/2006/content-types"
    nomes_partes = {"/" + nome for nome in partes_remover}
    for override in list(tipos_root.findall(_q(ns_ct, "Override"))):
        if override.get("PartName") in nomes_partes:
            tipos_root.remove(override)
    substituicoes[tipos_path] = _xml_serializar(tipos_root, tipos_original)

    # Remova eventuais relacionamentos explícitos; a maioria dos modelos liga
    # a QueryTable à tabela pelo tipo da tabela e pelos IDs de seus campos.
    nomes_zip = set(zipfile.namelist())
    for caminho_rel in (nome for nome in nomes_zip if nome.endswith(".rels")):
        if caminho_rel in partes_remover:
            continue
        raiz_rel = _xml_ler(zipfile.read(caminho_rel))
        if "/_rels/" in caminho_rel:
            pasta, arquivo_rel = caminho_rel.split("/_rels/", 1)
            caminho_origem = posixpath.join(pasta, arquivo_rel[:-5])
            pasta_origem = posixpath.dirname(caminho_origem)
        elif caminho_rel == "_rels/.rels":
            pasta_origem = ""
        else:
            continue
        alterado = False
        for relacionamento in list(raiz_rel):
            alvo = relacionamento.get("Target", "")
            caminho_alvo = (alvo.lstrip("/") if alvo.startswith("/") else
                            posixpath.normpath(posixpath.join(pasta_origem, alvo)))
            if caminho_alvo in partes_remover:
                raiz_rel.remove(relacionamento)
                alterado = True
        if alterado:
            substituicoes[caminho_rel] = _xml_serializar(
                raiz_rel, zipfile.read(caminho_rel))

    removidas.update(partes_remover)
    return quantidade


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
    selecao = getattr(resultado, "selecao", None)
    if (destino == "AGENDAMENTO"
            and normalizar(cabecalho) == normalizar("Comentários")
            and selecao is not None
            and selecao.cliente == normalizar("MIMO")):
        campo = "especialidade"
    campos = registro.campos or {}

    if (destino == "NPS_BASE" and normalizar(cabecalho) == normalizar("Programa")
            and "programa" in campos):
        campo = "programa"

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
    if campo == "protocolo" and limpar(valor) is None:
        return "—"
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
    elif campo in {"data", "data_resposta", "data_confirmada", "data_hora_pne", "data_adesao",
                   "data_atendimento", "data_reclamacao", "data_pesquisa"}:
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


def _planejar_indicadores_volume(relatorio, resultado, frequencia_resumo):
    """Planeja totais mensais e alerta divergências entre CRM e Frequência."""
    from frequencia import _data_valor

    if getattr(resultado, "avisos", None) is None:
        resultado.avisos = []

    contagens = defaultdict(int)
    anos = []
    for registro in list(resultado.atendimentos) + list(resultado.online):
        data = _data_valor((registro.campos or {}).get("data"))
        if data is None:
            continue
        anos.append(data.year)
        contagens[(data.year, data.month)] += 1
    if not anos:
        return []
    ano_atual = max(anos)
    total_frequencia = (frequencia_resumo or {}).get("total_geral_por_mes", {})
    meses = ("janeiro", "fevereiro", "marco", "abril", "maio", "junho",
             "julho", "agosto", "setembro", "outubro", "novembro", "dezembro")
    numero_mes = {normalizar(nome): idx for idx, nome in enumerate(meses, 1)}
    updates = []
    divergencias_alertadas = set()
    wb = load_workbook(relatorio, read_only=True, data_only=False)
    try:
        alvos = [nome for nome in wb.sheetnames
                 if "indicadores mensais" in normalizar(nome)
                 or normalizar(nome).strip() == "resumo anual"]
        for nome in alvos:
            ws = wb[nome]
            cabecalhos = []
            limite = min(ws.max_row or 0, 240)
            largura = min(ws.max_column or 0, 40)
            matriz = list(ws.iter_rows(min_row=1, max_row=limite,
                                       max_col=largura, values_only=True))
            for row_num, row in enumerate(matriz, 1):
                meses_col = {}
                anual_col = None
                for col, valor in enumerate(row, 1):
                    chave = normalizar(valor)
                    if chave in numero_mes:
                        meses_col[numero_mes[chave]] = col
                    elif chave in {"anual", "ano"}:
                        anual_col = col
                if len(meses_col) >= 6:
                    cabecalhos.append((row_num, meses_col, anual_col))
            for row_num, row in enumerate(matriz, 1):
                rotulo = normalizar(next((v for v in row[:5] if v not in (None, "")), ""))
                if rotulo not in {"atendimentos totais", "atendimentos registrados crm",
                                  "atendimentos registrados (crm)"}:
                    continue
                cab = next((item for item in reversed(cabecalhos)
                            if item[0] < row_num), None)
                if cab is None:
                    continue
                _header_row, meses_col, anual_col = cab
                for mes in sorted(m for (ano, m) in contagens if ano == ano_atual):
                    col = meses_col.get(mes)
                    if col is None:
                        continue
                    detalhes = contagens[(ano_atual, mes)]
                    if rotulo == "atendimentos totais":
                        valor = detalhes  # será substituído por telefonia se ela foi anexada.
                    else:
                        # CRM representa as linhas efetivamente importadas, não
                        # o total agregado da aba Frequência.
                        valor = detalhes
                        frequencia = total_frequencia.get(mes)
                        if (frequencia is not None and frequencia != detalhes
                                and mes not in divergencias_alertadas):
                            detalhes_texto = f"{detalhes:,}".replace(",", ".")
                            frequencia_texto = f"{frequencia:,}".replace(",", ".")
                            resultado.avisos.append(Ocorrencia(
                                "(frequência)", 0,
                                f"Divergência em {mes:02d}/{ano_atual}: Atendimentos registrados "
                                f"(CRM) = {detalhes_texto}, enquanto o Total Geral da Frequência = "
                                f"{frequencia_texto}. Os valores foram mantidos independentes; "
                                "revise as categorias e os registros do mês."
                            ))
                            divergencias_alertadas.add(mes)
                    updates.append((nome, f"{get_column_letter(col)}{row_num}", int(valor)))
                valor_anual = (row[anual_col - 1]
                               if anual_col and anual_col <= len(row) else None)
                if anual_col and not (isinstance(valor_anual, str)
                                      and valor_anual.startswith("=")):
                    colunas = [meses_col[m] for m in sorted(meses_col)]
                    if len(colunas) >= 6:
                        formula = FormulaExcel(
                            f"SUM({get_column_letter(min(colunas))}{row_num}:"
                            f"{get_column_letter(max(colunas))}{row_num})")
                        updates.append((nome, f"{get_column_letter(anual_col)}{row_num}", formula))
    finally:
        wb.close()
    return updates


def _aplicar_updates_xml(zipfile, substituicoes, abas, updates, epoch,
                         resolver_estilo_data):
    """Aplica atualizações de indicadores em XML preservando as demais células.

    Cada aba é lida e serializada uma única vez, qualquer que seja o número de
    células atualizadas nela. Abas inexistentes no pacote são ignoradas.
    """
    por_caminho = {}
    for aba, coord, valor in updates:
        item = abas.get(normalizar(aba))
        if item:
            por_caminho.setdefault(item[1], []).append((coord, valor))
    for caminho, atualizacoes in por_caminho.items():
        xml = substituicoes.get(caminho)
        if xml is None:
            xml = zipfile.read(caminho)
        root = _xml_ler(xml)
        _atualizar_celulas(root, atualizacoes, epoch, resolver_estilo_data)
        substituicoes[caminho] = _xml_serializar(root, xml)
    return substituicoes


def _atualizar_celulas(root, atualizacoes, epoch, resolver_estilo_data):
    """Grava pares (coordenada, valor), criando na ordem as linhas e células ausentes."""
    tag_linha, tag_celula = _q(_NS_MAIN, "row"), _q(_NS_MAIN, "c")
    sheet_data = root.find(_q(_NS_MAIN, "sheetData"))
    celulas = {}
    for celula in root.iter(tag_celula):
        celulas.setdefault(celula.get("r"), celula)
    linhas = {}
    for linha in sheet_data.findall(tag_linha):
        linhas.setdefault(linha.get("r"), linha)
    linha_criada = False
    for coord, valor in atualizacoes:
        celula = celulas.get(coord)
        if celula is None:
            _letra, numero = coordinate_from_string(coord)
            linha = linhas.get(str(numero))
            if linha is None:
                linha = ET.SubElement(sheet_data, tag_linha, {"r": str(numero)})
                linhas[str(numero)] = linha
                linha_criada = True
            celula = ET.Element(tag_celula, {"r": coord})
            existentes = linha.findall(tag_celula)
            estilo = next((c.get("s") for c in existentes if c.get("s")), None)
            if estilo:
                celula.set("s", estilo)
            existentes.append(celula)
            existentes.sort(key=lambda c: column_index_from_string(
                "".join(ch for ch in c.get("r", "") if ch.isalpha())))
            for antiga in linha.findall(tag_celula):
                linha.remove(antiga)
            linha.extend(existentes)
            celulas[coord] = celula
        _atualizar_celula(celula, valor, epoch, resolver_estilo_data)
    if linha_criada:
        ordenadas = sorted(sheet_data.findall(tag_linha), key=lambda r: int(r.get("r", "0")))
        for linha in ordenadas:
            sheet_data.remove(linha)
        sheet_data.extend(ordenadas)


def _celula_tem_conteudo(celula):
    for filho in list(celula):
        nome = filho.tag.rsplit("}", 1)[-1]
        if nome in ("f", "is"):
            return True
        if nome == "v" and filho.text not in (None, ""):
            return True
    return False


def _linha_para_xml(sheet_data, numero, colunas_destino, valores, modelo, nomes_colunas, epoch,
                    resolver_estilo_data, celulas_modelo, por_numero):
    # ``por_numero`` é construído uma única vez por aba. Antes, este índice e a
    # ordenação completa de ``sheetData`` eram refeitos para cada registro,
    # tornando a gravação O(registros x linhas_da_aba) em modelos grandes.
    row = por_numero.get(numero)
    if row is None:
        row = deepcopy(modelo) if modelo is not None else ET.Element(_q(_NS_MAIN, "row"))
        row.set("r", str(numero))
        # A linha anterior serve só de molde: não copiar seus valores/formulas.
        for celula in list(row.findall(_q(_NS_MAIN, "c"))):
            row.remove(celula)
        por_numero[numero] = row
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
    # Encontra, por coluna, o estilo da última linha de dados. Uma célula de
    # categoria pode estar vazia nessa linha, mas seu estilo monetário ainda é
    # o molde correto; linhas pré-formatadas depois da área de dados não são usadas.
    for numero in sorted(n for n in por_numero if info.linha_cabecalho < n < primeira):
        row = por_numero[numero]
        for cell in row.findall(_q(_NS_MAIN, "c")):
            letras = "".join(ch for ch in cell.get("r", "") if ch.isalpha())
            if letras and (cell.get("s") is not None or _celula_tem_conteudo(cell)):
                celulas_modelo[column_index_from_string(letras)] = cell
    for indice, registro in enumerate(registros):
        linha_destino = primeira + indice
        valores = [
            _valor_gravacao(destino, nome, registro, info, linha_destino, resultado)
            for nome in nomes_colunas
        ]
        _linha_para_xml(
            sheet_data, linha_destino, info.colunas, valores,
            modelo, nomes_colunas, epoch, resolver_estilo_data, celulas_modelo,
            por_numero,
        )

    # Novas linhas são anexadas durante o loop. Ordena uma única vez para
    # preservar a exigência do OOXML sem custo quadrático.
    linhas = list(sheet_data.findall(_q(_NS_MAIN, "row")))
    linhas.sort(key=lambda item: int(item.get("r", "0")))
    for item in list(sheet_data):
        if item.tag == _q(_NS_MAIN, "row"):
            sheet_data.remove(item)
    sheet_data.extend(linhas)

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


def _atualizar_planilha_em_fluxo(zipfile, caminho, info, registros, destino, epoch,
                                  resolver_estilo_data, resultado):
    """Acrescenta registros sem materializar a aba inteira em ``ElementTree``.

    Modelos convertidos de XLSB podem ter dezenas de milhares de linhas e muitos
    megabytes de XML. A versão baseada em ElementTree cria uma árvore completa e
    depois serializa novamente toda a aba, elevando muito o consumo de memória.
    Como os registros novos são gravados no final da área ocupada, basta localizar
    o ``sheetData`` e inserir as novas linhas imediatamente antes de seu fechamento.
    """
    original_xml = zipfile.read(caminho)
    fechamento = re.search(rb"</(?:[A-Za-z_][\w.-]*:)?sheetData\s*>", original_xml)
    if fechamento is None:
        raise ValueError(f"A aba XML '{info.aba}' não contém sheetData.")

    def abertura_linha(xml, posicao, limite):
        """Localiza a próxima tag row com bytes.find; evita regex sobre cada XML inteiro."""
        while True:
            inicio = xml.find(b"<row", posicao, limite)
            if inicio < 0:
                return None
            depois_nome = inicio + 4
            if depois_nome < limite and xml[depois_nome] not in b" />\t\r\n":
                posicao = depois_nome
                continue
            fim_abertura = xml.find(b">", depois_nome, limite)
            if fim_abertura < 0:
                return None
            tag = xml[inicio:fim_abertura + 1]
            numero = re.search(rb"\br=[\"'](\d+)[\"']", tag)
            if numero is None:
                posicao = fim_abertura + 1
                continue
            vazia = tag[:-1].rstrip().endswith(b"/")
            return inicio, fim_abertura + 1, int(numero.group(1)), vazia

    def fim_linha(xml, abertura_fim, limite):
        inicio_fechamento = xml.find(b"</row", abertura_fim, limite)
        if inicio_fechamento < 0:
            return None
        fim_fechamento = xml.find(b">", inicio_fechamento, limite)
        return fim_fechamento + 1 if fim_fechamento >= 0 else None

    primeira = info.primeira_linha_livre
    modelo_raw = None
    ultimo_anterior = -1
    # Procura apenas o molde necessário. Uma regex lazy por linha foi muito
    # custosa em abas de centenas de MB; bytes.find percorre tags em C e só
    # decodifica o atributo r da abertura pequena de cada linha.
    inicio_sheet_data = original_xml.find(b"<sheetData")
    fim_abertura_sheet_data = original_xml.find(b">", inicio_sheet_data)
    posicao = fim_abertura_sheet_data + 1
    while posicao > 0:
        linha = abertura_linha(original_xml, posicao, fechamento.start())
        if linha is None:
            break
        inicio, abertura_fim, numero, vazia = linha
        if numero < primeira and numero > ultimo_anterior:
            if not vazia:
                fim = fim_linha(original_xml, abertura_fim, fechamento.start())
                if fim is None:
                    break
                ultimo_anterior = numero
                modelo_raw = original_xml[inicio:fim]
                posicao = fim
            else:
                posicao = abertura_fim
            continue
        if numero >= primeira:
            break
        posicao = abertura_fim
    # Linhas de arquivos convertidos frequentemente usam atributos como
    # ``x14ac:dyDescent``. Esses namespaces são declarados na raiz da worksheet,
    # não na própria linha; portanto, a linha não pode ser parseada isoladamente.
    # Envolvê-la na abertura original preserva todas as declarações de prefixo.
    abertura_worksheet = re.search(
        rb"<(?:[A-Za-z_][\w.-]*:)?worksheet\b[^>]*>", original_xml
    )
    if modelo_raw and abertura_worksheet:
        molde_envolvido = (abertura_worksheet.group(0) + modelo_raw +
                           b"</worksheet>")
        modelo = _xml_ler(molde_envolvido).find(_q(_NS_MAIN, "row"))
    else:
        modelo = _xml_ler(modelo_raw) if modelo_raw else ET.Element(_q(_NS_MAIN, "row"))
    if modelo_raw:
        modelo.set("r", str(primeira))
        for celula in list(modelo.findall(_q(_NS_MAIN, "c"))):
            modelo.remove(celula)

    # Usa o molde original para conservar estilos, sem guardar a árvore da aba.
    molde_estilo = None
    if modelo_raw and abertura_worksheet:
        molde_estilo = _xml_ler(molde_envolvido).find(_q(_NS_MAIN, "row"))
    celulas_modelo = {}
    if molde_estilo is not None:
        for cell in molde_estilo.findall(_q(_NS_MAIN, "c")):
            letras = "".join(ch for ch in cell.get("r", "") if ch.isalpha())
            if letras and (cell.get("s") is not None or _celula_tem_conteudo(cell)):
                celulas_modelo[column_index_from_string(letras)] = cell

    linhas_novas = {}
    for indice, registro in enumerate(registros):
        linha_destino = primeira + indice
        valores = [
            _valor_gravacao(destino, nome, registro, info, linha_destino, resultado)
            for nome in info.colunas
        ]
        linha_container = ET.Element(_q(_NS_MAIN, "sheetData"))
        por_numero = {}
        _linha_para_xml(
            linha_container, linha_destino, info.colunas, valores,
            modelo, list(info.colunas), epoch, resolver_estilo_data,
            celulas_modelo, por_numero,
        )
        linhas_novas[linha_destino] = ET.tostring(
            por_numero[linha_destino], encoding="utf-8")

    antes = original_xml[:fechamento.start()]
    depois = original_xml[fechamento.start():]
    # Modelos convertidos de XLSB costumam conter uma cauda extensa de linhas
    # vazias apenas com formatação. Substitui as linhas necessárias com busca
    # por bytes, parando assim que todas foram encontradas; não varre com uma
    # regex lazy cada conteúdo de célula da aba inteira.
    substituidas = set()
    partes = bytearray()
    cursor = 0
    posicao = 0
    while True:
        linha = abertura_linha(antes, posicao, len(antes))
        if linha is None:
            break
        inicio, abertura_fim, numero, vazia = linha
        nova = linhas_novas.get(numero)
        if nova is None:
            posicao = abertura_fim
            continue
        fim = abertura_fim if vazia else fim_linha(antes, abertura_fim, len(antes))
        if fim is None:
            raise ValueError(f"A linha {numero} da aba XML '{info.aba}' está incompleta.")
        partes.extend(antes[cursor:inicio])
        partes.extend(nova)
        cursor = fim
        posicao = fim
        substituidas.add(numero)
        if len(substituidas) == len(linhas_novas):
            break
    partes.extend(antes[cursor:])
    antes = bytes(partes)
    faltantes = [linhas_novas[n] for n in sorted(linhas_novas) if n not in substituidas]
    dimension = re.search(rb"(<dimension\b[^>]*\bref=[\"'][^\"']*[\"'])", antes)
    ultimo_novo = primeira + len(registros) - 1 if registros else primeira - 1
    if dimension is not None and ultimo_novo >= primeira:
        trecho = dimension.group(1)
        texto = trecho.decode("utf-8")
        referencia = re.search(r"ref=([\"'])([^\"']+)\1", texto)
        if referencia:
            atualizada = _atualizar_referencia(referencia.group(2), ultimo_novo)
            novo_trecho = texto[:referencia.start(2)] + atualizada + texto[referencia.end(2):]
            antes = antes[:dimension.start(1)] + novo_trecho.encode("utf-8") + antes[dimension.end(1):]

    if faltantes:
        # XLSB convertidos podem conter uma cauda de milhares de linhas vazias
        # pré-formatadas e lacunas entre linhas já existentes. Mescla as novas
        # linhas individualmente no ponto ordenado; anexá-las após a última linha
        # já existente deixa índices repetidos/desordenados e leitores ignoram
        # registros depois de um índice superior.
        inicio_dados = antes.find(b"<sheetData")
        fim_abertura = antes.find(b">", inicio_dados)
        posicao = fim_abertura + 1 if inicio_dados >= 0 and fim_abertura >= 0 else 0
        faltantes_por_numero = [
            (numero, linhas_novas[numero])
            for numero in sorted(linhas_novas) if numero not in substituidas
        ]
        indice_faltante = 0
        partes_ordenadas = []
        cursor_ordenado = 0
        while posicao > 0:
            linha = abertura_linha(antes, posicao, len(antes))
            if linha is None:
                break
            inicio, abertura_fim, numero, vazia = linha
            if (indice_faltante < len(faltantes_por_numero)
                    and faltantes_por_numero[indice_faltante][0] < numero):
                partes_ordenadas.append(antes[cursor_ordenado:inicio])
                cursor_ordenado = inicio
                while (indice_faltante < len(faltantes_por_numero)
                       and faltantes_por_numero[indice_faltante][0] < numero):
                    partes_ordenadas.append(faltantes_por_numero[indice_faltante][1])
                    indice_faltante += 1
            if vazia:
                fim = abertura_fim
            else:
                fim = fim_linha(antes, abertura_fim, len(antes))
                if fim is None:
                    break
            partes_ordenadas.append(antes[cursor_ordenado:fim])
            cursor_ordenado = fim
            posicao = fim
        partes_ordenadas.append(antes[cursor_ordenado:])
        partes_ordenadas.extend(xml for _, xml in faltantes_por_numero[indice_faltante:])
        antes = b"".join(partes_ordenadas)
    conteudo = antes + depois
    alteracoes = {caminho: conteudo}
    arquivo_tabela = _arquivo_tabela(zipfile, caminho, info.tabela) if info.tabela else None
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


def gravar(caminho_relatorio, caminho_origem, caminho_saida, sobrescrever=False,
           selecao=None, resultado_previo=None):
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
    if relatorio.suffix.lower() not in {".xlsx", ".xlsb"}:
        raise ValueError("O relatório de entrada precisa estar em .xlsx ou .xlsb.")
    if saida.exists() and not sobrescrever:
        raise FileExistsError(f"O arquivo de saída já existe: {saida}")
    if not saida.parent.is_dir():
        raise FileNotFoundError(f"A pasta de saída não existe: {saida.parent}")

    resultado = resultado_previo or simular(
        str(relatorio), str(origem), str(saida), selecao=selecao)
    if resultado.selecao != selecao:
        raise ErroValidacao([
            "A seleção de cliente mudou desde a simulação. Simule novamente antes de gravar."
        ])
    validacao = resultado.validacao
    if not entradas_inalteradas(validacao, str(relatorio), str(origem)):
        raise ErroValidacao([
            "Os arquivos de entrada mudaram desde a simulação. Valide e simule novamente antes de gravar."
        ])
    validacao.levantar_se_erro()
    if not validacao.gravacao_suportada:
        raise ErroValidacao(validacao.avisos or [
            "A gravação exige um relatório de entrada .xlsx compatível com os layouts reconhecidos."
        ])

    diretorio_conversao = None
    relatorio_gravacao = relatorio
    if relatorio.suffix.lower() == ".xlsb":
        try:
            diretorio_conversao = diretorio_temporario()
            relatorio_gravacao = converter_xlsb_para_xlsx(
                relatorio, diretorio_conversao.name)
            validacao_gravacao = validar(
                str(relatorio_gravacao), str(origem), None, somente_leitura=True)
            validacao_gravacao.levantar_se_erro()
            resultado.validacao = validacao_gravacao
            validacao = validacao_gravacao
        except ConversaoFormatoError as exc:
            if diretorio_conversao is not None:
                diretorio_conversao.cleanup()
            raise ErroValidacao([str(exc)]) from exc

    try:
        with ZipFile(relatorio_gravacao, "r") as origem_zip:
            abas, epoch = _mapear_abas(origem_zip)
            substituicoes = {}
            removidas = set()
            styles_atualizados, resolver_estilo_data = _preparar_estilos_data(origem_zip)
            for chave, registros in (
                ("ATENDIMENTOS", resultado.atendimentos),
                ("ONLINE", resultado.online),
                ("AGENDAMENTO", resultado.agendamentos),
                ("CONTATOS_ATIVOS", resultado.contatos_ativos),
            ):
                if not registros:
                    continue
                info = validacao.destinos.get(chave)
                if info is None:
                    raise ErroValidacao([
                        f"Há {len(registros)} registro(s) para '{chave}', mas o relatório não "
                        "possui aba de destino. Nenhum arquivo foi gravado."
                    ])
                correspondencia = abas.get(normalizar(info.aba))
                if correspondencia is None:
                    raise ValueError(f"Não foi possível localizar a aba XML '{info.aba}'.")
                _, caminho_planilha = correspondencia
                # A árvore completa só é aceitável para modelos pequenos. Em
                # planilhas convertidas de XLSB, uma aba pode ter centenas de MB
                # descompactados; nesse caso, inserir em fluxo evita o pico de
                # memória que deixava o Windows em 94% e a gravação aparentemente
                # travada por mais de uma hora.
                tamanho_xml = origem_zip.getinfo(caminho_planilha).file_size
                atualizador = (_atualizar_planilha_em_fluxo
                               if tamanho_xml >= 20 * 1024 * 1024
                               else _atualizar_planilha)
                substituicoes.update(atualizador(
                    origem_zip, caminho_planilha, info, registros, chave, epoch,
                    resolver_estilo_data, resultado,
                ))
            # A frequência é calculada somente sobre as linhas que a simulação
            # destinou às abas operacionais, sem reler as abas de origem.
            from frequencia import atualizar_frequencias
            frequencia_xml, frequencia_resumo = atualizar_frequencias(
                origem_zip, abas, resultado)
            substituicoes.update(frequencia_xml)
            resultado.frequencia = frequencia_resumo
            updates_volume = _planejar_indicadores_volume(
                relatorio_gravacao, resultado, frequencia_resumo)
            indicadores_xml = _aplicar_updates_xml(
                origem_zip, substituicoes, abas, updates_volume, epoch,
                resolver_estilo_data)
            substituicoes.update(indicadores_xml)
            rotulos_frequencia = {
                "estorno": "Estorno",
                "__teleconsultas__": "Teleconsultas",
                "__tele_psicologia__": "Tele Psicologia",
                "__triagem__": "Triagem",
                "__demais__": "Demais agendamentos",
                "__orcamento__": "Orçamentos",
            }
            for categoria, quantidade in frequencia_resumo.get("categorias_sem_linha", {}).items():
                rotulo = rotulos_frequencia.get(categoria, categoria.replace("_", " ").title())
                resultado.avisos.append(Ocorrencia(
                    "(frequência)", 0,
                    f"O modelo não possui linha para '{rotulo}'; "
                    f"{quantidade} ocorrência(s) não foram contabilizadas na frequência."
                ))
            for categoria, quantidade in frequencia_resumo.get(
                    "categorias_fallback_sem_regra", {}).items():
                rotulo = categoria.replace("_", " ").title()
                resultado.avisos.append(Ocorrencia(
                    "(frequência)", 0,
                    f"A categoria '{rotulo}' ainda não tem regra específica na frequência; "
                    f"{quantidade} ocorrência(s) foram agregadas em 'Dúvidas e Informações'. "
                    "Revise a classificação e defina uma regra se necessário."
                ))
            if (frequencia_xml or indicadores_xml) and "xl/calcChain.xml" in origem_zip.namelist():
                # As células de quantidade podem deixar de ser fórmulas. O
                # calcChain original passa então a apontar para fórmulas que
                # já não existem; removê-lo é o comportamento recomendado do
                # OOXML, e o Excel o recria quando necessário.
                removidas.add("xl/calcChain.xml")
                rel_path = "xl/_rels/workbook.xml.rels"
                rel_root = _xml_ler(origem_zip.read(rel_path))
                for rel in list(rel_root.findall(_q(_NS_REL_PKG, "Relationship"))):
                    target = rel.get("Target", "")
                    if target == "calcChain.xml" or target.endswith("/calcChain.xml"):
                        rel_root.remove(rel)
                substituicoes[rel_path] = _xml_serializar(
                    rel_root, origem_zip.read(rel_path))
                tipos_path = "[Content_Types].xml"
                tipos_root = _xml_ler(origem_zip.read(tipos_path))
                ns_ct = "http://schemas.openxmlformats.org/package/2006/content-types"
                for override in list(tipos_root.findall(_q(ns_ct, "Override"))):
                    if override.get("PartName") == "/xl/calcChain.xml":
                        tipos_root.remove(override)
                substituicoes[tipos_path] = _xml_serializar(
                    tipos_root, origem_zip.read(tipos_path))
            # Garante que fórmulas preservadas (por exemplo, o Total Geral
            # da frequência) sejam recalculadas no Excel sem exigir F2/Enter.
            _forcar_recalculo(origem_zip, substituicoes)
            consultas_desanexadas = _desanexar_querytables(
                origem_zip, substituicoes, removidas)
            if consultas_desanexadas:
                resultado.avisos.append(Ocorrencia(
                    "(modelo)", 0,
                    "Foram convertidas em tabelas estáticas apenas na cópia de saída: "
                    f"{consultas_desanexadas} tabela(s) ligada(s) a consulta(s) externa(s). "
                    "Essas tabelas não serão atualizadas por consultas externas; o modelo original "
                    "e as demais consultas permanecem intactos."
                ))
            styles_xml = styles_atualizados()
            if styles_xml is not None:
                substituicoes["xl/styles.xml"] = styles_xml

            fd, temporario = tempfile.mkstemp(prefix=f".{saida.stem}.", suffix=".xlsx", dir=saida.parent)
            os.close(fd)
            try:
                with ZipFile(temporario, "w") as destino_zip:
                    for entrada in origem_zip.infolist():
                        if entrada.filename in removidas:
                            continue
                        conteudo = substituicoes.get(entrada.filename)
                        if conteudo is None:
                            conteudo = origem_zip.read(entrada.filename)
                        destino_zip.writestr(entrada, conteudo)
                with ZipFile(temporario, "r") as teste_zip:
                    corrompido = teste_zip.testzip()
                    if corrompido:
                        raise BadZipFile(f"Entrada corrompida após gravação: {corrompido}")
                    for nome_xml, conteudo in substituicoes.items():
                        try:
                            _xml_ler(conteudo)
                        except ET.ParseError as exc:
                            raise ValueError(
                                f"XML inválido em '{nome_xml}' após a gravação: {exc}"
                            ) from exc
                # Verificação final de estrutura XLSX sem salvar novamente com openpyxl.
                with warnings.catch_warnings():
                    warnings.simplefilter("ignore")
                    check = load_workbook(temporario, read_only=True, data_only=False)
                check.close()
                if not entradas_inalteradas(validacao, str(relatorio_gravacao), str(origem)):
                    raise ErroValidacao([
                        "Um arquivo de entrada foi alterado durante a gravação. A cópia não foi publicada; "
                        "simule novamente."
                    ])
                if saida.exists() and not sobrescrever:
                    raise FileExistsError(f"O arquivo de saída já existe: {saida}")
                os.replace(temporario, saida)
            finally:
                if os.path.exists(temporario):
                    os.unlink(temporario)
    except (BadZipFile, KeyError, ET.ParseError) as exc:
        raise ValueError(f"Não foi possível preservar a estrutura do arquivo XLSX: {exc}") from exc
    finally:
        if diretorio_conversao is not None:
            diretorio_conversao.cleanup()

    return resultado


__all__ = ["gravar"]
