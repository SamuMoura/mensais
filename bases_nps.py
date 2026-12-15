"""Leitura, cálculo e gravação seletiva da base mensal NPS/CSAT.

A origem é lida em modo somente leitura. A gravação ocorre apenas na cópia XLSX,
na aba detalhada específica do cliente e, quando houver bloco identificado com
segurança, no bloco mensal específico; Geral/RMS Geral nunca é alterado.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
import math
import re
from typing import Any
from xml.etree import ElementTree as ET

import pandas as pd
from openpyxl.utils.cell import (column_index_from_string, get_column_letter,
                                 range_boundaries)
from openpyxl.utils.datetime import WINDOWS_EPOCH

import filtro
import mapeamento as m
from aliases_clientes import cliente_canonico
from ooxml import _NS_MAIN, _q, _xml_ler, _xml_serializar
from planilhas import abrir_excel, ler_aba, linhas_dataframe
from texto import normalizar
from validacao import DestinoInfo, ErroValidacao, _tabelas_por_aba_xlsx


_NPS_ALIASES = {
    "data_pesquisa": ("data da pesquisa", "data pesquisa"),
    "data_atendimento": ("data do atendimento", "data atendimento"),
    "cliente": ("cliente", "nome do cliente"),
    "contrato": ("contrato",),
    "plano": ("plano",),
    "especialidade": ("especialidade",),
    "modalidade": ("modalidade",),
    "comparecimento": ("comparecimento", "compareceu ao atendimento"),
    "nome": ("nome", "nome do beneficiario", "paciente"),
    "cpf": ("cpf", "cpf do beneficiario"),
    "nps": ("nps", "nota nps"),
    "comentario": ("comentario", "comentarios", "comentario da nota"),
    "csat_atendimento": (
        "atendimento (1-5)", "atendimento 1-5", "satisfacao atendimento",
        "satisfacao com atendimento", "satisfacao com o atendimento",
    ),
    "csat_credenciado": (
        "credenciado (1-5)", "credenciado 1-5", "satisfacao credenciado",
        "satisfacao rede credenciada", "satisfacao com rede credenciada",
        "satisfacao com a rede credenciada",
    ),
    "origem": ("origem",),
}
_REQUIRED_SOURCE = ("data_pesquisa", "cliente", "contrato", "nps")
_DATA_ISO = re.compile(r"\d{4}-\d{1,2}-\d{1,2}(?:[ T]|$)")
_MONTHS = {
    normalizar(nome): i for i, nome in enumerate((
        "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
        "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro",
    ), 1)
}


@dataclass
class RegistroNPS:
    campos: dict[str, Any]
    aba_origem: str
    linha_origem: int


@dataclass(frozen=True)
class FormulaPlanejada:
    formula: str


@dataclass
class ResultadoNPS:
    registros: list[RegistroNPS] = field(default_factory=list)
    selecao: object = None
    periodo: tuple[int, int] | None = None
    mes_nome: str = ""
    metricas: dict[str, Any] = field(default_factory=dict)
    updates_resumo: list[tuple[str, str, Any]] = field(default_factory=list)
    pendencias: list[Any] = field(default_factory=list)
    avisos: list[str] = field(default_factory=list)
    destino: DestinoInfo | None = None
    linhas_mes_existentes: tuple[int, ...] = ()
    conflitos: list[str] = field(default_factory=list)
    exige_confirmacao: bool = False
    autorizar_substituicao: bool = False
    total_identificado: int = 0
    linhas_detalhe_existentes: int = 0
    ultima_linha_prevista: int = 0
    bloco_resumo: str = ""
    bloco_geral: str = ""
    quadros: list[dict[str, Any]] = field(default_factory=list)


def _vazio(valor):
    if valor is None:
        return True
    try:
        if pd.isna(valor):
            return True
    except (TypeError, ValueError):
        pass
    return isinstance(valor, str) and not valor.strip()


def _data_excel(serial):
    try:
        numero = float(serial)
    except (TypeError, ValueError, OverflowError):
        return None
    # 1 é 1900-01-01; valores muito baixos costumam ser notas/IDs, não datas.
    if not 1000 <= numero <= 100000:
        return None
    try:
        return WINDOWS_EPOCH + timedelta(days=numero)
    except (OverflowError, ValueError):
        return None


def _parse_data(valor, ano_inferido=None):
    """Devolve (datetime|None, (dia, mês)|None), convertendo serial Excel."""
    if _vazio(valor):
        return None, None
    if isinstance(valor, pd.Timestamp):
        return valor.to_pydatetime(), None
    if isinstance(valor, datetime):
        return valor, None
    if isinstance(valor, date):
        return datetime(valor.year, valor.month, valor.day), None
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        return _data_excel(valor), None
    texto = str(valor).strip()
    parcial = re.fullmatch(r"\s*(\d{1,2})[/-](\d{1,2})\s*", texto)
    if parcial:
        dia, mes = map(int, parcial.groups())
        if ano_inferido:
            try:
                return datetime(ano_inferido, mes, dia), None
            except ValueError:
                return None, (dia, mes)
        return None, (dia, mes)
    try:
        # Texto ISO (AAAA-MM-DD) é ano-mês-dia; ``dayfirst`` trocaria dia e mês.
        dt = pd.to_datetime(texto, errors="coerce",
                            dayfirst=not _DATA_ISO.match(texto))
        if pd.isna(dt):
            return None, None
        convertido = dt.to_pydatetime()
        # Evita aceitar datas sem ano convertidas automaticamente para 1900.
        if convertido.year <= 1900 and not re.search(r"\b(?:19|20)\d{2}\b", texto):
            return None, (convertido.day, convertido.month)
        return convertido, None
    except (TypeError, ValueError, OverflowError):
        return None, None


def _nota_nps(valor):
    if _vazio(valor) or isinstance(valor, bool):
        return None
    try:
        numero = float(str(valor).strip().replace(",", "."))
    except (TypeError, ValueError, OverflowError):
        return None
    if math.isfinite(numero) and numero.is_integer() and 0 <= numero <= 10:
        return int(numero)
    return None


def _nota_csat(valor):
    if _vazio(valor) or isinstance(valor, bool):
        return None
    try:
        numero = float(str(valor).strip().replace(",", "."))
    except (TypeError, ValueError, OverflowError):
        return None
    return numero if math.isfinite(numero) and 1 <= numero <= 5 else None


def _cliente_da_selecao(valor):
    return cliente_canonico(valor) or normalizar(valor)


def _cliente_corresponde(selecao, valor):
    chave = _cliente_da_selecao(valor)
    if chave == selecao.cliente:
        return True
    if selecao.cliente == "mok" and chave == "mok do brasil":
        return True
    # A fonte pode abreviar o cliente E+ como BENEMED; só aceita esse alias
    # no recorte Benemed e nunca para os outros grupos E+.
    return (selecao.cliente.replace(" ", "") == "e+saude"
            and normalizar(selecao.grupo) == "benemed"
            and normalizar(valor) == "benemed")


_GRUPOS_NPS_CARDIF = {"brb", "neon", "magalu"}


def _grupo_da_pesquisa(selecao, contrato, plano):
    """Resolve o grupo NPS; Cardif usa Plano, os demais clientes usam Contrato."""
    if normalizar(selecao.cliente) == "cardif":
        grupo = normalizar(plano)
        return grupo.upper() if grupo in _GRUPOS_NPS_CARDIF else ""
    return filtro.grupo_do_contrato(selecao.cliente, normalizar(contrato))


def _ler_fonte(caminho):
    """Localiza a aba e os índices por nome, sem depender da ordem das colunas."""
    from bases_adicionais import _linha_da_fonte
    opcionais = tuple(campo for campo in _NPS_ALIASES if campo not in _REQUIRED_SOURCE)
    aba, linha_cab, indices, df = _linha_da_fonte(
        caminho, "NPS/CSAT", _NPS_ALIASES, opcionais=opcionais)
    ausentes = [campo for campo in _REQUIRED_SOURCE if campo not in indices]
    if ausentes:
        raise ErroValidacao(["NPS/CSAT: faltam colunas obrigatórias: " + ", ".join(ausentes) + "."])
    return aba, linha_cab, indices, df


def _valor(row, indices, campo):
    coluna = indices.get(campo)
    return row[coluna] if coluna is not None and coluna < len(row) else None


def _mes_nome(mes):
    return next(nome.title() for nome, numero in _MONTHS.items() if numero == mes)


def _cabecalho_destino(relatorio):
    wb = abrir_excel(relatorio)
    try:
        nomes_base = [s for s in wb.sheet_names
                      if "base nps" in normalizar(s) and "geral" not in normalizar(s)]
        if not nomes_base:
            # Algumas famílias não chamam a aba "Base NPS"; procure schema
            # detalhado em qualquer aba sem aceitar páginas apenas de resumo.
            nomes_base = list(wb.sheet_names)
        candidatos = []
        for aba in nomes_base:
            df = ler_aba(wb, aba, nrows=35)
            for idx, row in enumerate(linhas_dataframe(df), 1):
                colunas, campos = {}, set()
                for col, valor in enumerate(row, 1):
                    texto = str(valor).strip() if not _vazio(valor) else ""
                    if not texto:
                        continue
                    nome = texto
                    if nome in colunas:
                        nome = f"{texto}__{col}"
                    colunas[nome] = col
                    campo = m.campo_gravacao("NPS_BASE", texto)
                    if campo:
                        campos.add(campo)
                if "data_pesquisa" in campos and "nps" in campos and len(campos) >= 4:
                    candidatos.append((aba, idx, colunas, df))
                    break
        if len(candidatos) != 1:
            if not candidatos:
                raise ErroValidacao(["Relatório: não foi encontrado um destino detalhado NPS/CSAT reconhecível."])
            nomes = ", ".join(item[0] for item in candidatos)
            raise ErroValidacao([f"Relatório: há mais de uma aba Base NPS possível ({nomes}); seleção ambígua."])
        aba, cabecalho, colunas, df = candidatos[0]
        df = ler_aba(wb, aba)
        primeira_livre = cabecalho + 1
        for num in range(cabecalho + 1, len(df) + 1):
            row = tuple(df.iloc[num - 1].tolist())
            if any(col <= len(row) and not _vazio(row[col - 1]) for col in colunas.values()):
                primeira_livre = num + 1
        tabela = ""
        try:
            for nome, ref in _tabelas_por_aba_xlsx(relatorio).get(aba, {}).get("tabelas", ()):
                _min_col, min_row, max_col, _max_row = range_boundaries(ref)
                if min_row == cabecalho and max_col >= max(colunas.values()):
                    tabela = nome
                    break
        except Exception:
            pass
        return DestinoInfo(aba, tabela, cabecalho, colunas, primeira_livre), df
    finally:
        wb.close()


def _linhas_existentes(df, destino, periodo, selecao):
    campo_data = next((col for col in destino.colunas
                       if m.campo_gravacao("NPS_BASE", col) == "data_pesquisa"), None)
    if campo_data is None:
        raise ErroValidacao(["Relatório: a Base NPS precisa ter a coluna Data Pesquisa para delimitar reprocessamentos."])
    campo_cliente = next((col for col in destino.colunas
                          if m.campo_gravacao("NPS_BASE", col) == "cliente"), None)
    campo_contrato = next((col for col in destino.colunas
                           if m.campo_gravacao("NPS_BASE", col) == "contrato"), None)
    campo_plano = next((col for col in destino.colunas
                        if m.campo_gravacao("NPS_BASE", col) == "plano"), None)
    if selecao is None:
        raise ErroValidacao(["NPS/CSAT: seleção cliente/grupo ausente; não é possível delimitar a substituição."])
    idx_data = destino.colunas[campo_data] - 1
    idx_cliente = destino.colunas[campo_cliente] - 1 if campo_cliente else None
    idx_contrato = destino.colunas[campo_contrato] - 1 if campo_contrato else None
    idx_plano = destino.colunas[campo_plano] - 1 if campo_plano else None
    cardif = normalizar(selecao.cliente) == "cardif"
    token_cliente = _token_bloco(selecao)
    nome_aba_compacto = _compacto(normalizar(destino.aba))
    aba_dedicada_cliente = bool(
        token_cliente and token_cliente in nome_aba_compacto
        and "geral" not in normalizar(destino.aba)
    )
    rows, data_rows = [], []
    for i in range(destino.linha_cabecalho, len(df)):
        row = tuple(df.iloc[i].tolist())
        if not any(col <= len(row) and not _vazio(row[col - 1]) for col in destino.colunas.values()):
            continue
        numero_excel = i + 1
        data_rows.append(numero_excel)
        dt, _ = _parse_data(row[idx_data] if idx_data < len(row) else None)
        if dt and (dt.year, dt.month) == periodo:
            if cardif:
                if idx_plano is None:
                    raise ErroValidacao([
                        "NPS/CSAT: a Base NPS já contém dados de Cardif para esta competência, "
                        "mas não guarda a coluna Plano; não é seguro separar BRB, NEON e MAGALU "
                        "para substituição. Use uma cópia limpa do modelo."
                    ])
                plano = row[idx_plano] if idx_plano < len(row) else None
                grupo = _grupo_da_pesquisa(selecao, None, plano)
                if not grupo:
                    raise ErroValidacao([
                        "NPS/CSAT: há uma linha Cardif existente sem Plano reconhecido; "
                        "não é seguro delimitar a substituição."
                    ])
                if grupo != selecao.grupo:
                    continue
                rows.append(numero_excel)
                continue
            if idx_cliente is None or idx_contrato is None:
                if aba_dedicada_cliente:
                    # A aba específica (ex.: “Base NPS e CSAT Marisa”) é o
                    # limite do recorte; a aba Base NPS Geral é descoberta
                    # separadamente e nunca é selecionada para essa gravação.
                    rows.append(numero_excel)
                    continue
                raise ErroValidacao([
                    "NPS/CSAT: a aba contém dados deste mês, mas não possui Cliente e Contrato/Programa "
                    "para delimitar o recorte com segurança; nada foi substituído."
                ])
            cliente = row[idx_cliente] if idx_cliente < len(row) else None
            contrato = row[idx_contrato] if idx_contrato < len(row) else None
            if not _cliente_corresponde(selecao, cliente):
                continue
            if _vazio(contrato):
                raise ErroValidacao([
                    f"NPS/CSAT: há uma linha do cliente selecionado na competência {periodo[1]:02d}/{periodo[0]} "
                    "sem Contrato/Programa; não é possível delimitar o reprocessamento."
                ])
            if selecao.grupo:
                grupo = _grupo_da_pesquisa(selecao, contrato, None)
                if not grupo:
                    raise ErroValidacao([
                        f"NPS/CSAT: contrato existente '{contrato}' não pode ser classificado em um grupo; "
                        "não é seguro substituir o mês."
                    ])
                if grupo != selecao.grupo:
                    continue
            rows.append(numero_excel)
    return tuple(rows), tuple(data_rows)


def _token_bloco(selecao):
    if normalizar(selecao.cliente) == "cardif":
        return "cardif"
    if selecao.grupo:
        return "".join(ch for ch in normalizar(selecao.grupo) if ch.isalnum())
    return {
        "benemed": "benemed",
        "marisa": "marisa",
        "supermercado lopes": "lopes",
        "vc pode": "vcpode",
        "mok": "mok",
        "mok do brasil": "mok",
    }.get(selecao.cliente, "")


def _compacto(texto):
    return "".join(ch for ch in normalizar(texto) if ch.isalnum())


def _meses_linha(row):
    return {numero: i + 1 for i, valor in enumerate(row)
            if (numero := _MONTHS.get(normalizar(valor))) is not None}


def _rotulo(row):
    return normalizar(" ".join(str(v) for v in row[:3] if not _vazio(v)))


def _linhas_metricas(matriz, header_idx, limite=14):
    saida = {}
    for r in range(header_idx + 1, min(len(matriz), header_idx + limite + 1)):
        if len(_meses_linha(matriz[r])) >= 6:
            break
        label = _rotulo(matriz[r])
        if not label:
            continue
        if "promotor" in label:
            saida.setdefault("promotores", r)
        elif "neutro" in label:
            saida.setdefault("neutros", r)
        elif "detrator" in label or "defrator" in label:
            saida.setdefault("detratores", r)
        elif label == "nps" or label.endswith(" nps") or label.startswith("nps "):
            saida.setdefault("nps", r)
        elif ("pesquisa" in label and "respond" in label
              and "tentad" not in label and "tentativ" not in label
              and "realizad" not in label):
            saida.setdefault("respondidas", r)
        elif "pesquisa" in label and any(token in label
                                          for token in ("tentad", "tentativ", "realizad")):
            saida.setdefault("tentativas", r)
        elif ("retorno" in label or "taxa de resposta" in label
              or ("aderencia" in label and "resposta" in label)):
            saida.setdefault("taxa_retorno", r)
    return saida


def _numero(valor):
    if _vazio(valor) or isinstance(valor, bool):
        return None
    try:
        numero = float(str(valor).strip().replace("%", "").replace(",", "."))
    except (TypeError, ValueError, OverflowError):
        return None
    return numero if math.isfinite(numero) else None


def _texto_celula(valor):
    return "" if _vazio(valor) else normalizar(valor)


def _ler_quadros_nps(caminho):
    """Lê os quadros de resumo da aba Consolidado do arquivo de NPS.

    Cada quadro tem as linhas Promotores, Neutros e Detratores na mesma coluna,
    um título logo acima e, às vezes, o mês acima do título. O layout varia,
    então os quadros são localizados por rótulo e título, nunca por célula fixa.
    Devolve ``[{titulo, mes, promotores, neutros, detratores, linha}]``; sem aba
    Consolidado, a lista sai vazia.
    """
    if not caminho:
        return []
    wb = abrir_excel(caminho)
    try:
        aba = next((nome for nome in wb.sheet_names
                    if "consolidado" in normalizar(nome)), None)
        if aba is None:
            return []
        matriz = [list(row) for row in linhas_dataframe(ler_aba(wb, aba))]
    finally:
        wb.close()

    def celula(r, c):
        if 0 <= r < len(matriz) and 0 <= c < len(matriz[r]):
            return matriz[r][c]
        return None

    quadros = []
    for r, row in enumerate(matriz):
        for c, valor in enumerate(row):
            if (_texto_celula(valor) != "promotores"
                    or _texto_celula(celula(r + 1, c)) != "neutros"
                    or _texto_celula(celula(r + 2, c)) != "detratores"):
                continue
            # Quantidades: primeira coluna à direita com número. Neutros e
            # Detratores usam a mesma coluna (a seguinte é a dos percentuais).
            col_qtd = next((k for k in range(c + 1, len(row))
                            if _numero(row[k]) is not None), None)
            if col_qtd is None:
                continue
            contagens = []
            for k in range(3):
                bruto = celula(r + k, col_qtd)
                numero = _numero(bruto)
                if numero is None and not _vazio(bruto):
                    break
                contagens.append(int(round(numero or 0)))
            if len(contagens) != 3:
                continue
            titulo, linha_titulo = "", None
            for k in range(r - 1, max(-1, r - 4), -1):
                texto = _texto_celula(celula(k, c))
                if not texto or texto in _MONTHS:
                    continue
                if texto in {"nps", "detratores", "neutros", "promotores"}:
                    break  # rótulo do quadro de cima: este não tem título
                if isinstance(celula(k, c), str):
                    titulo = " ".join(celula(k, c).split())
                    linha_titulo = k
                break
            mes = None
            if linha_titulo is not None:
                mes = _MONTHS.get(_texto_celula(celula(linha_titulo - 1, c)))
            quadros.append({
                "titulo": titulo, "mes": mes,
                "promotores": contagens[0], "neutros": contagens[1],
                "detratores": contagens[2], "linha": r + 1,
            })
    return quadros


def _eh_benemed(selecao):
    return (normalizar(selecao.cliente) == "benemed"
            or (normalizar(selecao.cliente).replace(" ", "") == "e+saude"
                and normalizar(selecao.grupo) == "benemed"))


def _eh_mok(selecao):
    return normalizar(selecao.cliente) in {"mok", "mok do brasil"}


def _referencias_frequencia(relatorio, periodo, selecao, frequencia_prevista=None):
    """Lê denominadores históricos mensais para identificar blocos não gerais."""
    eplus_77med = (selecao.cliente == "e+saude"
                   and normalizar(selecao.grupo) == "77med")
    wb = abrir_excel(relatorio)
    referencias = {}
    try:
        abas_frequencia = [aba for aba in wb.sheet_names
                           if "frequencia" in normalizar(aba)]
        if eplus_77med:
            preferidas = [aba for aba in abas_frequencia
                          if normalizar(aba).lstrip("% ").strip() == "frequencia de uso"]
        elif normalizar(selecao.cliente) in {"santander", "mok"}:
            preferidas = [aba for aba in abas_frequencia
                          if "frequencia servico" in normalizar(aba)]
        else:
            preferidas = [aba for aba in abas_frequencia
                          if "frequencia de uso" in normalizar(aba)]
        # Alguns templates (como Marisa) só possuem a aba de Frequência Serviço.
        # Nesses casos, usa-se a única fonte disponível em vez de deixar o mês sem denominador.
        if preferidas:
            abas_frequencia = preferidas
        for aba in abas_frequencia:
            matriz = [list(row) for row in linhas_dataframe(ler_aba(wb, aba, nrows=100))]
            meses = next((_meses_linha(row) for row in matriz
                          if len(_meses_linha(row)) >= 6), {})
            if not meses:
                continue
            for mes, coluna_1based in meses.items():
                coluna = coluna_1based - 1
                if eplus_77med:
                    categorias = {}
                    for row in matriz:
                        label = _rotulo(row)
                        valor = _numero(row[coluna] if coluna < len(row) else None)
                        if valor is None:
                            continue
                        if "orientacao saude" in label:
                            categorias.setdefault("orientacao", valor)
                        if "teleconsultas" in label or "consultas online" in label:
                            categorias.setdefault("teleconsultas", valor)
                    if {"orientacao", "teleconsultas"} <= set(categorias):
                        referencias.setdefault(mes, []).append({
                            "valor": categorias["orientacao"] + categorias["teleconsultas"],
                            "aba": aba,
                            "metodo": "Orientação Saúde + Teleconsultas",
                        })
                else:
                    for row in matriz:
                        if "total geral" not in _rotulo(row):
                            continue
                        valor = _numero(row[coluna] if coluna < len(row) else None)
                        if valor is not None and valor > 0:
                            referencias.setdefault(mes, []).append({
                                "valor": valor, "aba": aba, "metodo": "Total Geral"})
                            break
    finally:
        wb.close()
    # A prévia principal já sabe quais registros entrarão em Frequência. Use o
    # Total Geral que será efetivamente gravado para a competência atual, em vez
    # de depender de uma célula vazia/cache desatualizado do modelo original.
    prevista = frequencia_prevista or {}
    if eplus_77med:
        valor_previsto = (prevista.get("total_77med_por_mes", {})
                          .get(periodo[1]))
        metodo = "Orientação Saúde + Teleconsultas (simulação)"
    else:
        por_grupo = prevista.get("total_geral_por_mes_por_grupo", {})
        grupo = "ubs" if normalizar(selecao.grupo) == "ubs" else "padrao"
        valor_previsto = por_grupo.get(grupo, {}).get(periodo[1])
        if valor_previsto is None:
            valor_previsto = prevista.get("total_geral_por_mes", {}).get(periodo[1])
        metodo = "Total Geral (simulação)"
    valor_previsto = _numero(valor_previsto)
    if valor_previsto is not None and valor_previsto > 0:
        referencias[periodo[1]] = [{
            "valor": valor_previsto,
            "aba": "Frequência prevista para a saída",
            "metodo": metodo,
        }]
    return referencias


_ROTULOS_GERAL = {"geral", "rms geral", "nps geral"}
_TITULO_QUADRO_GERAL = "rede mais saude"


def _rotulo_eh_geral(valor):
    label = normalizar(valor)
    compacto = _compacto(label)
    return (label in _ROTULOS_GERAL or "rmsgeral" in compacto
            or ("nps" in compacto and "geral" in compacto))


def _rotulo_cabecalho(row):
    """Texto antes do primeiro mês na linha dos meses (cabeçalho da Tabela)."""
    textos = []
    for valor in row[:3]:
        if _texto_celula(valor) in _MONTHS:
            break
        if not _vazio(valor):
            textos.append(str(valor))
    return normalizar(" ".join(textos))


def _tipo_rotulo(rotulo):
    """Classifica o rótulo do cabeçalho: ``geral``, ``sem_rotulo`` ou ``cliente``."""
    if _rotulo_eh_geral(rotulo):
        return "geral"
    # "Coluna1", "Coluna2"... é o nome automático do Excel: tabela sem rótulo.
    if not rotulo or re.fullmatch(r"coluna\s*\d+", rotulo):
        return "sem_rotulo"
    return "cliente"


def _bloco_eh_geral(matriz, header_idx):
    """O rótulo do bloco (linha dos meses ou até 3 linhas acima) indica Geral?"""
    if _tipo_rotulo(_rotulo_cabecalho(matriz[header_idx])) == "geral":
        return True
    return any(_rotulo_eh_geral(valor)
               for row in matriz[max(0, header_idx - 3):header_idx]
               for valor in row[:3])


def _abas_resumo_nps(wb):
    abas = [aba for aba in wb.sheet_names
            if ("nps" in normalizar(aba) or "csat" in normalizar(aba))
            and "base" not in normalizar(aba)]
    return abas or list(wb.sheet_names)


def _blocos_nps(relatorio):
    """Lista os blocos mensais de NPS (linha dos meses + P, N, D e NPS)."""
    wb = abrir_excel(relatorio)
    blocos = []
    try:
        for aba in _abas_resumo_nps(wb):
            matriz = [list(row) for row in linhas_dataframe(ler_aba(wb, aba))]
            for header_idx, row in enumerate(matriz):
                meses = _meses_linha(row)
                if len(meses) < 6:
                    continue
                linhas = _linhas_metricas(matriz, header_idx)
                if not all(chave in linhas for chave in
                           ("promotores", "neutros", "detratores", "nps")):
                    continue
                tipo = ("geral" if _bloco_eh_geral(matriz, header_idx)
                        else _tipo_rotulo(_rotulo_cabecalho(row)))
                blocos.append({"aba": aba, "header_idx": header_idx, "meses": meses,
                               "linhas": linhas, "tipo": tipo, "matriz": matriz})
    finally:
        wb.close()
    return blocos


def _quadro_geral(quadros, periodo):
    candidatos = [q for q in quadros if normalizar(q["titulo"]) == _TITULO_QUADRO_GERAL]
    do_mes = [q for q in candidatos if q["mes"] == periodo[1]]
    return (do_mes or candidatos or [None])[0]


def _quadros_do_cliente(quadros, selecao):
    """Quadros próprios do cliente na Consolidado (hoje só o Santander tem)."""
    if selecao.cliente != "santander":
        return []
    return [q for q in quadros if normalizar(q["titulo"]).startswith("santander")]


def _total_quadro(quadro):
    return quadro["promotores"] + quadro["neutros"] + quadro["detratores"]


def _pnd_anterior(bloco, periodo):
    """P + N + D do último mês anterior à competência com as três células numéricas."""
    matriz, linhas = bloco["matriz"], bloco["linhas"]
    for mes in sorted((m_ for m_ in bloco["meses"] if m_ < periodo[1]), reverse=True):
        coluna = bloco["meses"][mes] - 1
        valores = [_numero(matriz[linhas[k]][coluna] if coluna < len(matriz[linhas[k]]) else None)
                   for k in ("promotores", "neutros", "detratores")]
        if all(v is not None for v in valores):
            return mes, sum(valores)
    return None, None


def _classificar_blocos_nps(blocos, selecao, periodo, quadros):
    """Separa os blocos gerais e os que ficam manuais.

    Uma tabela única sem rótulo é decidida pela ordem de grandeza: P + N + D do
    último mês anterior dividido pelo total do quadro geral da Consolidado.
    Devolve ``(gerais, excluir, avisos)``; ``excluir`` são as chaves
    ``(aba, header_idx)`` que não podem ser escolhidas como bloco do cliente.
    """
    gerais = [b for b in blocos if b["tipo"] == "geral"]
    excluir = {(b["aba"], b["header_idx"]) for b in gerais}
    avisos = []
    if len(blocos) != 1 or blocos[0]["tipo"] != "sem_rotulo":
        return gerais, excluir, avisos
    bloco = blocos[0]
    chave = (bloco["aba"], bloco["header_idx"])
    quadro = _quadro_geral(quadros, periodo)
    if selecao.cliente == "santander" or quadro is None:
        # O Santander tem quadros próprios e uma única tabela, que é a dele.
        # Sem quadro geral não há como medir a ordem de grandeza: o bloco
        # segue a escolha de sempre (nome no bloco ou 5% da Frequência).
        return gerais, excluir, avisos
    mes, soma = _pnd_anterior(bloco, periodo)
    total = _total_quadro(quadro)
    if mes is None or total <= 0:
        excluir.add(chave)
        avisos.append(
            f"NPS/CSAT: a tabela de NPS da aba '{bloco['aba']}' não tem rótulo e nenhum mês "
            "anterior tem Promotores, Neutros e Detratores preenchidos; não foi possível saber "
            "se ela é do cliente ou geral. O bloco ficou manual: preencha-o no Excel ou "
            "escreva o nome do cliente ou 'RMS GERAL' no cabeçalho da tabela.")
        return gerais, excluir, avisos
    razao = soma / total
    if 0.5 <= razao <= 2:
        gerais.append(bloco)
        excluir.add(chave)
    elif razao >= 0.2:
        excluir.add(chave)
        avisos.append(
            f"NPS/CSAT: a tabela de NPS da aba '{bloco['aba']}' não tem rótulo e o total de "
            f"{_mes_nome(mes)} ({soma:g}) não indica se ela é do cliente ou geral (total geral "
            f"do mês: {total}). O bloco ficou manual: preencha-o no Excel ou escreva o nome do "
            "cliente ou 'RMS GERAL' no cabeçalho da tabela.")
    return gerais, excluir, avisos


def _contagem_pnd(notas):
    return (sum(1 for n in notas if n >= 9), sum(1 for n in notas if 7 <= n <= 8),
            sum(1 for n in notas if 0 <= n <= 6))


def _metricas_quadros_cliente(quadros, selecao, periodo, contagem_base):
    """Soma os quadros próprios do cliente (Santander) na Consolidado.

    Devolve ``(contagem, avisos, gravar_bloco)``. ``contagem`` é ``(P, N, D)``
    ou ``None`` quando o bloco deve seguir a contagem da Base. Um quadro sem a
    linha do mês herda o mês dos outros quadros do cliente.
    """
    avisos = []
    if selecao.cliente != "santander":
        return None, avisos, True
    proprios = _quadros_do_cliente(quadros, selecao)
    if not proprios:
        avisos.append(
            "NPS/CSAT: o arquivo de NPS não tem quadros do Santander na aba Consolidado; o "
            "bloco foi calculado pela Base. Confira os números no Excel.")
        return None, avisos, True
    meses = {q["mes"] for q in proprios if q["mes"] is not None}
    if len(meses) > 1:
        nomes = ", ".join(_mes_nome(m_) for m_ in sorted(meses))
        avisos.append(
            f"NPS/CSAT: os quadros do Santander são de meses diferentes ({nomes}); o bloco do "
            "Santander não foi alterado. Confira o arquivo de NPS.")
        return None, avisos, False
    if not meses:
        avisos.append(
            "NPS/CSAT: os quadros do Santander não informam o mês; foi considerada a "
            f"competência da Base ({_mes_nome(periodo[1])}/{periodo[0]}). Confira no Excel.")
    elif meses != {periodo[1]}:
        avisos.append(
            f"NPS/CSAT: os quadros do Santander são de {_mes_nome(next(iter(meses)))}, mas a "
            f"competência da Base é {_mes_nome(periodo[1])}/{periodo[0]}; o bloco do Santander "
            "não foi alterado. Confira se o arquivo de NPS é do mês certo.")
        return None, avisos, False
    contagem = tuple(sum(q[k] for q in proprios)
                     for k in ("promotores", "neutros", "detratores"))
    if contagem != tuple(contagem_base):
        avisos.append(
            "NPS/CSAT: a soma dos quadros do Santander (Promotores/Neutros/Detratores "
            f"{'/'.join(map(str, contagem))}) é diferente da contagem do Santander na Base "
            f"({'/'.join(map(str, contagem_base))}). O bloco recebeu a soma dos quadros; "
            "confira o arquivo de NPS.")
    return contagem, avisos, True


def _updates_bloco_geral(gerais, quadros, periodo, contagem_base):
    """Planeja a coluna do mês do bloco geral a partir do quadro geral.

    Grava P, N e D como números e Respondidas, NPS e % de aderência como
    fórmulas. Realizadas e a coluna Anual não são alteradas. Devolve
    ``(updates, avisos, conflitos, descricao)``.
    """
    updates, avisos, conflitos = [], [], []
    if not gerais:
        return updates, avisos, conflitos, ""
    if len(gerais) > 1:
        nomes = ", ".join(sorted({b["aba"] for b in gerais}))
        avisos.append(f"NPS/CSAT: há mais de um bloco geral ({nomes}); nenhum foi alterado. "
                      "Preencha o bloco geral no Excel.")
        return updates, avisos, conflitos, ""
    bloco = gerais[0]
    quadro = _quadro_geral(quadros, periodo)
    if quadro is None:
        avisos.append(
            "NPS/CSAT: o arquivo de NPS não tem o quadro 'Rede Mais Saúde' na aba Consolidado; "
            "o bloco geral ficou manual. Preencha-o no Excel ou use o arquivo de NPS com a aba "
            "Consolidado.")
        return updates, avisos, conflitos, ""
    if quadro["mes"] is None:
        avisos.append(
            "NPS/CSAT: o quadro 'Rede Mais Saúde' não informa o mês; foi considerada a "
            f"competência da Base ({_mes_nome(periodo[1])}/{periodo[0]}). Confira no Excel.")
    elif quadro["mes"] != periodo[1]:
        avisos.append(
            f"NPS/CSAT: o quadro 'Rede Mais Saúde' é de {_mes_nome(quadro['mes'])}, mas a "
            f"competência da Base é {_mes_nome(periodo[1])}/{periodo[0]}; o bloco geral não "
            "foi alterado. Confira se o arquivo de NPS é do mês certo.")
        return updates, avisos, conflitos, ""
    coluna = bloco["meses"].get(periodo[1])
    if coluna is None:
        avisos.append(f"NPS/CSAT: mês {_mes_nome(periodo[1])} não localizado no bloco geral; "
                      "o bloco geral não foi alterado.")
        return updates, avisos, conflitos, ""
    aba, matriz, rows = bloco["aba"], bloco["matriz"], bloco["linhas"]
    col = get_column_letter(coluna)
    prom, neu, det = (rows[k] + 1 for k in ("promotores", "neutros", "detratores"))
    for chave, linha in (("promotores", prom), ("neutros", neu), ("detratores", det)):
        updates.append((aba, f"{col}{linha}", quadro[chave]))
        atual = matriz[linha - 1][coluna - 1] if coluna <= len(matriz[linha - 1]) else None
        if not _vazio(atual):
            conflitos.append(f"{aba}!{col}{linha} (bloco geral)")
    soma = (f"SUM({col}{prom}:{col}{det})" if (neu, det) == (prom + 1, prom + 2)
            else f"{col}{prom}+{col}{neu}+{col}{det}")
    if "respondidas" in rows:
        updates.append((aba, f"{col}{rows['respondidas'] + 1}", FormulaPlanejada(soma)))
    updates.append((aba, f"{col}{rows['nps'] + 1}", FormulaPlanejada(
        f'IFERROR(100*({col}{prom}-{col}{det})/({col}{prom}+{col}{neu}+{col}{det}),"")')))
    if {"taxa_retorno", "respondidas", "tentativas"} <= set(rows):
        updates.append((aba, f"{col}{rows['taxa_retorno'] + 1}", FormulaPlanejada(
            f'IFERROR({col}{rows["respondidas"] + 1}/{col}{rows["tentativas"] + 1},"")')))
    valores_quadro = (quadro["promotores"], quadro["neutros"], quadro["detratores"])
    if tuple(contagem_base) != valores_quadro:
        avisos.append(
            "NPS/CSAT: o quadro 'Rede Mais Saúde' (Promotores/Neutros/Detratores "
            f"{'/'.join(map(str, valores_quadro))}) é diferente da contagem de todas as "
            f"pesquisas válidas da Base ({'/'.join(map(str, contagem_base))}). O bloco geral "
            "recebeu o quadro; confira o arquivo de NPS.")
    descricao = (f"{aba} — {_mes_nome(periodo[1])}: "
                 f"{'/'.join(map(str, valores_quadro))} (Promotores/Neutros/Detratores)")
    return updates, avisos, conflitos, descricao


def _selecionar_bloco_nps(relatorio, selecao, periodo, frequencia_prevista=None,
                          excluir=()):
    """Escolhe um único bloco cujo volume de tentativas corresponde à Frequência.

    Blocos gerais e as chaves ``(aba, header_idx)`` em ``excluir`` nunca são
    escolhidos como bloco do cliente.
    """
    referencias = _referencias_frequencia(
        relatorio, periodo, selecao, frequencia_prevista=frequencia_prevista)
    e_santander = selecao.cliente == "santander"
    wb = abrir_excel(relatorio)
    candidatos = []
    try:
        for aba in _abas_resumo_nps(wb):
            matriz = [list(row) for row in linhas_dataframe(ler_aba(wb, aba))]
            for header_idx, row in enumerate(matriz):
                meses = _meses_linha(row)
                if len(meses) < 6:
                    continue
                linhas = _linhas_metricas(matriz, header_idx)
                if not all(chave in linhas for chave in
                           ("promotores", "neutros", "detratores", "nps")):
                    continue
                if _bloco_eh_geral(matriz, header_idx) or (aba, header_idx) in excluir:
                    continue
                context = " ".join(_rotulo(matriz[k])
                                    for k in range(max(0, header_idx - 3), header_idx + 1))
                linha_tentativas = linhas.get("tentativas")
                tentativas_por_mes = {}
                if linha_tentativas is not None:
                    for mes, coluna_1based in meses.items():
                        if mes > periodo[1]:
                            continue
                        coluna = coluna_1based - 1
                        tentativas_por_mes[mes] = _numero(
                            matriz[linha_tentativas][coluna]
                            if coluna < len(matriz[linha_tentativas]) else None)
                tentativas = tentativas_por_mes.get(periodo[1])
                refs_atuais = referencias.get(periodo[1], [])

                def melhor_referencia(valor, refs):
                    validas = [ref for ref in refs if ref["valor"] > 0]
                    if not validas:
                        return None
                    if valor is None:
                        return validas[0]
                    return min(validas, key=lambda ref: abs(valor - ref["valor"]) / ref["valor"])

                # Para a taxa da competência atual, guarda apenas denominadores
                # atuais. A identificação estrutural pode usar o último mês
                # anterior que tenha tentativas e Total Geral preenchidos.
                evidencia = None
                if tentativas is not None and refs_atuais:
                    ref_evidencia = melhor_referencia(tentativas, refs_atuais)
                    evidencia = (periodo[1], tentativas, ref_evidencia)
                else:
                    for mes_anterior in sorted(
                            (mes for mes in meses if mes < periodo[1]), reverse=True):
                        tentativas_ant = tentativas_por_mes.get(mes_anterior)
                        refs_ant = referencias.get(mes_anterior, [])
                        if tentativas_ant is None or not refs_ant:
                            continue
                        ref_ant = melhor_referencia(tentativas_ant, refs_ant)
                        if ref_ant:
                            evidencia = (mes_anterior, tentativas_ant, ref_ant)
                            break
                ancora_atual = tentativas if tentativas is not None else (
                    evidencia[1] if evidencia else None)
                referencia_atual = melhor_referencia(ancora_atual, refs_atuais)
                diferenca = None
                if evidencia and evidencia[2] and evidencia[2]["valor"] > 0:
                    diferenca = abs(evidencia[1] - evidencia[2]["valor"]) / evidencia[2]["valor"]
                candidatos.append({
                    "aba": aba,
                    "header_idx": header_idx,
                    "meses": meses,
                    "linhas": linhas,
                    "contexto": context,
                    "tentativas_linha": linha_tentativas,
                    "tentativas": tentativas,
                    "referencia": referencia_atual,
                    "diferenca": diferenca,
                    "mes_evidencia": evidencia[0] if evidencia else None,
                    "tentativas_evidencia": evidencia[1] if evidencia else None,
                    "referencia_evidencia": evidencia[2] if evidencia else None,
                })
    finally:
        wb.close()

    elegiveis = []
    tag = _token_bloco(selecao)
    for bloco in candidatos:
        if e_santander:
            if (bloco["tentativas"] is not None or bloco["referencia"] is not None
                    or bloco["referencia_evidencia"] is not None):
                elegiveis.append(bloco)
        elif tag and tag in _compacto(bloco["contexto"]):
            # O nome explícito do cliente no bloco é uma identificação mais
            # forte que a semelhança aproximada de contagens. A tolerância de
            # 5% continua como fallback para modelos sem rótulo específico.
            elegiveis.append(bloco)
        elif bloco["diferenca"] is not None and bloco["diferenca"] <= 0.05:
            elegiveis.append(bloco)
    if len(elegiveis) > 1:
        if e_santander:
            # Santander tem uma única seção mensal; se aparecer mais de uma,
            # não escolhemos silenciosamente entre blocos concorrentes.
            return None, "NPS/CSAT: Santander foi autorizado como similar, mas há mais de um bloco não geral; nenhum será alterado."
        tagged = [bloco for bloco in elegiveis
                  if tag and tag in _compacto(bloco["contexto"])]
        if len(tagged) == 1:
            return tagged[0], ""
        if tagged:
            elegiveis = tagged
        com_diferenca = [bloco for bloco in elegiveis
                         if bloco["diferenca"] is not None]
        if not com_diferenca:
            return None, "NPS/CSAT: mais de um bloco específico foi identificado; o resumo permanece manual por segurança."
        melhor = min(bloco["diferenca"] for bloco in com_diferenca)
        melhores = [bloco for bloco in com_diferenca
                    if abs(bloco["diferenca"] - melhor) < 1e-9]
        elegiveis = melhores
    if len(elegiveis) == 1:
        return elegiveis[0], ""
    if not candidatos:
        return None, "NPS/CSAT: não há bloco mensal do cliente reconhecível; o bloco do cliente permanece manual."
    if len(elegiveis) > 1:
        return None, "NPS/CSAT: mais de um bloco corresponde à frequência; o resumo permanece manual por segurança."
    if not referencias:
        return None, "NPS/CSAT: não foi possível ler o denominador da Frequência; o bloco do cliente não será alterado."
    return None, "NPS/CSAT: tentativas não compatíveis com a Frequência do mês dentro do limite de 5%; o bloco do cliente permanece manual."


def _rotulo_primeira_coluna(row):
    return normalizar(next((valor for valor in row[:3] if not _vazio(valor)), ""))


def _updates_indicadores_benemed(relatorio, periodo):
    """Reaplica, só na competência atual, os vínculos mensais do modelo Benemed."""
    wb = abrir_excel(relatorio)
    try:
        aba = next((nome for nome in wb.sheet_names
                    if "indicadores mensais" in normalizar(nome)), None)
        if not aba:
            return []
        matriz = [list(row) for row in linhas_dataframe(ler_aba(wb, aba))]
    finally:
        wb.close()
    header = next(((_meses_linha(row), idx) for idx, row in enumerate(matriz)
                   if len(_meses_linha(row)) >= 6), None)
    if not header:
        return []
    meses, _header_idx = header
    coluna_mes = meses.get(periodo[1])
    if not coluna_mes:
        return []
    col = get_column_letter(coluna_mes)
    linhas = {}
    for idx, row in enumerate(matriz):
        label = _rotulo_primeira_coluna(row)
        if label.startswith("% de registros"):
            linhas.setdefault("registros", idx + 1)
        elif label.startswith("nps"):
            linhas.setdefault("nps", idx + 1)
        elif "satisfacao geral" in label:
            linhas.setdefault("satisfacao", idx + 1)
        elif "reclamacoes procedentes" in label:
            linhas.setdefault("reclamacoes", idx + 1)
        elif "atendimentos totais" in label:
            linhas.setdefault("atendimentos_totais", idx + 1)
        elif "atendimentos registrados" in label:
            linhas.setdefault("atendimentos_crm", idx + 1)
    formulas = []
    if "registros" in linhas and {"atendimentos_crm", "atendimentos_totais"} <= set(linhas):
        formulas.append((aba, f"{col}{linhas['registros']}",
                         FormulaPlanejada(
                             f"{col}{linhas['atendimentos_crm']}/{col}{linhas['atendimentos_totais']}")))
    if "nps" in linhas:
        formulas.append((aba, f"{col}{linhas['nps']}",
                         FormulaPlanejada(f"'NPS e CSAT'!{col}10")))
    if "satisfacao" in linhas:
        formulas.append((aba, f"{col}{linhas['satisfacao']}",
                         FormulaPlanejada(f"'NPS e CSAT'!{col}19")))
    if "reclamacoes" in linhas:
        formulas.append((aba, f"{col}{linhas['reclamacoes']}",
                         FormulaPlanejada(f"'Reclamações'!{col}10")))
    return formulas


def _updates_slas_mok(relatorio, periodo, aba_resumo, nps_row, satisfacao_row):
    """Vincula NPS e Satisfação Geral do MOK à aba mensal de SLAs."""
    wb = abrir_excel(relatorio)
    try:
        aba = next((nome for nome in wb.sheet_names
                    if "slas mensal" in normalizar(nome)), None)
        if not aba:
            return []
        matriz = [list(row) for row in linhas_dataframe(ler_aba(wb, aba))]
    finally:
        wb.close()
    header = next(((_meses_linha(row), idx) for idx, row in enumerate(matriz)
                   if len(_meses_linha(row)) >= 6), None)
    if not header:
        return []
    meses, _header_idx = header
    coluna_mes = meses.get(periodo[1])
    if not coluna_mes:
        return []
    col = get_column_letter(coluna_mes)
    linhas = {}
    for idx, row in enumerate(matriz):
        label = _rotulo_primeira_coluna(row)
        if label == "nps" or label.startswith("nps "):
            linhas.setdefault("nps", idx + 1)
        elif "satisfacao geral" in label:
            linhas.setdefault("satisfacao", idx + 1)
    referencia_aba = aba_resumo.replace("'", "''")
    formulas = []
    if "nps" in linhas:
        formulas.append((aba, f"{col}{linhas['nps']}",
                         FormulaPlanejada(f"'{referencia_aba}'!{col}{nps_row}")))
    if "satisfacao" in linhas and satisfacao_row:
        formulas.append((aba, f"{col}{linhas['satisfacao']}",
                         FormulaPlanejada(f"'{referencia_aba}'!{col}{satisfacao_row}")))
    return formulas


def _localizar_resumo(relatorio, selecao, periodo, metricas, destino, ultima_linha,
                      bloco):
    avisos, updates, conflitos = [], [], []
    if not bloco:
        return updates, ["NPS/CSAT: nenhum bloco específico foi aprovado para atualização."], conflitos
    wb = abrir_excel(relatorio)
    try:
        aba = bloco["aba"]
        matriz = [list(row) for row in linhas_dataframe(ler_aba(wb, aba))]
        header = bloco["header_idx"]
        meses = _meses_linha(matriz[header])
        rows = _linhas_metricas(matriz, header)
        mes, ano = periodo[1], periodo[0]
        mes_col = meses.get(mes)
        if mes_col is None:
            avisos.append(f"NPS/CSAT: mês {_mes_nome(mes)} não localizado no bloco específico; o resumo não foi alterado.")
            return updates, avisos, conflitos
        annual_col = next((i + 1 for i, v in enumerate(matriz[header])
                           if normalizar(v) in {"anual", "ano", str(ano)}), None)
        formula_excel = lambda texto: FormulaPlanejada(texto)
        col_mes = get_column_letter(mes_col)
        valores = {"promotores": metricas["promotores"],
                   "neutros": metricas["neutros"],
                   "detratores": metricas["detratores"]}
        for nome, valor in valores.items():
            updates.append((aba, f"{col_mes}{rows[nome] + 1}", valor))
        if "respondidas" in rows:
            updates.append((aba, f"{col_mes}{rows['respondidas'] + 1}", metricas["respondidas"]))
        else:
            avisos.append("NPS/CSAT: linha 'Pesquisas respondidas' não localizada; os demais indicadores foram atualizados.")
        if "tentativas" in rows:
            # Em blocos específicos, o indicador de tentativas representa o
            # universo do Total Geral (ou a referência equivalente de 77MED),
            # não uma contagem aproximada antiga do template.
            denominador = (bloco["referencia"]["valor"]
                           if bloco["referencia"] else bloco["tentativas"])
            if denominador is not None:
                updates.append((aba, f"{col_mes}{rows['tentativas'] + 1}", denominador))

        prom, neu, det = (rows[k] + 1 for k in ("promotores", "neutros", "detratores"))
        nps_row = rows["nps"] + 1
        updates.append((aba, f"{col_mes}{nps_row}", formula_excel(
            f'IFERROR(100*({col_mes}{prom}-{col_mes}{det})/({col_mes}{prom}+{col_mes}{neu}+{col_mes}{det}),"")')))
        if "taxa_retorno" in rows and "respondidas" in rows and "tentativas" in rows:
            resp = rows["respondidas"] + 1
            tent = rows["tentativas"] + 1
            updates.append((aba, f"{col_mes}{rows['taxa_retorno'] + 1}",
                            formula_excel(f"({col_mes}{resp}/{col_mes}{tent})")))

        if annual_col:
            col_anual = get_column_letter(annual_col)
            for nome, linha in (("promotores", prom), ("neutros", neu),
                                ("detratores", det)):
                updates.append((aba, f"{col_anual}{linha}", formula_excel(f"SUM(C{linha}:N{linha})")))
            if "respondidas" in rows:
                resp = rows["respondidas"] + 1
                updates.append((aba, f"{col_anual}{resp}", formula_excel(f"SUM(C{resp}:N{resp})")))
            if "tentativas" in rows:
                tent = rows["tentativas"] + 1
                updates.append((aba, f"{col_anual}{tent}", formula_excel(f"SUM(C{tent}:N{tent})")))
            updates.append((aba, f"{col_anual}{nps_row}", formula_excel(
                f'IFERROR(100*({col_anual}{prom}-{col_anual}{det})/({col_anual}{prom}+{col_anual}{neu}+{col_anual}{det}),"")')))
        else:
            avisos.append("NPS/CSAT: coluna Anual não localizada; totais anuais não foram reescritos.")

        # CSAT é preenchido manualmente pelo agente; não atualizar as notas,
        # Satisfação com Telemedicina nem Satisfação Geral por fórmula.
        avisos.append("NPS/CSAT: CSAT permanece manual e não foi atualizado.")

        if _eh_benemed(selecao):
            updates.extend(_updates_indicadores_benemed(relatorio, periodo))

        for sheet, coord, _value in updates:
            if sheet != aba:
                continue
            col_letters = "".join(ch for ch in coord if ch.isalpha())
            row_num = int("".join(ch for ch in coord if ch.isdigit()))
            col_num = column_index_from_string(col_letters)
            if row_num <= len(matriz) and col_num <= len(matriz[row_num - 1]):
                if not _vazio(matriz[row_num - 1][col_num - 1]):
                    conflitos.append(coord)
        return updates, avisos, sorted(set(conflitos))
    finally:
        wb.close()


def simular_nps(relatorio, caminho_nps, selecao, frequencia_prevista=None):
    """Lê e valida NPS sem modificar arquivos; produz prévia e plano OOXML."""
    resultado = ResultadoNPS()
    resultado.selecao = selecao
    if not caminho_nps:
        return resultado

    aba, linha_cab, indices, df = _ler_fonte(caminho_nps)
    linhas = list(linhas_dataframe(df))
    registros_fonte = []
    datas_completas = []
    datas_parciais = []
    for idx, row in enumerate(linhas):
        if idx < linha_cab:
            continue
        raw = _valor(row, indices, "data_pesquisa")
        dt, parcial = _parse_data(raw)
        if dt:
            datas_completas.append(dt)
        elif parcial:
            datas_parciais.append(parcial)
        registros_fonte.append((idx + 1, row, raw, dt, parcial))
    anos = {dt.year for dt in datas_completas}
    ano_inferido = next(iter(anos)) if len(anos) == 1 else None
    if datas_parciais and not ano_inferido:
        raise ErroValidacao(["NPS/CSAT: há datas sem ano e nenhuma competência anual inequívoca para inferi-lo."])

    periodos = set()
    dados_parseados = []
    for linha, row, raw, dt, parcial in registros_fonte:
        if dt is None and parcial and ano_inferido:
            dt, _ = _parse_data(f"{parcial[0]:02d}/{parcial[1]:02d}/{ano_inferido}")
        if dt:
            periodos.add((dt.year, dt.month))
        dados_parseados.append((linha, row, raw, dt))
    if len(periodos) > 1:
        nomes = ", ".join(f"{mes:02d}/{ano}" for ano, mes in sorted(periodos))
        raise ErroValidacao([f"NPS/CSAT: a fonte contém mais de uma competência ({nomes}); selecione um arquivo mensal."])
    if not periodos:
        raise ErroValidacao(["NPS/CSAT: não há Data da Pesquisa válida para identificar a competência."])
    periodo = next(iter(periodos))
    resultado.periodo = periodo
    resultado.mes_nome = _mes_nome(periodo[1])

    # Bloco geral: recebe o quadro "Rede Mais Saúde" da aba Consolidado.
    quadros = _ler_quadros_nps(caminho_nps)
    resultado.quadros = quadros
    notas_todas = [nota for _linha, row, _raw, dt in dados_parseados
                   if dt and (dt.year, dt.month) == periodo
                   and (nota := _nota_nps(_valor(row, indices, "nps"))) is not None]
    blocos = _blocos_nps(relatorio)
    gerais, excluir, avisos_blocos = _classificar_blocos_nps(
        blocos, selecao, periodo, quadros)
    resultado.avisos.extend(avisos_blocos)
    updates_geral, avisos_geral, conflitos_geral, resultado.bloco_geral = (
        _updates_bloco_geral(gerais, quadros, periodo, _contagem_pnd(notas_todas)))
    resultado.avisos.extend(avisos_geral)

    bloco_resumo, aviso_bloco = _selecionar_bloco_nps(
        relatorio, selecao, periodo, frequencia_prevista=frequencia_prevista,
        excluir=excluir)
    if bloco_resumo is None:
        resultado.avisos.append(aviso_bloco)
        resultado.updates_resumo = updates_geral
        resultado.conflitos = conflitos_geral
        resultado.exige_confirmacao = bool(resultado.conflitos)
        return resultado
    evidencia = bloco_resumo.get("referencia_evidencia") or {}
    evidencia_txt = ""
    if evidencia and bloco_resumo.get("mes_evidencia"):
        evidencia_txt = (
            f"; validação estrutural em {_mes_nome(bloco_resumo['mes_evidencia'])}: "
            f"{bloco_resumo['tentativas_evidencia']:g} vs {evidencia['valor']:g} "
            f"(diferença {bloco_resumo['diferenca']:.1%})"
        )
    resultado.bloco_resumo = (
        f"{bloco_resumo['aba']} — tentativas "
        f"{bloco_resumo['tentativas'] if bloco_resumo['tentativas'] is not None else 'não informadas'}; "
        f"referência {bloco_resumo['referencia']['valor'] if bloco_resumo['referencia'] else 'indisponível'}"
        f"{evidencia_txt}"
    )

    destino, df_destino = _cabecalho_destino(relatorio)
    resultado.destino = destino
    linhas_mes, linhas_detalhe = _linhas_existentes(df_destino, destino, periodo, selecao)
    resultado.linhas_mes_existentes = linhas_mes
    resultado.linhas_detalhe_existentes = len(linhas_mes)

    from processamento import Ocorrencia
    chaves_vistas = set()
    duplicados = 0
    valid_nps, csat_a, csat_c = [], [], []
    nps_cols = {m.campo_gravacao("NPS_BASE", col) for col in destino.colunas}
    if "plano" in nps_cols and "plano" not in indices:
        resultado.avisos.append("NPS/CSAT: o destino solicita Plano, mas a origem não tem a coluna correspondente; ficará em branco.")
    if "nome" in nps_cols and not _eh_mok(selecao):
        resultado.avisos.append(
            "NPS/CSAT: Nome permanecerá em branco; CPF e Comentário seguem o mapeamento autorizado para a Base NPS/CSAT.")

    for linha, row, raw_date, dt in dados_parseados:
        cliente = _valor(row, indices, "cliente")
        if not _cliente_corresponde(selecao, cliente):
            continue
        resultado.total_identificado += 1
        contrato = _valor(row, indices, "contrato")
        plano = _valor(row, indices, "plano")
        if _vazio(cliente) or _vazio(contrato):
            resultado.pendencias.append(Ocorrencia(
                "NPS/CSAT", linha,
                "Cliente ou Contrato ausente; registro não atribuído ao relatório."))
            continue
        if selecao.grupo:
            grupo = _grupo_da_pesquisa(selecao, contrato, plano)
            if not grupo:
                resultado.pendencias.append(Ocorrencia(
                    "NPS/CSAT", linha,
                    (f"Plano '{plano}' não corresponde a grupo Cardif conhecido; registro não atribuído."
                     if normalizar(selecao.cliente) == "cardif" else
                     f"Contrato '{contrato}' não corresponde a grupo conhecido; registro não atribuído.")))
                continue
            if grupo != selecao.grupo:
                continue
        nps_raw = _valor(row, indices, "nps")
        if isinstance(nps_raw, str) and nps_raw.strip() in {"-", "–", "—", "−"}:
            # Nota dash significa que a pesquisa não respondeu à pergunta NPS:
            # não deve aparecer na Base NPS/CSAT nem nos indicadores agregados.
            continue
        nps_valido = _nota_nps(nps_raw)
        csat_a_raw = _valor(row, indices, "csat_atendimento")
        csat_c_raw = _valor(row, indices, "csat_credenciado")
        csat_a_valido = _nota_csat(csat_a_raw)
        csat_c_valido = _nota_csat(csat_c_raw)
        if dt is None:
            resultado.pendencias.append(Ocorrencia(
                "NPS/CSAT", linha,
                "Data da Pesquisa ausente/ilegível; registro mantido no detalhe, fora dos agregados."))
        if not _vazio(nps_raw) and nps_valido is None:
            resultado.pendencias.append(Ocorrencia(
                "NPS/CSAT", linha,
                f"Nota NPS inválida ({nps_raw}); mantida no detalhe e excluída do agregado."))
        if not _vazio(csat_a_raw) and csat_a_valido is None:
            resultado.pendencias.append(Ocorrencia(
                "NPS/CSAT", linha,
                f"Nota Atendimento inválida ({csat_a_raw}); mantida no detalhe e excluída do CSAT."))
        if not _vazio(csat_c_raw) and csat_c_valido is None:
            resultado.pendencias.append(Ocorrencia(
                "NPS/CSAT", linha,
                f"Nota Credenciado inválida ({csat_c_raw}); mantida no detalhe e excluída do CSAT."))
        date_key = dt.isoformat() if dt else normalizar(raw_date)
        chave = (normalizar(_valor(row, indices, "cpf")), date_key,
                 normalizar(cliente), normalizar(contrato), normalizar(plano),
                 str(nps_raw).strip())
        if chave in chaves_vistas:
            duplicados += 1
            resultado.pendencias.append(Ocorrencia(
                "NPS/CSAT", linha,
                "Possível pesquisa duplicada (CPF, Data da Pesquisa, Cliente, Contrato, Plano e NPS); mantida."))
        chaves_vistas.add(chave)
        csat_telemedicina = (
            math.ceil((csat_a_valido + csat_c_valido) / 2)
            if csat_a_valido is not None and csat_c_valido is not None else None
        )
        campos = {
            "data_pesquisa": dt if dt else raw_date,
            "data_pesquisa_original": raw_date,
            "data_atendimento": _parse_data(_valor(row, indices, "data_atendimento"))[0]
                                 or _valor(row, indices, "data_atendimento"),
            "cliente": cliente,
            "contrato": contrato,
            # Em Marisa o relatório denomina Programa a coluna que deve receber
            # Plano da origem; os demais modelos mantêm o Contrato aprovado.
            "programa": plano if selecao.cliente == "marisa" else contrato,
            "plano": plano,
            "especialidade": _valor(row, indices, "especialidade"),
            "modalidade": _valor(row, indices, "modalidade"),
            "comparecimento": _valor(row, indices, "comparecimento"),
            # O usuário autorizou o preenchimento de Nome exclusivamente no MOK.
            "nome": _valor(row, indices, "nome") if _eh_mok(selecao) else None,
            "cpf": _valor(row, indices, "cpf"),
            "nps": nps_raw,
            "comentario": _valor(row, indices, "comentario"),
            "csat_atendimento": csat_a_raw,
            "csat_credenciado": csat_c_raw,
            "csat_telemedicina": csat_telemedicina,
            "solicitacao": "Teleconsulta",
            "tentativas": None,
            "procedencia": None,
            "avaliacao_tratativas": None,
            "origem": _valor(row, indices, "origem"),
        }
        resultado.registros.append(RegistroNPS(campos, aba, linha))
        if dt and (dt.year, dt.month) == periodo:
            if nps_valido is not None:
                valid_nps.append(nps_valido)
            if csat_a_valido is not None:
                csat_a.append(csat_a_valido)
            if csat_c_valido is not None:
                csat_c.append(csat_c_valido)
    if duplicados:
        resultado.avisos.append(f"NPS/CSAT: {duplicados} possível(is) duplicidade(s) mantida(s) no detalhe; nenhuma foi removida.")
    if not resultado.registros:
        resultado.avisos.append(f"NPS/CSAT: não há pesquisas elegíveis para {selecao.descricao} na competência {resultado.mes_nome}/{periodo[0]}.")

    promotores, neutros, detratores = _contagem_pnd(valid_nps)
    respondidas = len(valid_nps)
    contagem_quadros, avisos_quadros, gravar_bloco = _metricas_quadros_cliente(
        quadros, selecao, periodo, (promotores, neutros, detratores))
    resultado.avisos.extend(avisos_quadros)
    if contagem_quadros is not None:
        promotores, neutros, detratores = contagem_quadros
        respondidas = sum(contagem_quadros)
    nps = ((promotores - detratores) / respondidas) if respondidas else None
    if not valid_nps:
        resultado.avisos.append("NPS/CSAT: nenhuma nota NPS válida; indicador será exibido em branco, não como zero.")
    if not csat_a:
        resultado.avisos.append("NPS/CSAT: nenhuma nota Atendimento válida; CSAT será exibido em branco.")
    if not csat_c:
        resultado.avisos.append("NPS/CSAT: nenhuma nota Credenciado válida; CSAT será exibido em branco.")
    # O Total Geral da competência é o denominador acordado para todos os
    # blocos específicos; em 77MED, ``referencia`` já é Orientação + Teleconsultas.
    tentativas = (bloco_resumo["referencia"]["valor"]
                  if bloco_resumo["referencia"] else bloco_resumo["tentativas"])
    taxa_retorno = (respondidas / tentativas
                    if tentativas is not None and tentativas > 0 else None)
    resultado.metricas = {
        "respondidas": respondidas, "promotores": promotores,
        "neutros": neutros, "detratores": detratores, "nps": nps,
        "tentativas": tentativas,
        "taxa_retorno": taxa_retorno,
        "csat_atendimento": sum(csat_a) / len(csat_a) if csat_a else None,
        "csat_credenciado": sum(csat_c) / len(csat_c) if csat_c else None,
        "csat_atendimento_validas": len(csat_a),
        "csat_credenciado_validas": len(csat_c),
    }
    # Calculada mas ainda não usada; ver "Achados" em PLANO_CLAUDE_CODE.md
    # antes de remover (pode faltar no cálculo de ultima_linha_prevista).
    linhas_nao_mes = [n for n in linhas_detalhe if n not in linhas_mes]  # noqa: F841
    if len(resultado.registros) > len(linhas_mes):
        resultado.ultima_linha_prevista = max(
            [destino.linha_cabecalho, *linhas_detalhe]
        ) + (len(resultado.registros) - len(linhas_mes))
    else:
        resultado.ultima_linha_prevista = max(
            [destino.linha_cabecalho, *linhas_detalhe]
        )
    if gravar_bloco:
        updates, avisos, conflitos = _localizar_resumo(
            relatorio, selecao, periodo, resultado.metricas, destino,
            resultado.ultima_linha_prevista, bloco_resumo)
    else:
        updates, avisos, conflitos = [], [], []
    resultado.updates_resumo = updates + updates_geral
    resultado.avisos.extend(avisos)
    resultado.conflitos = conflitos + conflitos_geral
    if linhas_mes:
        resultado.conflitos.append(
            f"{len(linhas_mes)} linha(s) existentes em {destino.aba}, competência {resultado.mes_nome}/{periodo[0]}"
        )
    resultado.exige_confirmacao = bool(resultado.conflitos)
    return resultado


def _escrever_resumo_nps_xml(zipfile, abas, epoch, resolver_estilo_data, updates):
    """Aplica apenas indicadores em OOXML quando não há detalhe novo a gravar."""
    from gravacao import FormulaExcel, _atualizar_celula
    from openpyxl.utils.cell import coordinate_from_string

    substituicoes = {}
    por_aba = {}
    for aba, coord, valor in updates:
        por_aba.setdefault(aba, []).append((coord, valor))
    for aba, atualizacoes in por_aba.items():
        item = abas.get(normalizar(aba))
        if not item:
            raise ValueError(f"A aba de resumo NPS/CSAT '{aba}' não foi localizada no pacote XLSX.")
        caminho = item[1]
        original = substituicoes.get(caminho, zipfile.read(caminho))
        root = _xml_ler(original)
        sheet = root.find(_q(_NS_MAIN, "sheetData"))
        rows = {int(row.get("r")): row for row in sheet.findall(_q(_NS_MAIN, "row"))
                if (row.get("r") or "").isdigit()}
        for coord, valor in atualizacoes:
            cell = root.find(f".//{_q(_NS_MAIN, 'c')}[@r='{coord}']")
            if cell is None:
                letras, numero = coordinate_from_string(coord)
                row = rows.get(numero)
                if row is None:
                    row = ET.Element(_q(_NS_MAIN, "row"), {"r": str(numero)})
                    sheet.append(row)
                    rows[numero] = row
                cell = ET.Element(_q(_NS_MAIN, "c"), {"r": coord})
                modelo = next((item for item in row.findall(_q(_NS_MAIN, "c"))
                               if item.get("s")), None)
                if modelo is not None:
                    cell.set("s", modelo.get("s"))
                row.append(cell)
                cells = row.findall(_q(_NS_MAIN, "c"))
                cells.sort(key=lambda item: column_index_from_string(
                    "".join(ch for ch in item.get("r", "") if ch.isalpha())))
                for old in list(row):
                    if old.tag == _q(_NS_MAIN, "c"):
                        row.remove(old)
                row.extend(cells)
            if isinstance(valor, FormulaPlanejada):
                valor = FormulaExcel(valor.formula)
            _atualizar_celula(cell, valor, epoch, resolver_estilo_data)
        ordered = list(sheet.findall(_q(_NS_MAIN, "row")))
        ordered.sort(key=lambda row: int(row.get("r", "0")))
        for old in list(sheet):
            if old.tag == _q(_NS_MAIN, "row"):
                sheet.remove(old)
        sheet.extend(ordered)
        substituicoes[caminho] = _xml_serializar(root, original)
    return substituicoes


def escrever_nps_xml(zipfile, abas, epoch, resolver_estilo_data, nps_resultado, resultado,
                     destino_atual, df_destino):
    """Gera substituições XML para detalhe e resumo NPS na cópia de saída."""
    if not nps_resultado:
        return {}
    from gravacao import (
        FormulaExcel, _atualizar_celula, _celula_tem_conteudo, _linha_para_xml,
        _arquivo_tabela, _atualizar_referencia, _valor_gravacao,
    )
    destino = destino_atual
    if nps_resultado.exige_confirmacao and not nps_resultado.autorizar_substituicao:
        raise ErroValidacao([
            "NPS/CSAT encontrou dados existentes do mês escolhido, mas a substituição não foi confirmada."
        ])
    if not nps_resultado.registros:
        return _escrever_resumo_nps_xml(
            zipfile, abas, epoch, resolver_estilo_data, nps_resultado.updates_resumo)
    item = abas.get(normalizar(destino.aba))
    if not item:
        raise ValueError(f"A aba de saída '{destino.aba}' não foi localizada no pacote XLSX.")
    caminho_xml = item[1]
    original = zipfile.read(caminho_xml)
    root = _xml_ler(original)
    sheet_data = root.find(_q(_NS_MAIN, "sheetData"))
    por_numero = {int(row.get("r")): row for row in sheet_data.findall(_q(_NS_MAIN, "row"))
                  if (row.get("r") or "").isdigit()}
    linhas_mes, linhas_detalhe = _linhas_existentes(
        df_destino, destino, nps_resultado.periodo, nps_resultado.selecao)
    month_set = set(linhas_mes)
    # Guarda a última linha antes de retirar o mês, para novos registros nunca
    # ocuparem a posição de outra competência.
    last_real = max(
        [destino.linha_cabecalho] + [n for n, row in por_numero.items()
         if any(_celula_tem_conteudo(c) for c in row.findall(_q(_NS_MAIN, "c")))]
    )
    # Retira do XML as linhas do mês a substituir. As novas respostas serão
    # reconstruídas a partir dos estilos de linhas históricas.
    for numero in linhas_mes:
        row = por_numero.pop(numero, None)
        if row is None:
            continue
        sheet_data.remove(row)
    # Usa os slots existentes do mês e acrescenta novas linhas após todo conteúdo atual.
    slots = list(linhas_mes[:len(nps_resultado.registros)])
    while len(slots) < len(nps_resultado.registros):
        last_real += 1
        slots.append(last_real)
    modelo = None
    anteriores = [n for n in por_numero if n < (min(slots) if slots else destino.primeira_linha_livre)]
    if anteriores:
        modelo = por_numero[max(anteriores)]
    elif por_numero:
        modelo = por_numero[max(por_numero)]
    celulas_modelo = {}
    for numero in sorted(n for n in por_numero if n > destino.linha_cabecalho and n not in month_set):
        row = por_numero[numero]
        for cell in row.findall(_q(_NS_MAIN, "c")):
            col = "".join(ch for ch in cell.get("r", "") if ch.isalpha())
            if col and _celula_tem_conteudo(cell):
                celulas_modelo[column_index_from_string(col)] = cell
    nomes_colunas = list(destino.colunas)
    for numero, registro in zip(slots, nps_resultado.registros):
        valores = [_valor_gravacao("NPS_BASE", nome, registro, destino, numero, resultado)
                   for nome in nomes_colunas]
        _linha_para_xml(sheet_data, numero, destino.colunas, valores, modelo,
                        nomes_colunas, epoch, resolver_estilo_data,
                        celulas_modelo, por_numero)
    rows = list(sheet_data.findall(_q(_NS_MAIN, "row")))
    rows.sort(key=lambda row: int(row.get("r", "0")))
    for old in list(sheet_data):
        if old.tag == _q(_NS_MAIN, "row"):
            sheet_data.remove(old)
    sheet_data.extend(rows)
    last_row = max(slots or [destino.linha_cabecalho])
    dimension = root.find(_q(_NS_MAIN, "dimension"))
    if dimension is not None and dimension.get("ref"):
        min_col, min_row, max_col, max_row = range_boundaries(dimension.get("ref"))
        if last_row > max_row:
            dimension.set("ref", f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{last_row}")
    substituicoes = {caminho_xml: _xml_serializar(root, original)}
    arquivo_tabela = _arquivo_tabela(zipfile, caminho_xml, destino.tabela) if destino.tabela else None
    if arquivo_tabela:
        original_table = zipfile.read(arquivo_tabela)
        table = _xml_ler(original_table)
        ref = table.get("ref")
        if ref and last_row > range_boundaries(ref)[3]:
            nova_ref = _atualizar_referencia(ref, last_row)
            table.set("ref", nova_ref)
            auto = table.find(_q(_NS_MAIN, "autoFilter"))
            if auto is not None:
                auto.set("ref", nova_ref)
        substituicoes[arquivo_tabela] = _xml_serializar(table, original_table)

    # Aplica atualizações específicas; formulas ficam como OOXML, não fórmulas locais.
    por_aba = {}
    for aba, coord, valor in nps_resultado.updates_resumo:
        por_aba.setdefault(aba, []).append((coord, valor))
    for aba, atualizacoes in por_aba.items():
        item = abas.get(normalizar(aba))
        if not item:
            raise ValueError(f"A aba de resumo NPS/CSAT '{aba}' não foi localizada no pacote XLSX.")
        caminho = item[1]
        xml_atual = substituicoes.get(caminho, zipfile.read(caminho))
        root_resumo = _xml_ler(xml_atual)
        sheet = root_resumo.find(_q(_NS_MAIN, "sheetData"))
        rows_resumo = {int(r.get("r")): r for r in sheet.findall(_q(_NS_MAIN, "row"))
                       if (r.get("r") or "").isdigit()}
        for coord, valor in atualizacoes:
            cell = root_resumo.find(f".//{_q(_NS_MAIN, 'c')}[@r='{coord}']")
            if cell is None:
                from openpyxl.utils.cell import coordinate_from_string
                letras, numero = coordinate_from_string(coord)
                row = rows_resumo.get(numero)
                if row is None:
                    row = ET.Element(_q(_NS_MAIN, "row"), {"r": str(numero)})
                    sheet.append(row)
                    rows_resumo[numero] = row
                cell = ET.Element(_q(_NS_MAIN, "c"), {"r": coord})
                modelo_celula = next((c for c in row.findall(_q(_NS_MAIN, "c"))
                                      if c.get("s")), None)
                if modelo_celula is not None:
                    cell.set("s", modelo_celula.get("s"))
                row.append(cell)
                cells = row.findall(_q(_NS_MAIN, "c"))
                cells.sort(key=lambda c: column_index_from_string(
                    "".join(ch for ch in c.get("r", "") if ch.isalpha())))
                for old in list(row):
                    if old.tag == _q(_NS_MAIN, "c"):
                        row.remove(old)
                row.extend(cells)
            if isinstance(valor, FormulaPlanejada):
                valor = FormulaExcel(valor.formula)
            _atualizar_celula(cell, valor, epoch, resolver_estilo_data)
        all_rows = list(sheet.findall(_q(_NS_MAIN, "row")))
        all_rows.sort(key=lambda r: int(r.get("r", "0")))
        for old in list(sheet):
            if old.tag == _q(_NS_MAIN, "row"):
                sheet.remove(old)
        sheet.extend(all_rows)
        substituicoes[caminho] = _xml_serializar(root_resumo, xml_atual)
    return substituicoes


__all__ = ["RegistroNPS", "FormulaPlanejada", "ResultadoNPS", "simular_nps", "escrever_nps_xml"]
