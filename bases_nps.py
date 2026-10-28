"""Leitura, cálculo e gravação seletiva da base mensal NPS/CSAT.

A origem é lida em modo somente leitura. A gravação ocorre apenas na cópia XLSX,
na aba detalhada específica do cliente e, quando houver bloco identificado com
segurança, no bloco mensal específico; Geral/RMS Geral nunca é alterado.
"""
from __future__ import annotations

from copy import deepcopy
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
from planilhas import abrir_excel, ler_aba, linhas_dataframe
from texto import normalizar
from validacao import DestinoInfo, ErroValidacao, _assinatura_arquivo, _tabelas_por_aba_xlsx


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
    ),
    "csat_credenciado": (
        "credenciado (1-5)", "credenciado 1-5", "satisfacao credenciado",
    ),
    "origem": ("origem",),
}
_REQUIRED_SOURCE = ("data_pesquisa", "cliente", "contrato", "nps")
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
        dt = pd.to_datetime(texto, errors="coerce", dayfirst=True)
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
    # A fonte pode abreviar o cliente E+ como BENEMED; só aceita esse alias
    # no recorte Benemed e nunca para os outros grupos E+.
    return (selecao.cliente.replace(" ", "") == "e+saude"
            and normalizar(selecao.grupo) == "benemed"
            and normalizar(valor) == "benemed")


def _cliente_especial(selecao):
    return selecao.cliente == "cardif"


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
    if selecao is None:
        raise ErroValidacao(["NPS/CSAT: seleção cliente/grupo ausente; não é possível delimitar a substituição."])
    idx_data = destino.colunas[campo_data] - 1
    idx_cliente = destino.colunas[campo_cliente] - 1 if campo_cliente else None
    idx_contrato = destino.colunas[campo_contrato] - 1 if campo_contrato else None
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
                grupo = filtro.grupo_do_contrato(selecao.cliente, normalizar(contrato))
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
    if selecao.grupo:
        return "".join(ch for ch in normalizar(selecao.grupo) if ch.isalnum())
    return {
        "marisa": "marisa",
        "supermercado lopes": "lopes",
        "vc pode": "vcpode",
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


def _referencias_frequencia(relatorio, periodo, selecao):
    """Lê denominadores históricos mensais para identificar blocos não gerais."""
    eplus_77med = (selecao.cliente == "e+saude"
                   and normalizar(selecao.grupo) == "77med")
    wb = abrir_excel(relatorio)
    referencias = {}
    try:
        for aba in wb.sheet_names:
            nome = normalizar(aba)
            if "frequencia" not in nome:
                continue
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
    return referencias


def _bloco_eh_geral(matriz, header_idx):
    for row in matriz[max(0, header_idx - 3):header_idx]:
        for valor in row[:3]:
            label = normalizar(valor)
            compacto = _compacto(label)
            if (label in {"geral", "rms geral", "nps geral"}
                    or "rmsgeral" in compacto
                    or ("nps" in compacto and "geral" in compacto)):
                return True
    return False


def _selecionar_bloco_nps(relatorio, selecao, periodo):
    """Escolhe um único bloco cujo volume de tentativas corresponde à Frequência."""
    referencias = _referencias_frequencia(relatorio, periodo, selecao)
    e_santander = selecao.cliente == "santander"
    wb = abrir_excel(relatorio)
    candidatos = []
    try:
        abas = [aba for aba in wb.sheet_names
                if ("nps" in normalizar(aba) or "csat" in normalizar(aba))
                and "base" not in normalizar(aba)]
        if not abas:
            abas = list(wb.sheet_names)
        for aba in abas:
            matriz = [list(row) for row in linhas_dataframe(ler_aba(wb, aba))]
            for header_idx, row in enumerate(matriz):
                meses = _meses_linha(row)
                if len(meses) < 6:
                    continue
                linhas = _linhas_metricas(matriz, header_idx)
                if not all(chave in linhas for chave in
                           ("promotores", "neutros", "detratores", "nps")):
                    continue
                if _bloco_eh_geral(matriz, header_idx):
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
    for bloco in candidatos:
        if e_santander:
            if (bloco["tentativas"] is not None or bloco["referencia"] is not None
                    or bloco["referencia_evidencia"] is not None):
                elegiveis.append(bloco)
        elif bloco["diferenca"] is not None and bloco["diferenca"] <= 0.05:
            elegiveis.append(bloco)
    if len(elegiveis) > 1:
        if e_santander:
            # Santander tem uma única seção mensal; se aparecer mais de uma,
            # não escolhemos silenciosamente entre blocos concorrentes.
            return None, "NPS/CSAT: Santander foi autorizado como similar, mas há mais de um bloco não geral; nenhum será alterado."
        melhor = min(bloco["diferenca"] for bloco in elegiveis)
        melhores = [bloco for bloco in elegiveis
                    if abs(bloco["diferenca"] - melhor) < 1e-9]
        tag = _token_bloco(selecao)
        tagged = [bloco for bloco in melhores
                  if tag and tag in _compacto(bloco["contexto"])]
        elegiveis = tagged if len(tagged) == 1 else melhores
    if len(elegiveis) == 1:
        return elegiveis[0], ""
    if not candidatos:
        return None, "NPS/CSAT: não há bloco mensal específico com tentativas reconhecíveis; o relatório Geral/RMS Geral permanece manual."
    if len(elegiveis) > 1:
        return None, "NPS/CSAT: mais de um bloco corresponde à frequência; o resumo permanece manual por segurança."
    if not referencias:
        return None, "NPS/CSAT: não foi possível ler o denominador da Frequência; o bloco Geral não será alterado."
    return None, "NPS/CSAT: tentativas não compatíveis com a Frequência do mês dentro do limite de 5%; o resumo Geral permanece manual."


def _localizar_resumo(relatorio, selecao, periodo, metricas, destino, ultima_linha,
                      bloco):
    avisos, updates, conflitos = [], [], []
    if not bloco:
        return updates, ["NPS/CSAT: nenhum bloco específico foi aprovado para atualização."], conflitos
    tag = _token_bloco(selecao)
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
                            formula_excel(f'IFERROR({col_mes}{resp}/{col_mes}{tent},"")')))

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
            if "taxa_retorno" in rows and "respondidas" in rows and "tentativas" in rows:
                resp, tent = rows["respondidas"] + 1, rows["tentativas"] + 1
                updates.append((aba, f"{col_anual}{rows['taxa_retorno'] + 1}",
                                formula_excel(f'IFERROR({col_anual}{resp}/{col_anual}{tent},"")')))
            updates.append((aba, f"{col_anual}{nps_row}", formula_excel(
                f'IFERROR(100*({col_anual}{prom}-{col_anual}{det})/({col_anual}{prom}+{col_anual}{neu}+{col_anual}{det}),"")')))
        else:
            avisos.append("NPS/CSAT: coluna Anual não localizada; totais anuais não foram reescritos.")

        # Mantém a regra histórica de selecionar CSAT somente quando o bloco é
        # inequívoco; o NPS Geral/RMS Geral não é candidato à gravação.
        csat_blocks = []
        for r, row in enumerate(matriz):
            csat_months = _meses_linha(row)
            if len(csat_months) < 6:
                continue
            labels = {}
            for rr in range(r + 1, min(len(matriz), r + 10)):
                label = _rotulo(matriz[rr])
                if "satisfacao" not in label:
                    continue
                if "atendimento" in label and "telemedicina" not in label:
                    labels.setdefault("atendimento", rr)
                if "credenciado" in label or "rede credenciada" in label:
                    labels.setdefault("credenciado", rr)
            if "atendimento" in labels and "credenciado" in labels:
                context = " ".join(_rotulo(matriz[k]) for k in range(max(0, r - 3), r + 1))
                csat_blocks.append((r, csat_months, labels,
                                    bool(tag and tag in _compacto(context))))
        csat = [item for item in csat_blocks if item[3]]
        if not csat and len(csat_blocks) == 1:
            csat = csat_blocks
        if len(csat) == 1:
            csat_header, csat_months, csat_rows, _tagged = csat[0]
            csat_col = csat_months.get(mes)
            csat_annual = next((i + 1 for i, v in enumerate(matriz[csat_header])
                                if normalizar(v) in {"anual", "ano", str(ano)}), None)
            if csat_col:
                for chave in ("atendimento", "credenciado"):
                    coord = f"{get_column_letter(csat_col)}{csat_rows[chave] + 1}"
                    updates.append((aba, coord, metricas[f"csat_{chave}"]))
                    if csat_annual:
                        col_source = next((c for c in destino.colunas
                                           if m.campo_gravacao("NPS_BASE", c) == f"csat_{chave}"), None)
                        date_source = next((c for c in destino.colunas
                                            if m.campo_gravacao("NPS_BASE", c) == "data_pesquisa"), None)
                        if col_source and date_source:
                            score_col = get_column_letter(destino.colunas[col_source])
                            date_col = get_column_letter(destino.colunas[date_source])
                            start = destino.linha_cabecalho + 1
                            end = max(start, ultima_linha)
                            escaped = destino.aba.replace("'", "''")
                            formula = (
                                f'IFERROR(AVERAGEIFS(\'{escaped}\'!${score_col}${start}:${score_col}${end},'
                                f'\'{escaped}\'!${date_col}${start}:${date_col}${end},">="&DATE({ano},1,1),'
                                f'\'{escaped}\'!${date_col}${start}:${date_col}${end},"<"&DATE({ano + 1},1,1),'
                                f'\'{escaped}\'!${score_col}${start}:${score_col}${end},">=1",'
                                f'\'{escaped}\'!${score_col}${start}:${score_col}${end},"<=5"),"")'
                            )
                            updates.append((aba, f"{get_column_letter(csat_annual)}{csat_rows[chave] + 1}", formula_excel(formula)))
            else:
                avisos.append(f"NPS/CSAT: mês {_mes_nome(mes)} não localizado no bloco CSAT.")
        else:
            avisos.append("NPS/CSAT: bloco CSAT específico/único não identificado; CSAT do resumo permaneceu inalterado.")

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


def simular_nps(relatorio, caminho_nps, selecao):
    """Lê e valida NPS sem modificar arquivos; produz prévia e plano OOXML."""
    resultado = ResultadoNPS()
    resultado.selecao = selecao
    if not caminho_nps:
        return resultado
    if _cliente_especial(selecao):
        resultado.avisos.append("NPS/CSAT: por regra vigente, a Pesquisa de NPS - Cardif permanece em branco; a base não foi aplicada.")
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

    bloco_resumo, aviso_bloco = _selecionar_bloco_nps(relatorio, selecao, periodo)
    if bloco_resumo is None:
        resultado.avisos.append(aviso_bloco)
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
    if "nome" in nps_cols:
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
            grupo = filtro.grupo_do_contrato(selecao.cliente, normalizar(contrato))
            if not grupo:
                resultado.pendencias.append(Ocorrencia(
                    "NPS/CSAT", linha,
                    f"Contrato '{contrato}' não corresponde a grupo conhecido; registro não atribuído."))
                continue
            if grupo != selecao.grupo:
                continue
        nps_raw = _valor(row, indices, "nps")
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
            "nome": None,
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
        return resultado

    promotores = sum(1 for n in valid_nps if n >= 9)
    neutros = sum(1 for n in valid_nps if 7 <= n <= 8)
    detratores = sum(1 for n in valid_nps if 0 <= n <= 6)
    nps = ((promotores - detratores) / len(valid_nps)) if valid_nps else None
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
    taxa_retorno = (len(valid_nps) / tentativas
                    if tentativas is not None and tentativas > 0 else None)
    resultado.metricas = {
        "respondidas": len(valid_nps), "promotores": promotores,
        "neutros": neutros, "detratores": detratores, "nps": nps,
        "tentativas": tentativas,
        "taxa_retorno": taxa_retorno,
        "csat_atendimento": sum(csat_a) / len(csat_a) if csat_a else None,
        "csat_credenciado": sum(csat_c) / len(csat_c) if csat_c else None,
        "csat_atendimento_validas": len(csat_a),
        "csat_credenciado_validas": len(csat_c),
    }
    linhas_nao_mes = [n for n in linhas_detalhe if n not in linhas_mes]
    if len(resultado.registros) > len(linhas_mes):
        resultado.ultima_linha_prevista = max(
            [destino.linha_cabecalho, *linhas_detalhe]
        ) + (len(resultado.registros) - len(linhas_mes))
    else:
        resultado.ultima_linha_prevista = max(
            [destino.linha_cabecalho, *linhas_detalhe]
        )
    updates, avisos, conflitos = _localizar_resumo(
        relatorio, selecao, periodo, resultado.metricas, destino,
        resultado.ultima_linha_prevista, bloco_resumo)
    resultado.updates_resumo = updates
    resultado.avisos.extend(avisos)
    resultado.conflitos = conflitos
    if linhas_mes:
        resultado.conflitos.append(
            f"{len(linhas_mes)} linha(s) existentes em {destino.aba}, competência {resultado.mes_nome}/{periodo[0]}"
        )
    resultado.exige_confirmacao = bool(resultado.conflitos)
    return resultado


def escrever_nps_xml(zipfile, abas, epoch, resolver_estilo_data, nps_resultado, resultado,
                     destino_atual, df_destino):
    """Gera substituições XML para detalhe e resumo NPS na cópia de saída."""
    if not nps_resultado or not nps_resultado.registros:
        return {}
    from gravacao import (
        FormulaExcel, _NS_MAIN, _q, _xml_ler, _xml_serializar,
        _atualizar_celula, _celula_tem_conteudo, _linha_para_xml,
        _arquivo_tabela, _atualizar_referencia, _valor_gravacao,
    )
    destino = destino_atual
    if nps_resultado.exige_confirmacao and not nps_resultado.autorizar_substituicao:
        raise ErroValidacao([
            "NPS/CSAT encontrou dados existentes do mês escolhido, mas a substituição não foi confirmada."
        ])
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
                col_num = column_index_from_string(letras)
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
