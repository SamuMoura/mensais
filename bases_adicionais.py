"""Integração opcional de Reclamações, Telefonia e NPS/CSAT.

As fontes são lidas com Calamine e a cópia XLSX é atualizada por substituição
seletiva de XML, preservando estilos e componentes não editados.
"""
from __future__ import annotations

import os
import tempfile
from datetime import date, datetime, time, timedelta
from itertools import islice
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils.cell import (column_index_from_string, coordinate_from_string,
                                 get_column_letter)
from openpyxl.utils.cell import range_boundaries

import filtro
import mapeamento as m
from aliases_clientes import cliente_canonico
from planilhas import abrir_excel, ler_aba, linhas_dataframe
from texto import compactar, limpar, normalizar
from validacao import (DestinoInfo, ErroValidacao, _assinatura_arquivo,
                       _tabelas_por_aba_xlsx)

_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"


def _q(ns, nome):
    return f"{{{ns}}}{nome}"


def _cabecalho(v):
    return normalizar(v)


def _mapear_cabecalhos(rows, indice_final):
    """Mapeia cabeçalhos individuais e mesclados em uma janela de até 4 linhas."""
    inicio = max(0, indice_final - 3)
    cab = {}
    largura = max((len(row) for row in rows[inicio:indice_final + 1]), default=0)
    for col in range(largura):
        valores = []
        for row in rows[inicio:indice_final + 1]:
            valor = row[col] if col < len(row) else None
            chave = _cabecalho(valor)
            if chave:
                cab.setdefault(chave, col)
                if chave not in valores:
                    valores.append(chave)
        combinado = " ".join(valores)
        if combinado:
            cab.setdefault(combinado, col)
    return cab


def _ler_tabela(caminho, obrigatorios, rotulo):
    try:
        wb = abrir_excel(caminho)
    except Exception as exc:
        raise ErroValidacao([f"{rotulo}: não foi possível abrir ({type(exc).__name__}: {exc})."])
    try:
        melhor = None
        for aba in wb.sheet_names:
            df = ler_aba(wb, aba, nrows=25)
            rows = list(linhas_dataframe(df))
            for idx, _linha in enumerate(rows):
                cab = _mapear_cabecalhos(rows, idx)
                campos = {}
                for campo, aliases in obrigatorios.items():
                    pos = next((cab[_cabecalho(a)] for a in aliases
                                if _cabecalho(a) in cab), None)
                    if pos is not None:
                        campos[campo] = pos
                faltantes = set(obrigatorios) - set(campos)
                if not faltantes:
                    return aba, idx + 1, campos, df
                if melhor is None or len(campos) > len(melhor[2]):
                    melhor = (aba, idx + 1, campos, df, faltantes)
        faltantes = sorted(melhor[4]) if melhor else sorted(obrigatorios)
        raise ErroValidacao([f"{rotulo}: cabeçalho não reconhecido; faltam campos: {', '.join(faltantes)}."])
    finally:
        wb.close()


_RECLAMACAO_ORIGEM = {
    "cliente": ("cliente", "nome do cliente"),
    "criacao": ("data criacao", "data de criacao", "criado em", "data abertura"),
    "plano": ("plano", "programa", "contrato"),
    "procedencia": ("procedencia", "procedente"),
}
_RECLAMACAO_ALIASES = {
    "cliente": _RECLAMACAO_ORIGEM["cliente"],
    "criacao": _RECLAMACAO_ORIGEM["criacao"],
    "plano": _RECLAMACAO_ORIGEM["plano"],
    "procedencia": _RECLAMACAO_ORIGEM["procedencia"],
    "data_resposta": ("data 1º respaldo", "data 1° respaldo", "data 1a resposta",
                      "data primeira resposta"),
    "data_solucao": ("data finalizacao", "data solucao", "data de finalizacao"),
    "canal": ("canal de contato", "canal de entrada", "canal entrada", "canal"),
    "protocolo": ("protocolo", "numero do atendimento", "numero atendimento"),
    "usuario": ("usuario", "beneficiario", "nome"),
    "cpf": ("cpf",),
    "area": ("area afetada", "area reclamada", "area"),
    "criado_por": ("criado por", "responsavel pela analise"),
    "motivo": ("tabulacao - reclamacao", "tabulacao reclamacao", "motivo", "tipo servico"),
    "resumo": ("comentario", "resumo da reclamacao", "resumo"),
    "analise": ("tratativa", "analise e tratativas", "analise", "tratativas"),
}
_PHONE_ALIASES = {
    "data": ("data", "data da chamada", "data chamada", "data inicio", "inicio"),
    "cliente": ("cliente", "nome do cliente"),
    "agente": ("agente", "nome do agente", "fila agente"),
    "status": ("status", "status da chamada", "resultado", "classificacao", "disposicao"),
    "abandono": ("abandono", "chamada abandonada", "indicador abandono"),
    "fila": ("fila", "tme", "tempo de espera"),
    "tme_limiar": ("tme", "fila", "tempo de espera"),
    "conversacao": ("conversacao", "conversa", "tma", "tempo de conversacao"),
    "grupo": ("plano", "contrato", "grupo de contrato", "produto", "programa"),
}
_MARCADOR_TOTAL_FREQUENCIA = "__TOTAL_GERAL_FREQUENCIA__"
_PLANOS_RECLAMACOES_BENEMED = frozenset(normalizar(plano) for plano in (
    "BENEMED SAÚDE BM | FAMILIAR | BENEFÍCIO 5",
    "BENEMED SAÚDE BM | INDIVIDUAL | BENEFÍCIO 5",
    "PROTEGE BM | FAMILIAR",
    "PROTEGE BM | INDIVIDUAL",
    "PREMIUM SAÚDE MENTAL BM | INDIVIDUAL",
    "PREMIUM SAÚDE MENTAL BM | FAMILIAR",
    "PREMIUM BM | INDIVIDUAL",
    "PREMIUM BM | FAMILIAR",
    "ESSENCIAL SAÚDE MENTAL BM | INDIVIDUAL",
    "ESSENCIAL SAÚDE MENTAL BM | FAMILIAR",
    "ESSENCIAL BM | INDIVIDUAL",
    "ESSENCIAL BM | FAMILIAR",
    "BEM-ESTAR BM | INDIVIDUAL",
    "BEM-ESTAR BM | FAMILIAR",
    "E+SAÚDE FAMILIAR | CONCIERGE DE AGENDAMENTO",
    "E+SAÚDE INDIVIDUAL | CONCIERGE DE AGENDAMENTO",
    "BENEMED SAÚDE BM | INDIVIDUAL | BENEFÍCIO 2",
    "BENEMED SAÚDE BM | FAMILIAR | BENEFÍCIO 2",
    "BENEMED SAÚDE BM | INDIVIDUAL | BENEFÍCIO 4",
    "BENEMED SAÚDE BM | FAMILIAR | BENEFÍCIO 4",
    "BENEMED SAÚDE BM | INDIVIDUAL | BENEFÍCIO 3",
    "BENEMED SAÚDE BM | FAMILIA | BENEFÍCIO 3",
    "BENEMED SAÚDE BM | INDIVIDUAL | BENEFÍCIO 1",
    "BENEMED SAÚDE BM | FAMILIAR | BENEFÍCIO 1",
))


def _indice_cabecalho(linha, aliases):
    norm = {_cabecalho(v): i for i, v in enumerate(linha) if _cabecalho(v)}
    return next((norm[_cabecalho(a)] for a in aliases if _cabecalho(a) in norm), None)


def _parse_data(v):
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime()
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day)
    if not v:
        return None
    try:
        dt = pd.to_datetime(v, errors="coerce", dayfirst=True)
        return None if pd.isna(dt) else dt.to_pydatetime()
    except Exception:
        return None


def _segundos(v):
    if v is None or v == "":
        return None
    if isinstance(v, timedelta):
        return max(0.0, v.total_seconds())
    if isinstance(v, time):
        return v.hour * 3600 + v.minute * 60 + v.second + v.microsecond / 1e6
    if isinstance(v, datetime):
        return v.hour * 3600 + v.minute * 60 + v.second
    if isinstance(v, (int, float)):
        return max(0.0, float(v) * 86400 if abs(float(v)) <= 1 else float(v))
    texto = str(v).strip()
    if not texto:
        return None
    partes = texto.split(":")
    try:
        if len(partes) == 3:
            return int(partes[0]) * 3600 + int(partes[1]) * 60 + float(partes[2])
        if len(partes) == 2:
            return int(partes[0]) * 60 + float(partes[1])
        return float(texto.replace(",", "."))
    except ValueError:
        return None


def _indicador_abandono(valor):
    if valor is None or valor == "":
        return None
    if isinstance(valor, bool):
        return valor
    if isinstance(valor, (int, float)):
        return float(valor) != 0
    texto = normalizar(valor)
    if texto in {"sim", "s", "yes", "y", "true", "1", "abandonada", "abandonado"}:
        return True
    if texto in {"nao", "n", "no", "false", "0", "atendida", "atendido"}:
        return False
    if "abandon" in texto:
        return True
    return None


def _linha_da_fonte(caminho, rotulo, aliases, opcionais=()):
    obrig = {k: aliases[k] for k in aliases if k not in opcionais}
    aba, linha_cab, campos, _ = _ler_tabela(caminho, obrig, rotulo)
    wb = abrir_excel(caminho)
    try:
        df = ler_aba(wb, aba)
        inicio = max(0, linha_cab - 4)
        rows = [tuple(df.iloc[i].tolist()) for i in range(inicio, linha_cab)]
        cab = _mapear_cabecalhos(rows, len(rows) - 1)
        indices = dict(campos)
        for campo in opcionais:
            pos = next((cab[_cabecalho(alias)] for alias in aliases[campo]
                        if _cabecalho(alias) in cab), None)
            if pos is not None:
                indices[campo] = pos
        return aba, linha_cab, indices, df
    finally:
        wb.close()


def _cliente_ok(selecao, cliente, plano=None):
    nc = normalizar(cliente)
    chave_eplus = selecao.cliente.replace(" ", "") == "e+saude"
    alias_benemed = chave_eplus and nc.replace(" ", "") in {"benemed", "e+saude"}
    if nc != selecao.cliente and not alias_benemed:
        # A base de Cardif por vezes rotula o cliente como seguradora; o grupo
        # do contrato continua sendo a chave segura para separar os produtos.
        if selecao.cliente != "cardif" or "cardif" not in nc:
            return False
    if selecao.grupo:
        cliente_grupos = "e+saude" if chave_eplus else selecao.cliente
        if (cliente_grupos == "e+saude" and normalizar(selecao.grupo) == "benemed"
                and normalizar(plano) in _PLANOS_RECLAMACOES_BENEMED):
            return True
        return filtro.grupo_do_contrato(cliente_grupos, normalizar(plano)) == selecao.grupo
    return True


def _cliente_telefonia_ok(selecao, valor):
    """A coluna Cliente da Telefonia identifica o cliente (e grupo) selecionado?"""
    nome = normalizar(valor)
    cliente = cliente_canonico(selecao.cliente) or selecao.cliente
    canonico = cliente_canonico(nome)
    if canonico is not None:
        return canonico == cliente
    # A base pode trazer o nome do grupo de contratos no lugar do cliente.
    grupo = filtro.grupo_do_contrato(cliente, nome)
    if grupo:
        return grupo == selecao.grupo
    return nome == selecao.cliente or (cliente == "cardif" and "cardif" in nome)


def _filtrar_cliente_telefonia(linhas, coluna, selecao):
    """Mantém só as chamadas do cliente selecionado; devolve (linhas, avisos).

    Sem nenhum cliente preenchido não há o que filtrar. Chamadas sem cliente só
    são aceitas quando todas as identificadas são do cliente selecionado.
    """
    def cliente_da(row):
        return row[coluna] if coluna < len(row) else None

    aceitos = {}
    outros = {}
    for row in linhas:
        nome = normalizar(cliente_da(row))
        if not nome or nome in aceitos or nome in outros:
            continue
        destino = aceitos if _cliente_telefonia_ok(selecao, nome) else outros
        destino[nome] = compactar(cliente_da(row))
    if not outros:
        return linhas, []

    nomes = ", ".join(list(outros.values())[:5]) + (" e outros" if len(outros) > 5 else "")
    if not aceitos:
        return [], [
            f"TELEFONIA: nenhuma chamada é do cliente '{selecao.descricao}'; os indicadores "
            f"não foram atualizados. Cliente(s) na base: {nomes}. Confira se o arquivo está "
            "correto. Se for o mesmo cliente com outro nome, ajuste a coluna Cliente numa "
            "cópia da base."]
    mantidas = [row for row in linhas if normalizar(cliente_da(row)) in aceitos]
    sem_cliente = sum(1 for row in linhas if not normalizar(cliente_da(row)))
    avisos = [f"TELEFONIA: {len(linhas) - len(mantidas) - sem_cliente} chamada(s) de outro(s) "
              f"cliente(s) ficaram fora dos indicadores ({nomes})."]
    if sem_cliente:
        avisos.append(f"TELEFONIA: {sem_cliente} chamada(s) sem Cliente preenchido ficaram fora "
                      "dos indicadores, porque a base contém mais de um cliente.")
    return mantidas, avisos


def _destino_reclamacoes(relatorio):
    wb = abrir_excel(relatorio)
    try:
        nomes = [s for s in wb.sheet_names if normalizar(s) in {
            "base reclamacoes", "base de reclamacoes", "reclamacoes detalhadas"}]
        if len(nomes) != 1:
            raise ErroValidacao(["Relatório: não foi encontrada uma única aba 'Base Reclamações'."])
        aba = nomes[0]
        df = ler_aba(wb, aba, nrows=30)
        cabecalho = None
        colunas = {}
        for i, row in enumerate(linhas_dataframe(df), 1):
            candidatas = {}
            for j, valor in enumerate(row, 1):
                if m.campo_gravacao("RECLAMACOES_BASE", str(valor)):
                    candidatas[str(valor)] = j
            if len(candidatas) >= 4:
                cabecalho, colunas = i, candidatas
                break
        if cabecalho is None:
            raise ErroValidacao([f"Relatório, aba '{aba}': cabeçalho da Base Reclamações não reconhecido."])
        linhas = ler_aba(wb, aba)
        col_indices = list(colunas.values())
        primeira_livre = cabecalho + 1
        for num in range(cabecalho + 1, len(linhas) + 1):
            row = tuple(linhas.iloc[num - 1].tolist())
            if any(j <= len(row) and row[j - 1] not in (None, "") for j in col_indices):
                primeira_livre = num + 1
        tabela = ""
        try:
            info_tabelas = _tabelas_por_aba_xlsx(relatorio).get(aba, {}).get("tabelas", ())
            for nome_tabela, ref in info_tabelas:
                _min_col, min_row, max_col, _max_row = range_boundaries(ref)
                if min_row == cabecalho and max_col >= max(colunas.values()):
                    tabela = nome_tabela
                    break
        except Exception:
            # Relatórios XLSB são lidos sem consultar a estrutura OOXML da tabela;
            # a tabela é re-descoberta na cópia XLSX antes da gravação adicional.
            pass
        return DestinoInfo(aba, tabela, cabecalho, colunas, primeira_livre)
    finally:
        wb.close()


def _reclamacoes(caminho, destino, selecao):
    obrig = {"cliente", "criacao"}
    if selecao.grupo:
        obrig.add("plano")
    opcionais = tuple(k for k in _RECLAMACAO_ALIASES if k not in obrig)
    aba, linha_cab, idx, tabela = _linha_da_fonte(
        caminho, "RECLAMAÇÕES", _RECLAMACAO_ALIASES, opcionais=opcionais)
    source_field = {
        "data_atendimento": "criacao", "data_reclamacao": "criacao",
        "data_resposta": "data_resposta", "data_solucao": "data_solucao",
        "canal_entrada": "canal", "numero_atendimento": "protocolo",
        "usuario": "usuario", "cpf": "cpf", "programa": "plano",
        "area_reclamada": "area", "responsavel_analise": "criado_por",
        "motivo": "motivo", "resumo": "resumo", "analise_tratativas": "analise",
        "procedencia": "procedencia",
    }
    requested = {m.campo_gravacao("RECLAMACOES_BASE", h) for h in destino.colunas}
    requested.discard(None)
    avisos, pendencias, dados, protocolos = [], [], [], []
    periodos = set()
    for logical in sorted(requested):
        key = source_field.get(logical)
        if key and key not in idx:
            avisos.append(f"Base Reclamações pede '{logical}', mas a origem não contém coluna correspondente; o campo ficará em branco.")

    from processamento import LinhaSaida, Ocorrencia
    for n, row in enumerate(islice(linhas_dataframe(tabela), linha_cab, None), linha_cab + 1):
        get = lambda campo: (row[idx[campo]] if campo in idx and idx[campo] < len(row) else None)
        cliente, plano = get("cliente"), get("plano")
        data = _parse_data(get("criacao"))
        if data is not None:
            periodos.add((data.year, data.month))
        if not _cliente_ok(selecao, cliente, plano):
            continue
        if data is None:
            pendencias.append(Ocorrencia(
                "RECLAMAÇÕES", n,
                "Data de criação ausente/ilegível; não foi possível atribuir competência. Registro não incluído."))
            continue
        campos = {}
        protocolos.append(limpar(get("protocolo")))
        for logical in requested:
            source = source_field.get(logical)
            if logical in {"data_atendimento", "data_reclamacao"}:
                campos[logical] = data
            elif logical == "numero_atendimento":
                campos[logical] = limpar(get(source)) or "—"
            elif source and source in idx:
                value = get(source)
                campos[logical] = (_parse_data(value) if logical in {"data_resposta", "data_solucao"}
                                   else limpar(value))
        # Necessário também para o resumo mensal, mesmo se o modelo não tiver
        # uma coluna de procedência na Base Reclamações.
        campos["procedencia"] = limpar(get("procedencia"))
        dados.append(LinhaSaida(aba, n, [], selecao.cliente, normalizar(plano), campos))

    if len(periodos) > 1:
        periodos_txt = ", ".join(f"{mes:02d}/{ano}" for ano, mes in sorted(periodos))
        raise ErroValidacao([
            "A base de Reclamações contém mais de um mês (" + periodos_txt + "). "
            "Selecione um arquivo com os dados de apenas um mês."
        ])

    por_protocolo = {}
    for registro, valor_protocolo in zip(dados, protocolos):
        protocolo = normalizar(valor_protocolo)
        if protocolo and protocolo != normalizar("—"):
            por_protocolo.setdefault(protocolo, []).append(registro.linha_origem)
    for linhas in por_protocolo.values():
        if len(linhas) > 1:
            for linha in linhas[1:]:
                pendencias.append(Ocorrencia(
                    "RECLAMAÇÕES", linha,
                    "Protocolo duplicado; ocorrência mantida na Base Reclamações. "
                    f"Linhas da origem: {', '.join(map(str, linhas))}."))
    return dados, avisos, pendencias, next(iter(periodos), None)


def _resumo_reclamacoes(relatorio, registros, periodo):
    """Monta alterações mensais usando exatamente as reclamações importadas."""
    if periodo is None:
        return [], []
    wb = abrir_excel(relatorio)
    try:
        nome = next((s for s in wb.sheet_names if normalizar(s) == "reclamacoes"), None)
        if nome is None:
            return [], ["O modelo não possui a aba mensal 'Reclamações'; os detalhes ainda podem ser gravados na Base Reclamações."]
        matriz = list(linhas_dataframe(ler_aba(wb, nome)))
        meses_pt = {normalizar(x): i + 1 for i, x in enumerate(
            ("Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
             "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"))}
        cabecalho = None
        col_mes = {}
        for r, row in enumerate(matriz):
            candidatos = {meses_pt[normalizar(v)]: c for c, v in enumerate(row)
                          if normalizar(v) in meses_pt}
            if len(candidatos) > len(col_mes):
                cabecalho, col_mes = r, candidatos
        mes = periodo[1]
        if cabecalho is None or mes not in col_mes:
            return [], [f"A aba 'Reclamações' não tem coluna para o mês {mes:02d}; resumo mensal não atualizado."]

        aliases = {
            "acionamentos": {"quantidade de acionamentos", "quantidade acionamentos"},
            "reclamacoes": {"quantidade de reclamacoes", "quantidade reclamacoes"},
            "procedentes": {"reclamacoes procedentes"},
            "improcedentes": {"reclamacoes improcedentes"},
        }
        aliases_percentuais = {
            "reclamacoes_pct": {"% reclamacoes", "% de reclamacoes", "percentual de reclamacoes"},
            "procedentes_pct": {"% reclamacoes procedentes", "% de reclamacoes procedentes"},
            "improcedentes_pct": {
                "% reclamacoes de improcedentes", "% reclamacoes improcedentes",
                "% de reclamacoes improcedentes",
            },
        }
        rows = {}
        rows_percentuais = {}
        for r, row in enumerate(matriz):
            if r == cabecalho:
                continue
            for value in row[:4]:
                key = normalizar(value)
                for logical, names in aliases.items():
                    if key in names:
                        rows.setdefault(logical, r)
                for logical, names in aliases_percentuais.items():
                    if key in names:
                        rows_percentuais.setdefault(logical, r)
        ausentes = set(aliases) - set(rows)
        if ausentes:
            return [], ["Não foi possível identificar as linhas no resumo de Reclamações: "
                        + ", ".join(sorted(ausentes)) + "."]

        counts = {"acionamentos": (_MARCADOR_TOTAL_FREQUENCIA, mes),
                  "reclamacoes": len(registros), "procedentes": 0, "improcedentes": 0}
        for registro in registros:
            status = normalizar((registro.campos or {}).get("procedencia"))
            if status == "procedente":
                counts["procedentes"] += 1
            elif status == "improcedente":
                counts["improcedentes"] += 1

        from openpyxl.utils import get_column_letter
        coluna = get_column_letter(col_mes[mes] + 1)
        updates = [(nome, f"{coluna}{rows[key] + 1}", count)
                   for key, count in counts.items()]
        from gravacao import FormulaExcel
        formulas_percentuais = {
            "reclamacoes_pct": ("reclamacoes", False),
            "procedentes_pct": ("procedentes", True),
            "improcedentes_pct": ("improcedentes", True),
        }
        linha_denominador = rows["acionamentos"] + 1
        for key, (numerador, parenteses) in formulas_percentuais.items():
            linha = rows_percentuais.get(key)
            if linha is None:
                continue
            formula = f"{coluna}{rows[numerador] + 1}/{coluna}{linha_denominador}"
            if parenteses:
                formula = f"({formula})"
            updates.append((nome, f"{coluna}{linha + 1}", FormulaExcel(formula)))
        return updates, []
    finally:
        wb.close()


def _mes_numero(mes_nome):
    return next((i for i, nome in enumerate(
        ("Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
         "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"), 1)
                 if normalizar(nome) == normalizar(mes_nome)), None)


def _mensais_telefone_aba(relatorio, alvo, selecao, mes_nome, linhas_por_agente):
    wb = abrir_excel(relatorio)
    try:
        matriz = list(linhas_dataframe(ler_aba(wb, alvo)))
        updates, avisos = [], []
        cabecalhos_mensais = []
        for idx, row in enumerate(matriz):
            meses = {numero: coluna + 1 for coluna, valor in enumerate(row)
                     if (numero := _mes_numero(valor)) is not None}
            if len(meses) >= 6:
                cabecalhos_mensais.append((idx, meses))

        def coluna_mes_mais_proxima(linha):
            numero_mes = _mes_numero(mes_nome)
            candidatos = [(idx, meses[numero_mes])
                          for idx, meses in cabecalhos_mensais
                          if idx < linha and numero_mes in meses]
            if candidatos:
                return max(candidatos, key=lambda item: item[0])[1]
            return None

        metricas = {
            "chamadas recebidas": "recebidas", "total de chamadas": "recebidas",
            "chamadas atendidas": "atendidas", "chamadas abandonadas": "abandonadas",
            "% de abandono": "abandono", "% abandono": "abandono",
            "taxa de abandono": "abandono", "percentual de abandono": "abandono",
            "tme": "tme", "tma": "tma",
            "tmo": "tmo",
            "atendidas <60 seg": "ate60", "atendidas <=60 seg": "ate60",
            "atendidas <60 segundos": "ate60", "atendidas <=60 segundos": "ate60",
            "atendidas <20": "ate20", "atendidas <=20": "ate20",
            "atendidas <20 seg": "ate20", "atendidas <=20 seg": "ate20",
            "atendidas <20 segundos": "ate20", "atendidas <=20 segundos": "ate20",
        }
        tem_limite_20 = any("<20" in normalizar(v) or "<=20" in normalizar(v)
                            for row in matriz for v in row if v)
        tem_limite_60 = any("<60" in normalizar(v) or "<=60" in normalizar(v)
                            for row in matriz for v in row if v)
        if not tem_limite_60 and not tem_limite_20:
            avisos.append("O modelo não possui linha 'Atendidas <60 seg'; essa métrica não foi gravada.")
        for agente, valores in linhas_por_agente.items():
            # Procura bloco de métricas pelo rótulo e pela identificação do agente na seção.
            candidatos = []
            for r, row in enumerate(matriz):
                col_rotulo = next((c for c, v in enumerate(row[:5])
                                   if normalizar(v) in {"chamadas recebidas", "total de chamadas"}), None)
                if col_rotulo is None:
                    continue
                titulo = ""
                for prev in range(r - 1, max(-1, r - 5), -1):
                    rotulo = " ".join(normalizar(v) for v in matriz[prev][:5] if v)
                    if "atendimento telefonico" in rotulo or "ligacoes e nivel de servico" in rotulo:
                        titulo = rotulo
                        break
                candidatos.append((r, titulo, col_rotulo))
            if agente == "ATENDIMENTO":
                alvo_candidatos = [c for c in candidatos if not any(x in c[1] for x in ("77med", "ubs"))]
            else:
                alvo_candidatos = [c for c in candidatos if agente.lower() in c[1]]
            if not alvo_candidatos and agente != "ATENDIMENTO":
                avisos.append(f"O bloco de telefonia '{agente}' não existe neste modelo; não foi gravado.")
                continue
            if not alvo_candidatos:
                alvo_candidatos = candidatos[:1]
            if not alvo_candidatos:
                avisos.append("Não foi possível identificar as linhas de Telefonia no modelo.")
                continue
            r0, _titulo, coluna_rotulo = alvo_candidatos[0]
            proximo_bloco = min((r for r, _titulo, _col in candidatos if r > r0),
                                default=len(matriz))
            month_col = None
            for prev in range(r0 - 1, max(-1, r0 - 5), -1):
                for c, v in enumerate(matriz[prev]):
                    if normalizar(v) == normalizar(mes_nome):
                        month_col = c + 1
                        break
                if month_col:
                    break
            if month_col is None:
                avisos.append(f"Mês '{mes_nome}' não encontrado na aba '{alvo}'.")
                continue
            for r in range(r0, min(r0 + 12, proximo_bloco, len(matriz))):
                row = matriz[r]
                label = normalizar(row[coluna_rotulo] if coluna_rotulo < len(row) else "")
                key = metricas.get(label)
                if key and key in valores and valores[key] is not None:
                    coord = f"{get_column_letter(month_col)}{r + 1}"
                    updates.append((alvo, coord, valores[key]))
        if normalizar(selecao.cliente) in {"mok", "mok do brasil"}:
            # O MOK mantém fórmulas mensais desde TMO até Reclamações. Alguns
            # modelos deixam a competência nova sem fórmula; replica-se a do
            # mês anterior com referências relativas ajustadas, sem alterar
            # as métricas de origem das linhas anteriores.
            from openpyxl.formula.translate import Translator
            from gravacao import FormulaExcel
            month_num = _mes_numero(mes_nome)
            formula_labels = {
                "tmo", "nivel de servico", "nps",
                "% reclamacoes registradas",
            }
            if month_num and month_num > 1:
                wb_formula = load_workbook(relatorio, read_only=True, data_only=False)
                try:
                    ws_formula = wb_formula[alvo]
                    header = next((
                        {num: col for col in range(1, ws_formula.max_column + 1)
                         if (num := _mes_numero(ws_formula.cell(row, col).value)) is not None}
                        for row in range(1, min(ws_formula.max_row, 30) + 1)
                        if month_num in {
                            num for col in range(1, ws_formula.max_column + 1)
                            if (num := _mes_numero(ws_formula.cell(row, col).value)) is not None
                        }
                    ), {})
                    target_col = header.get(month_num)
                    previous_col = header.get(month_num - 1)
                    if target_col and previous_col:
                        planned = []
                        for row_num in range(1, ws_formula.max_row + 1):
                            label = normalizar(next((
                                ws_formula.cell(row_num, col).value
                                for col in range(1, min(5, ws_formula.max_column) + 1)
                                if ws_formula.cell(row_num, col).value not in (None, "")
                            ), ""))
                            if label not in formula_labels:
                                continue
                            source = ws_formula.cell(row_num, previous_col)
                            if isinstance(source.value, str) and source.value.startswith("="):
                                origin = f"{get_column_letter(previous_col)}{row_num}"
                                target = f"{get_column_letter(target_col)}{row_num}"
                                formula = Translator(source.value, origin=origin).translate_formula(target)
                                planned.append((alvo, target, FormulaExcel(formula)))
                        if planned:
                            coords = {(aba, coord) for aba, coord, _ in planned}
                            updates = [(aba, coord, value) for aba, coord, value in updates
                                       if (aba, coord) not in coords]
                            updates.extend(planned)
                finally:
                    wb_formula.close()
        # Indicadores consolidados: com base telefônica anexada, Atendimentos
        # totais é a soma das chamadas. CRM permanece calculado pelos registros
        # importados, independentemente do Total Geral da Frequência.
        if linhas_por_agente:
            indicadores = {
                "atendimentos totais": sum(v["recebidas"] for v in linhas_por_agente.values()),
            }
            for r, row in enumerate(matriz):
                label = next((normalizar(v) for v in row[:5] if v), "")
                valor = indicadores.get(label)
                if valor is None:
                    continue
                month_col = coluna_mes_mais_proxima(r)
                if month_col is None:
                    for prev in range(r - 1, max(-1, r - 6), -1):
                        month_col = next((c + 1 for c, v in enumerate(matriz[prev])
                                          if normalizar(v) == normalizar(mes_nome)), None)
                        if month_col:
                            break
                if month_col:
                    updates.append((alvo,
                                    f"{get_column_letter(month_col)}{r + 1}", valor))
        return updates, avisos
    finally:
        wb.close()


def _mensais_telefone(relatorio, selecao, mes_nome, linhas_por_agente):
    wb = abrir_excel(relatorio)
    try:
        alvos = [s for s in wb.sheet_names
                 if "indicadores mensais" in normalizar(s)
                 or "slas mensal" in normalizar(s)]
        resumo = next((s for s in wb.sheet_names
                       if normalizar(s).strip() == "resumo anual"), None)
        if resumo and resumo not in alvos:
            # Há modelos com indicadores por mês dentro do Resumo Anual
            # (e Marisa possui ainda uma aba diária por mês).
            alvos.append(resumo)
    finally:
        wb.close()
    if not alvos:
        return [], ["O modelo não possui aba de indicadores telefônicos; os dados da origem não foram gravados."]
    updates, avisos = [], []
    for alvo in alvos:
        atuais, avisos_aba = _mensais_telefone_aba(
            relatorio, alvo, selecao, mes_nome, linhas_por_agente)
        updates.extend(atuais)
        avisos.extend(avisos_aba)
    return updates, avisos


def _telefonia(caminho, relatorio, selecao):
    aba, linha_cab, idx, linhas = _linha_da_fonte(
        caminho, "TELEFONIA", _PHONE_ALIASES,
        opcionais=("cliente", "grupo", "abandono"))
    if selecao.cliente.replace(" ", "") == "e+saude" and selecao.grupo == "77MED":
        # Em alguns relatórios o cabeçalho "Agente" fica sobre a coluna
        # de login/indicador (numérica). A descrição da campanha/fila é que
        # traz os identificadores 77MED e UBS; detecta-se pela presença real.
        pontuacoes = {}
        for row in islice(linhas_dataframe(linhas), linha_cab, None):
            for coluna, valor in enumerate(row):
                token = normalizar(valor)
                if "77med" in token or "ubs" in token:
                    pontuacoes[coluna] = pontuacoes.get(coluna, 0) + 1
        if pontuacoes:
            idx["agente"] = max(pontuacoes, key=pontuacoes.get)
    elegiveis = []
    for row in islice(linhas_dataframe(linhas), linha_cab, None):
        data = _parse_data(row[idx["data"]] if idx["data"] < len(row) else None)
        status = normalizar(row[idx["status"]] if idx["status"] < len(row) else "")
        if data is not None and status and status != "nao tabulado":
            elegiveis.append(row)
    avisos_cliente = []
    if "cliente" in idx:
        elegiveis, avisos_cliente = _filtrar_cliente_telefonia(
            elegiveis, idx["cliente"], selecao)
        if not elegiveis and avisos_cliente:
            return {}, [], avisos_cliente
    grupos = {}
    periodos = set()
    duracoes_ausentes = {"fila": 0, "conversacao": 0, "limiar": 0}
    agente_sem_grupo = 0
    for row in elegiveis:
        data = _parse_data(row[idx["data"]])
        status = normalizar(row[idx["status"]])
        periodos.add((data.year, data.month))
        agente = str(row[idx["agente"]] if idx["agente"] < len(row) else "")
        if selecao.cliente.replace(" ", "") == "e+saude" and selecao.grupo == "77MED":
            token = normalizar(agente)
            grupo = "77MED" if "77med" in token else ("UBS" if "ubs" in token else None)
            if not grupo:
                agente_sem_grupo += 1
                continue
        else:
            grupo = "ATENDIMENTO"
        abandon_value = (row[idx["abandono"]]
                         if "abandono" in idx and idx["abandono"] < len(row) else None)
        abandon_flag = _indicador_abandono(abandon_value)
        abandoned = (abandon_flag if abandon_flag is not None else
                     any(k in status for k in ("abandon", "desist", "desconect")))
        rec = grupos.setdefault(grupo, {"total": 0, "abandonadas": 0,
                                        "ate60": 0, "ate20": 0,
                                        "fila": [], "conversa": []})
        rec["total"] += 1
        rec["abandonadas"] += int(abandoned)
        tme_limiar = _segundos(row[idx["tme_limiar"]]
                               if idx["tme_limiar"] < len(row) else None)
        tme = _segundos(row[idx["fila"]] if idx["fila"] < len(row) else None)
        tma = _segundos(row[idx["conversacao"]] if idx["conversacao"] < len(row) else None)
        if not abandoned and tme_limiar is not None and tme_limiar <= 60:
            rec["ate60"] += 1
        elif not abandoned and tme_limiar is None:
            duracoes_ausentes["limiar"] += 1
        if not abandoned and tme_limiar is not None and tme_limiar <= 20:
            rec["ate20"] += 1
        if tme is not None:
            rec["fila"].append(tme)
        else:
            duracoes_ausentes["fila"] += 1
        if tma is not None:
            rec["conversa"].append(tma)
        else:
            duracoes_ausentes["conversacao"] += 1
    if len(periodos) > 1:
        periodos_txt = ", ".join(f"{mes:02d}/{ano}" for ano, mes in sorted(periodos))
        raise ErroValidacao([
            "A base de Telefonia contém mais de um mês (" + periodos_txt + "). "
            "Selecione um arquivo com os dados de apenas um mês."
        ])
    if not periodos:
        return {}, [], ["TELEFONIA: não há chamadas elegíveis com data válida na base selecionada."]
    ano_fonte, mes_fonte = next(iter(periodos))
    mes_nome = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
                "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"][mes_fonte - 1]
    linhas_por_agente = {}
    for grupo, rec in grupos.items():
        rec_out = {
            "recebidas": rec["total"],
            "abandonadas": rec["abandonadas"],
            "atendidas": rec["total"] - rec["abandonadas"],
            "abandono": rec["abandonadas"] / rec["total"] if rec["total"] else 0,
            "ate60": rec["ate60"],
            "ate20": rec["ate20"],
            "tme": (sum(rec["fila"]) / len(rec["fila"]) / 86400) if rec["fila"] else None,
            "tma": (sum(rec["conversa"]) / len(rec["conversa"]) / 86400) if rec["conversa"] else None,
        }
        rec_out["tmo"] = (rec_out["tme"] + rec_out["tma"]
                           if rec_out["tme"] is not None and rec_out["tma"] is not None
                           else None)
        linhas_por_agente[grupo] = rec_out
    if not grupos:
        return {}, [], avisos_cliente + [
            "TELEFONIA: nenhum registro correspondeu ao cliente/grupo e mês selecionados."]
    updates, avisos = _mensais_telefone(relatorio, selecao, mes_nome, linhas_por_agente)
    avisos = avisos_cliente + list(avisos)
    if any(duracoes_ausentes.values()):
        avisos.append(
            "TELEFONIA: chamadas mantidas nas contagens; durações ausentes foram excluídas "
            f"das médias Fila ({duracoes_ausentes['fila']}), Conversação "
            f"({duracoes_ausentes['conversacao']}) e do limite de 60 s "
            f"({duracoes_ausentes['limiar']}).")
    if agente_sem_grupo:
        avisos.append(f"TELEFONIA: {agente_sem_grupo} chamada(s) sem identificação 77MED/UBS no Agente ficaram fora dos subtotais.")
    return linhas_por_agente, updates, avisos


def _frequencia_prevista(relatorio, resultado_principal):
    """Calcula em memória os mesmos totais mensais que serão gravados na Frequência."""
    if resultado_principal is None:
        return {}
    from conversao import converter_xlsb_para_xlsx
    from frequencia import atualizar_frequencias
    from gravacao import _mapear_abas

    with tempfile.TemporaryDirectory(prefix="rms_frequencia_simulada_") as temporario:
        caminho_xlsx = converter_xlsb_para_xlsx(relatorio, temporario)
        with ZipFile(caminho_xlsx, "r") as arquivo:
            abas, _epoch = _mapear_abas(arquivo)
            _substituicoes, resumo = atualizar_frequencias(
                arquivo, abas, resultado_principal)
    return resumo


def _total_registros_mes(resultado, mes):
    """Conta Atendimentos + Online no ano vigente para um fallback de CRM."""
    from frequencia import _data_valor

    registros = list(getattr(resultado, "atendimentos", ())) + list(
        getattr(resultado, "online", ()))
    datas = [_data_valor((registro.campos or {}).get("data"))
             for registro in registros]
    ano = (getattr(resultado, "frequencia", {}) or {}).get("ano")
    if ano is None:
        ano = max((data.year for data in datas if data is not None), default=None)
    if ano is None:
        return 0
    return sum(1 for data in datas if data is not None
               and data.year == ano and data.month == mes)


def simular_bases_adicionais(relatorio, caminho_reclamacoes, caminho_telefonia, selecao,
                             caminho_nps=None, resultado_principal=None):
    """Lê e valida as bases opcionais; não altera nenhum arquivo."""
    out = {"reclamacoes": [], "telefonia": {}, "updates_telefonia": [],
           "updates_reclamacoes": [],
           "nps": None, "avisos": [], "pendencias": [], "assinaturas": []}
    for path in (caminho_reclamacoes, caminho_telefonia, caminho_nps):
        out["assinaturas"].append(_assinatura_arquivo(path) if path else None)
    if caminho_reclamacoes:
        destino = _destino_reclamacoes(relatorio)
        records, avisos, pendencias, periodo = _reclamacoes(
            caminho_reclamacoes, destino, selecao)
        out["reclamacoes"] = records
        out["periodo_reclamacoes"] = periodo
        out["avisos"].extend(avisos)
        out["pendencias"].extend(pendencias)
        out["destino_reclamacoes"] = destino
        updates, avisos_resumo = _resumo_reclamacoes(relatorio, records, periodo)
        out["updates_reclamacoes"] = updates
        out["avisos"].extend(avisos_resumo)
    if caminho_telefonia:
        vals, updates, avisos = _telefonia(caminho_telefonia, relatorio, selecao)
        out["telefonia"], out["updates_telefonia"] = vals, updates
        out["avisos"].extend(avisos)
    if caminho_nps:
        from bases_nps import simular_nps
        frequencia = {}
        if resultado_principal is not None:
            try:
                frequencia = _frequencia_prevista(relatorio, resultado_principal)
            except Exception as exc:
                out["avisos"].append(
                    "FREQUÊNCIA/NPS: não foi possível prever o Total Geral do mês a partir "
                    f"da simulação principal ({type(exc).__name__}); será usado o valor já "
                    "presente no modelo, se houver.")
        nps = simular_nps(relatorio, caminho_nps, selecao,
                          frequencia_prevista=frequencia)
        out["nps"] = nps
        out["avisos"].extend(nps.avisos)
        out["pendencias"].extend(nps.pendencias)
    return out


def aplicar_bases_adicionais(caminho_saida, adicional, resultado):
    """Atualiza XMLs do XLSX de saída, preservando estilos e demais componentes."""
    if not adicional:
        return
    if any(_assinatura_arquivo(path) != fingerprint
           for path, fingerprint in zip(adicional.get("paths", ()), adicional.get("assinaturas", ()))
           if path and fingerprint):
        raise ErroValidacao(["Uma base adicional foi alterada desde a simulação. Simule novamente."])
    from gravacao import (_mapear_abas, _preparar_estilos_data, _atualizar_planilha,
                          _xml_ler, _xml_serializar, _atualizar_celula,
                          _desanexar_querytables)
    substituicoes = {}
    removidas = set()
    with ZipFile(caminho_saida, "r") as zin:
        abas, epoch = _mapear_abas(zin)
        styles_atualizados, resolver_estilo_data = _preparar_estilos_data(zin)
        info = adicional.get("destino_reclamacoes")
        registros = adicional.get("reclamacoes", ())
        if info and registros:
            # Garante tabela/linha livre conforme a cópia XLSX convertida, não o XLSB original.
            info = _destino_reclamacoes(caminho_saida)
            item = abas.get(normalizar(info.aba))
            if not item:
                raise ValueError(f"A aba de saída '{info.aba}' não foi localizada no pacote XLSX.")
            caminho_xml = item[1]
            substituicoes.update(_atualizar_planilha(
                zin, caminho_xml, info, registros, "RECLAMACOES_BASE", epoch,
                resolver_estilo_data, resultado))
        updates_todas = (list(adicional.get("updates_reclamacoes", ()))
                         + list(adicional.get("updates_telefonia", ())))
        for aba, coord, valor in updates_todas:
            if (isinstance(valor, tuple) and len(valor) == 2
                    and valor[0] == _MARCADOR_TOTAL_FREQUENCIA):
                totais_mes = (getattr(resultado, "frequencia", {}) or {}).get(
                    "total_geral_por_mes", {})
                total_frequencia = totais_mes.get(valor[1])
                valor = int(total_frequencia if total_frequencia
                            else _total_registros_mes(resultado, valor[1]))
            item = abas.get(normalizar(aba))
            if not item:
                raise ValueError(f"A aba de indicadores '{aba}' não foi localizada no pacote XLSX.")
            caminho_xml = item[1]
            xml = substituicoes.get(caminho_xml, zin.read(caminho_xml))
            root = _xml_ler(xml)
            cell = root.find(f".//{_q(_NS_MAIN, 'c')}[@r='{coord}']")
            if cell is None:
                _letra, numero = coordinate_from_string(coord)
                sheet_data = root.find(_q(_NS_MAIN, "sheetData"))
                row = next((r for r in sheet_data.findall(_q(_NS_MAIN, "row"))
                            if r.get("r") == str(numero)), None)
                if row is None:
                    row = ET.Element(_q(_NS_MAIN, "row"), {"r": str(numero)})
                    rows = list(sheet_data.findall(_q(_NS_MAIN, "row")))
                    rows.append(row)
                    rows.sort(key=lambda r: int(r.get("r", "0")))
                    for old in list(sheet_data):
                        if old.tag == _q(_NS_MAIN, "row"):
                            sheet_data.remove(old)
                    sheet_data.extend(rows)
                cell = ET.Element(_q(_NS_MAIN, "c"), {"r": coord})
                same_row = row.findall(_q(_NS_MAIN, "c"))
                styled = next((c.get("s") for c in same_row if c.get("s")), None)
                if styled:
                    cell.set("s", styled)
                same_row.append(cell)
                same_row.sort(key=lambda c: column_index_from_string(
                    "".join(ch for ch in c.get("r", "") if ch.isalpha())))
                for old in list(row):
                    if old.tag == _q(_NS_MAIN, "c"):
                        row.remove(old)
                row.extend(same_row)
            _atualizar_celula(cell, valor, epoch, resolver_estilo_data)
            substituicoes[caminho_xml] = _xml_serializar(root, xml)
        nps = adicional.get("nps")
        if nps and (nps.registros or nps.updates_resumo):
            from bases_nps import _cabecalho_destino, escrever_nps_xml
            destino_nps, dataframe_nps = _cabecalho_destino(caminho_saida)
            substituicoes.update(escrever_nps_xml(
                zin, abas, epoch, resolver_estilo_data, nps, resultado,
                destino_nps, dataframe_nps))
        if styles_atualizados() is not None:
            substituicoes["xl/styles.xml"] = styles_atualizados()
        _desanexar_querytables(zin, substituicoes, removidas)
        fd, temp = tempfile.mkstemp(prefix=".bases-", suffix=".xlsx", dir=Path(caminho_saida).parent)
        os.close(fd)
        try:
            with ZipFile(temp, "w") as zout:
                for entry in zin.infolist():
                    if entry.filename in removidas:
                        continue
                    zout.writestr(entry, substituicoes.get(entry.filename, zin.read(entry.filename)))
            with ZipFile(temp) as check:
                bad = check.testzip()
                if bad:
                    raise ValueError(f"Saída inválida após integração: {bad}")
                for nome_xml, conteudo in substituicoes.items():
                    try:
                        _xml_ler(conteudo)
                    except ET.ParseError as exc:
                        raise ValueError(f"XML inválido em '{nome_xml}' após integração: {exc}") from exc
            # No Windows, não se pode substituir o arquivo enquanto o próprio
            # processo ainda o mantém aberto como ZipFile. Fechamos antes da
            # publicação atômica; o __exit__ subsequente tolera close repetido.
            zin.close()
            try:
                os.replace(temp, caminho_saida)
            except PermissionError as exc:
                raise PermissionError(
                    "O Windows bloqueou a publicação do relatório. Feche o arquivo de destino "
                    "se estiver aberto no Excel e verifique se você tem permissão de gravação "
                    "na pasta; depois escolha Gravar novamente. A cópia de entrada foi preservada."
                ) from exc
        finally:
            if os.path.exists(temp):
                os.unlink(temp)


def gravar_com_bases(caminho_relatorio, caminho_acionamentos, caminho_saida,
                      adicional, *, selecao, sobrescrever=False, resultado_previo=None,
                      autorizar_substituicao_nps=False):
    """Gera primeiro a cópia RMS principal e publica-a atomicamente após o complemento."""
    from gravacao import gravar
    saida = Path(caminho_saida).expanduser().resolve()
    entradas = [Path(caminho_relatorio).expanduser().resolve(),
                Path(caminho_acionamentos).expanduser().resolve()]
    if adicional:
        entradas.extend(Path(p).expanduser().resolve() for p in adicional.get("paths", ()) if p)
    if saida.suffix.lower() != ".xlsx":
        raise ValueError("O arquivo de saída precisa ter extensão .xlsx.")
    if saida in entradas:
        raise ErroValidacao(["O arquivo de saída não pode ser igual a nenhum dos arquivos de entrada."])
    if not saida.parent.is_dir():
        raise FileNotFoundError(f"A pasta de saída não existe: {saida.parent}")
    if saida.exists() and not sobrescrever:
        raise FileExistsError(f"O arquivo de saída já existe: {saida}")
    fd, temporario = tempfile.mkstemp(prefix=f".{saida.stem}-", suffix=".xlsx", dir=saida.parent)
    os.close(fd)
    os.unlink(temporario)
    try:
        res = gravar(caminho_relatorio, caminho_acionamentos, temporario,
                     sobrescrever=False, selecao=selecao, resultado_previo=resultado_previo)
        if adicional:
            nps = adicional.get("nps")
            if nps is not None:
                nps.autorizar_substituicao = bool(autorizar_substituicao_nps)
            aplicar_bases_adicionais(temporario, adicional, res)
            res.bases_adicionais = adicional
        if saida.exists() and not sobrescrever:
            raise FileExistsError(f"O arquivo de saída já existe: {saida}")
        os.replace(temporario, saida)
        return res
    finally:
        if os.path.exists(temporario):
            os.unlink(temporario)
