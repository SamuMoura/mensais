"""Esqueleto do gerador do Relatório Resumido RMS.

O relatório resumido observado possui quatro abas de destino:

- ATENDIMENTO
- CONTATO ATIVO
- AGENDAMENTO
- TELESSAÚDE

Este módulo separa leitura, classificação, montagem das linhas e descoberta
dos clientes para a seleção múltipla da interface. A simulação e a gravação
ainda não estão conectadas: a ativação depende da homologação da base única
de origem e do modelo de saída.

Regra de saída: o Relatório Resumido é um retrato de uma única competência.
Ao gerar, devem ser mantidos os cabeçalhos do modelo e substituídas todas as
linhas de dados preexistentes pelos registros da competência atual; nenhum
histórico de outros meses deve ser transportado.

A base única pode ser:

1. uma aba única com todos os registros e um campo que identifique a origem;
2. um arquivo com abas que sigam o mesmo esquema lógico;
3. uma exportação consolidada em que o classificador consiga distinguir
   atendimento, contato ativo, agendamento e telessaúde.

O módulo não deve adivinhar a origem quando o registro não tiver informação
suficiente. Nesses casos, retorna pendência.
"""
from __future__ import annotations

from copy import copy
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Iterable, Mapping, Sequence

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles.numbers import is_datetime
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel

import mapeamento as m
from planilhas import abrir_excel, ler_aba, linhas_dataframe
from texto import normalizar, vazio


# ---------------------------------------------------------------------------
# Contrato de saída homologado no modelo canônico do Relatório Resumido.

ATENDIMENTO_COLUNAS = (
    "Data Criação", "Canal Contato", "Cliente", "Cliente Contrato", "Plano",
    "Nome", "CPF", "CPF Titular", "Cidade", "Uf", "Tipo Solicitação",
    "Comentário", "Status", "Data Finalização",
)

CONTATO_ATIVO_COLUNAS = ATENDIMENTO_COLUNAS

AGENDAMENTO_COLUNAS = (
    "Data Criação", "Canal Contato", "Cliente", "Cliente Contrato", "Plano",
    "Nome", "CPF", "CPF Titular", "Cidade", "Uf", "Tipo Solicitação",
    "Especialidade", "Data Envio Ao Cliente", "Prestador - (Confirmado)",
    "Cidade Estado - (Confirmado)", "Valor Particular - (Confirmado)",
    "Valor Redemais - (Confirmado)", "Data - (Confirmada)", "Status",
    "Cancelamento Motivo", "Data Adesão",
)

TELESSAUDE_COLUNAS = (
    "Data", "Canal Contato", "Cliente", "Contrato", "Plano", "Paciente",
    "CPF Paciente", "Tipo", "Especialidade", "Status",
)

DESTINOS = {
    "ATENDIMENTO": ATENDIMENTO_COLUNAS,
    "CONTATO ATIVO": CONTATO_ATIVO_COLUNAS,
    "AGENDAMENTO": AGENDAMENTO_COLUNAS,
    "TELESSAÚDE": TELESSAUDE_COLUNAS,
}


# Coluna de valor do modelo -> coluna PNE correspondente, que só alguns modelos têm.
COLUNAS_VALOR_PNE = {
    normalizar("Valor Particular - (Confirmado)"): m.CABECALHO_PARTICULAR_PNE,
    normalizar("Valor Redemais - (Confirmado)"): m.CABECALHO_REDE_PNE,
}
# Colunas sempre gravadas como data, qualquer que seja a formatação do modelo.
COLUNAS_DATA = frozenset(normalizar(nome) for nome in (
    "Data", "Data Criação", "Data Finalização", "Data Envio Ao Cliente",
    "Data - (Confirmada)", "Data Adesão",
))
FORMATO_DATA = "dd/mm/yyyy"
_FORMATOS_TEXTO_DATA = tuple(
    data + hora
    for data in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%y")
    for hora in ("", " %H:%M", " %H:%M:%S", "T%H:%M:%S", " %H:%M:%S.%f")
)
# Seriais do Excel entre 2000 e 2099; fora disso o número não é tratado como data.
_SERIAL_MINIMO, _SERIAL_MAXIMO = 36526, 73051


# ---------------------------------------------------------------------------
# Aliases da base única de origem

CAMPOS_ORIGEM = {
    "origem": (
        "origem", "tipo de origem", "aba origem", "categoria", "destino",
        "tipo registro", "fonte",
    ),
    "data": ("data criação", "data criacao", "data", "data atendimento"),
    "protocolo": ("protocolo", "número protocolo", "numero protocolo"),
    "canal": ("canal contato", "canal", "meio de contato"),
    "cliente": ("cliente", "nome cliente"),
    "contrato": ("cliente contrato", "contrato", "programa"),
    "plano": ("plano", "produto"),
    "nome": ("nome", "paciente", "nome paciente", "usuário", "usuario"),
    "cpf": ("cpf", "cpf paciente", "cpf usuário", "cpf usuario"),
    "cpf_titular": ("cpf titular",),
    "cidade": ("cidade",),
    "uf": ("uf", "estado"),
    "tipo_solicitacao": ("tipo solicitação", "tipo solicitacao", "tipo", "motivo"),
    "comentario": ("comentário", "comentario", "observação", "observacao"),
    "status": ("status", "situação", "situacao"),
    "data_finalizacao": ("data finalização", "data finalizacao", "data encerramento"),
    "especialidade": ("especialidade", "especialidades"),
    "data_envio": ("data envio ao cliente", "data de resposta", "data resposta"),
    "prestador": ("prestador - (confirmado)", "prestador", "prestador confirmado"),
    "cidade_estado": (
        "cidade estado - (confirmado)", "cidade estado", "cidade/estado",
    ),
    "valor_particular": (
        "valor particular - (confirmado)", "valor particular",
    ),
    "valor_rede": ("valor redemais - (confirmado)", "valor redemais",
                   "valor rede mais", "valor rms"),
    "valor_particular_pne": (m.CABECALHO_PARTICULAR_PNE,),
    "valor_rede_pne": (m.CABECALHO_REDE_PNE,),
    "data_confirmada": ("data - (confirmada)", "data confirmada"),
    "cancelamento_motivo": ("cancelamento motivo", "motivo cancelamento"),
    "data_adesao": ("data adesão", "data adesao"),
}

# A base homologada distribui as origens por abas. "AGENDAMENTO STATUS REAL"
# complementa a aba AGENDAMENTO com o estado confirmado pelo CRM e não deve ser
# importada como uma segunda cópia dos mesmos protocolos.
ABAS_ORIGEM_DESTINO = {
    "acionamento": "ATENDIMENTO",
    "contato ativo e cobranca": "CONTATO ATIVO",
    "agendamento": "AGENDAMENTO",
    "telessaude": "TELESSAÚDE",
}
ABA_STATUS_REAL = "agendamento status real"


def _normalizar_cabecalho(valor: object) -> str:
    return m.normalizar_cabecalho(valor).replace("_", " ")


def construir_mapa_colunas(cabecalhos: Sequence[object]) -> dict[str, int]:
    """Resolve cabeçalhos reais para índices da base única.

    A função não exige que todos os campos opcionais existam. Campos
    obrigatórios são validados por ``validar_mapa``.
    """
    por_nome = {_normalizar_cabecalho(v): i for i, v in enumerate(cabecalhos)}
    mapa: dict[str, int] = {}
    for campo, aliases in CAMPOS_ORIGEM.items():
        for alias in aliases:
            indice = por_nome.get(_normalizar_cabecalho(alias))
            if indice is not None:
                mapa[campo] = indice
                break
    return mapa


def validar_mapa(mapa: Mapping[str, int]) -> list[str]:
    obrigatorios = ("data", "cliente", "contrato", "plano", "status")
    return [f"Campo obrigatório ausente na base: {campo}."
            for campo in obrigatorios if campo not in mapa]


def extrair_clientes(caminho) -> dict[str, str]:
    """Lista clientes distintos de abas consolidadas com schema reconhecido.

    A chave usa normalização exata (caixa/acentos/espaços), sem aproximar
    nomes jurídicos ou unir entidades distintas. Cada opção continua incluindo
    todos os contratos encontrados para aquele valor de Cliente.
    """
    wb = abrir_excel(caminho)
    clientes: dict[str, str] = {}
    encontrou_schema = False
    try:
        for aba in wb.sheet_names:
            previa = ler_aba(wb, aba, nrows=35)
            for indice_cabecalho, linha in enumerate(linhas_dataframe(previa)):
                mapa = construir_mapa_colunas(linha)
                if validar_mapa(mapa):
                    continue
                encontrou_schema = True
                dados = ler_aba(wb, aba)
                indice_cliente = mapa["cliente"]
                for idx, registro in enumerate(linhas_dataframe(dados)):
                    if idx <= indice_cabecalho or indice_cliente >= len(registro):
                        continue
                    valor = registro[indice_cliente]
                    if pd.isna(valor) or not str(valor).strip():
                        continue
                    chave = normalizar(valor)
                    if chave:
                        clientes.setdefault(chave, str(valor).strip())
                break
    finally:
        wb.close()
    if not encontrou_schema:
        raise ValueError("Não foi encontrada aba com Data, Cliente, Contrato, Plano e Status reconhecíveis.")
    return dict(sorted(clientes.items(), key=lambda item: item[1].casefold()))


def filtrar_por_clientes(registros: Iterable[Mapping[str, object]], clientes):
    """Filtra somente por Cliente; assim, todos os contratos são preservados.

    Uma seleção vazia ou ausente retorna lista vazia: a tela nunca deve
    interpretar ausência de caixas marcadas como autorização para gerar para
    todos os clientes.
    """
    if clientes is None:
        return []
    selecionados = {normalizar(cliente) for cliente in clientes if normalizar(cliente)}
    if not selecionados:
        return []
    return [registro for registro in registros
            if normalizar(_valor(registro, "cliente")) in selecionados]


# ---------------------------------------------------------------------------
# Resultado e classificação

@dataclass(frozen=True)
class OcorrenciaResumido:
    linha: int
    mensagem: str
    destino: str = ""


@dataclass
class ResultadoResumido:
    linhas: dict[str, list[dict]] = field(
        default_factory=lambda: {destino: [] for destino in DESTINOS}
    )
    pendencias: list[OcorrenciaResumido] = field(default_factory=list)
    avisos: list[OcorrenciaResumido] = field(default_factory=list)
    total_lido: int = 0
    competencia: tuple[int, int] | None = None

    @property
    def total_saida(self) -> int:
        return sum(len(linhas) for linhas in self.linhas.values())


def _valor(registro: Mapping[str, object], campo: str):
    return registro.get(campo)


def _texto(valor: object):
    return None if vazio(valor) else valor


def _destino_origem(registro: Mapping[str, object]) -> str | None:
    """Resolve a origem explícita da base única.

    Os aliases abaixo são deliberadamente conservadores. A implementação final
    pode ampliar a lista quando o layout da fonte for confirmado.
    """
    valor = normalizar(_valor(registro, "origem"))
    aliases = {
        "atendimento": "ATENDIMENTO",
        "atendimentos": "ATENDIMENTO",
        "detalhes atendimentos": "ATENDIMENTO",
        "contato ativo": "CONTATO ATIVO",
        "contatos ativos": "CONTATO ATIVO",
        "agendamento": "AGENDAMENTO",
        "agendamentos": "AGENDAMENTO",
        "teleconsulta": "TELESSAÚDE",
        "teleconsultas": "TELESSAÚDE",
        "telessaude": "TELESSAÚDE",
    }
    if valor in aliases:
        return aliases[valor]
    # Fallback somente quando o próprio tipo permitir classificação segura.
    tipo = normalizar(_valor(registro, "tipo_solicitacao"))
    if tipo == "contato ativo":
        return "CONTATO ATIVO"
    if tipo in {"consulta telesaude", "consulta telemedicina"}:
        return "TELESSAÚDE"
    if tipo in {"consulta", "exame", "orcamento de consulta", "orcamento de exame"}:
        return "AGENDAMENTO"
    return None


def _linha_destino(destino: str, registro: Mapping[str, object]) -> dict:
    if destino == "TELESSAÚDE":
        return {
            "Data": _valor(registro, "data"),
            "Canal Contato": _texto(_valor(registro, "canal")),
            "Cliente": _texto(_valor(registro, "cliente")),
            "Contrato": _texto(_valor(registro, "contrato")),
            "Plano": _texto(_valor(registro, "plano")),
            "Paciente": _texto(_valor(registro, "nome")),
            "CPF Paciente": _texto(_valor(registro, "cpf")),
            "Tipo": _texto(_valor(registro, "tipo_solicitacao")),
            "Especialidade": _texto(_valor(registro, "especialidade")),
            "Status": _texto(_valor(registro, "status")),
        }
    linha = {
        "Data Criação": _valor(registro, "data"),
        "Canal Contato": _texto(_valor(registro, "canal")),
        "Cliente": _texto(_valor(registro, "cliente")),
        "Cliente Contrato": _texto(_valor(registro, "contrato")),
        "Plano": _texto(_valor(registro, "plano")),
        "Nome": _texto(_valor(registro, "nome")),
        "CPF": _texto(_valor(registro, "cpf")),
        "CPF Titular": _texto(_valor(registro, "cpf_titular")),
        "Cidade": _texto(_valor(registro, "cidade")),
        "Uf": _texto(_valor(registro, "uf")),
        "Tipo Solicitação": _texto(_valor(registro, "tipo_solicitacao")),
        "Comentário": _texto(_valor(registro, "comentario")),
        "Status": _texto(_valor(registro, "status")),
        "Data Finalização": _valor(registro, "data_finalizacao"),
    }
    if destino == "AGENDAMENTO":
        linha.update({
            "Especialidade": _texto(_valor(registro, "especialidade")),
            "Data Envio Ao Cliente": _valor(registro, "data_envio"),
            "Prestador - (Confirmado)": _texto(_valor(registro, "prestador")),
            "Cidade Estado - (Confirmado)": _texto(_valor(registro, "cidade_estado")),
            "Valor Particular - (Confirmado)": _valor(registro, "valor_particular"),
            "Valor Redemais - (Confirmado)": _valor(registro, "valor_rede"),
            m.CABECALHO_PARTICULAR_PNE: _valor(registro, "valor_particular_pne"),
            m.CABECALHO_REDE_PNE: _valor(registro, "valor_rede_pne"),
            "Data - (Confirmada)": _valor(registro, "data_confirmada"),
            "Cancelamento Motivo": _texto(_valor(registro, "cancelamento_motivo")),
            "Data Adesão": _valor(registro, "data_adesao"),
        })
    return linha


def classificar_registro(registro: Mapping[str, object], linha: int,
                         resultado: ResultadoResumido) -> None:
    destino = _destino_origem(registro)
    if destino is None:
        resultado.pendencias.append(OcorrenciaResumido(
            linha, "Origem do registro não identificada com segurança."))
        return
    if vazio(_valor(registro, "cliente")):
        resultado.pendencias.append(OcorrenciaResumido(
            linha, "Cliente vazio; registro não pode ser roteado.", destino))
        return
    resultado.linhas[destino].append(_linha_destino(destino, registro))


def simular_registros(registros: Iterable[Mapping[str, object]]) -> ResultadoResumido:
    """Classifica registros lógicos de uma base única, sem gravar arquivo."""
    resultado = ResultadoResumido()
    for linha, registro in enumerate(registros, 2):
        resultado.total_lido += 1
        classificar_registro(registro, linha, resultado)
    return resultado


def _para_data(valor):
    """Converte data, texto de data ou serial do Excel; None se não for data."""
    if isinstance(valor, (datetime, date)):
        return valor
    if isinstance(valor, str):
        texto = " ".join(valor.split())
        for formato in _FORMATOS_TEXTO_DATA:
            try:
                return datetime.strptime(texto, formato)
            except ValueError:
                continue
        try:
            valor = float(texto)
        except ValueError:
            return None
    if (isinstance(valor, (int, float)) and not isinstance(valor, bool)
            and _SERIAL_MINIMO <= valor < _SERIAL_MAXIMO):
        return from_excel(valor)
    return None


def _competencia_data(valor):
    data = _para_data(valor)
    return (data.year, data.month) if data is not None else None


def validar_competencia(registros: Iterable[Mapping[str, object]]) -> list[str]:
    """Retorna erro se a fonte não for um recorte mensal único."""
    competencias = set()
    for registro in registros:
        competencia = _competencia_data(_valor(registro, "data"))
        if competencia:
            competencias.add(competencia)
    if len(competencias) > 1:
        rotulos = ", ".join(f"{ano:04d}-{mes:02d}" for ano, mes in sorted(competencias))
        return [f"A base única contém mais de uma competência: {rotulos}."]
    return []


def _cabecalho_aba(wb, aba):
    previa = ler_aba(wb, aba, nrows=35)
    for indice, valores in enumerate(linhas_dataframe(previa)):
        mapa = construir_mapa_colunas(valores)
        if not validar_mapa(mapa):
            return indice, mapa, ler_aba(wb, aba)
    return None, None, None


def _valor_linha(row, indice):
    if indice is None or indice >= len(row):
        return None
    valor = row[indice]
    return None if vazio(valor) else valor


def _registro_origem(row, mapa, origem):
    registro = {campo: _valor_linha(row, indice) for campo, indice in mapa.items()}
    if origem:
        registro["origem"] = origem
    return registro


def _chave_protocolo(valor):
    if vazio(valor):
        return ""
    try:
        numero = float(str(valor).strip())
        if numero.is_integer():
            return str(int(numero))
    except (TypeError, ValueError, OverflowError):
        pass
    return str(valor).strip().casefold()


def _ler_registros_base(caminho_base):
    """Lê as abas RMS homologadas; a aba de Status Real só atualiza agendamentos."""
    wb = abrir_excel(caminho_base)
    try:
        por_nome = {normalizar(aba): aba for aba in wb.sheet_names}
        conhecidas = set(ABAS_ORIGEM_DESTINO).intersection(por_nome)
        registros = []
        abas_lidas = []

        if conhecidas:
            faltantes = set(ABAS_ORIGEM_DESTINO) - set(por_nome)
            if faltantes:
                nomes = ", ".join(sorted(faltantes))
                raise ValueError(
                    "A base consolidada está incompleta; abas de origem ausentes: "
                    f"{nomes}.")
            por_destino = {}
            for nome_normalizado, destino in ABAS_ORIGEM_DESTINO.items():
                aba = por_nome[nome_normalizado]
                cabecalho, mapa, dataframe = _cabecalho_aba(wb, aba)
                if cabecalho is None:
                    raise ValueError(
                        f"A aba de origem '{aba}' não possui Data, Cliente, Contrato, Plano e Status reconhecíveis.")
                linhas = list(linhas_dataframe(dataframe))
                atuais = []
                for indice, row in enumerate(linhas):
                    if indice <= cabecalho or not any(not vazio(v) for v in row):
                        continue
                    atuais.append(_registro_origem(row, mapa, destino))
                por_destino[destino] = atuais
                abas_lidas.append(aba)

            # A aba STATUS REAL tem os mesmos protocolos da origem principal,
            # com estados atualizados. Aplicamos o status por Protocolo e só
            # acrescentamos registros que existam exclusivamente nela.
            aba_status = por_nome.get(ABA_STATUS_REAL)
            if aba_status:
                cabecalho, mapa, dataframe = _cabecalho_aba(wb, aba_status)
                if cabecalho is None or "protocolo" not in mapa or "status" not in mapa:
                    raise ValueError(
                        f"A aba '{aba_status}' precisa conter Protocolo e Status reconhecíveis.")
                linhas = list(linhas_dataframe(dataframe))
                complementos = []
                for indice, row in enumerate(linhas):
                    if indice <= cabecalho or not any(not vazio(v) for v in row):
                        continue
                    complementos.append(_registro_origem(row, mapa, "AGENDAMENTO"))
                principais = por_destino["AGENDAMENTO"]
                protocolos_principais = {
                    _chave_protocolo(registro.get("protocolo"))
                    for registro in principais if _chave_protocolo(registro.get("protocolo"))
                }
                status_por_protocolo = {}
                unicos_suplementares = {}
                for registro in complementos:
                    chave = _chave_protocolo(registro.get("protocolo"))
                    if not chave:
                        continue
                    if not vazio(registro.get("status")):
                        status_por_protocolo[chave] = registro["status"]
                    unicos_suplementares.setdefault(chave, registro)
                for registro in principais:
                    chave = _chave_protocolo(registro.get("protocolo"))
                    if chave in status_por_protocolo:
                        registro["status"] = status_por_protocolo[chave]
                for chave, registro in unicos_suplementares.items():
                    if chave not in protocolos_principais:
                        principais.append(registro)
                abas_lidas.append(aba_status)

            for destino in DESTINOS:
                registros.extend(por_destino.get(destino, ()))
            return registros, tuple(abas_lidas)

        # Compatibilidade com fontes consolidadas em uma única aba, nas quais
        # a coluna Origem/Tipo Solicitação identifica o destino.
        for aba in wb.sheet_names:
            cabecalho, mapa, dataframe = _cabecalho_aba(wb, aba)
            if cabecalho is None:
                continue
            linhas = list(linhas_dataframe(dataframe))
            for indice, row in enumerate(linhas):
                if indice <= cabecalho or not any(not vazio(v) for v in row):
                    continue
                registros.append(_registro_origem(row, mapa, None))
            abas_lidas.append(aba)
        if not registros:
            raise ValueError(
                "A base não contém abas reconhecíveis com Data, Cliente, Contrato, Plano e Status.")
        return registros, tuple(abas_lidas)
    finally:
        wb.close()


def validar_arquivos_resumido(caminho_base, caminho_modelo) -> dict:
    """Valida a base mensal e o modelo sem gravar nem alterar nenhum arquivo."""
    base = Path(caminho_base).expanduser()
    modelo = Path(caminho_modelo).expanduser()
    if not base.is_file():
        raise ValueError(f"Base consolidada não encontrada: {base}")
    if not modelo.is_file():
        raise ValueError(f"Modelo do Relatório Resumido não encontrado: {modelo}")
    if base.resolve() == modelo.resolve():
        raise ValueError("A base consolidada e o modelo precisam ser arquivos diferentes.")

    registros, abas_origem = _ler_registros_base(base)
    clientes = {}
    datas = []
    linhas = len(registros)
    for registro in registros:
        valor_data = registro.get("data")
        valor_cliente = registro.get("cliente")
        if not vazio(valor_data):
            datas.append(valor_data)
        if not vazio(valor_cliente):
            chave = normalizar(valor_cliente)
            if chave:
                clientes.setdefault(chave, str(valor_cliente).strip())
    if not linhas or not clientes:
        raise ValueError("A base não contém registros válidos com Cliente preenchido.")
    competencias = {_competencia_data(data) for data in datas}
    competencias.discard(None)
    if not competencias:
        raise ValueError("Não foi possível identificar uma competência válida na coluna Data.")
    erros_competencia = validar_competencia({"data": data} for data in datas)
    if erros_competencia:
        raise ValueError(" ".join(erros_competencia))

    modelo_wb = abrir_excel(modelo)
    aliases_destino = {
        "ATENDIMENTO": {"atendimento", "atendimentos"},
        "CONTATO ATIVO": {"contato ativo", "contatos ativos"},
        "AGENDAMENTO": {"agendamento", "agendamentos"},
        "TELESSAÚDE": {"telessaude", "teleconsulta", "teleconsultas"},
    }
    try:
        abas_modelo = list(modelo_wb.sheet_names)
        abas_por_nome = {normalizar(aba): aba for aba in abas_modelo}
        faltantes = []
        cabecalhos_invalidos = []
        for destino, aliases in aliases_destino.items():
            nome_aba = next((abas_por_nome[alias] for alias in aliases
                             if alias in abas_por_nome), None)
            if nome_aba is None:
                faltantes.append(destino)
                continue
            esperados = {normalizar(coluna) for coluna in DESTINOS[destino]}
            encontrou_cabecalho = any(
                esperados <= {normalizar(valor) for valor in linha if not vazio(valor)}
                for linha in linhas_dataframe(ler_aba(modelo_wb, nome_aba, nrows=35))
            )
            if not encontrou_cabecalho:
                cabecalhos_invalidos.append(destino)
        if faltantes:
            raise ValueError(
                "O modelo não contém as quatro abas de destino esperadas. Ausentes: "
                + ", ".join(faltantes) + ".")
        if cabecalhos_invalidos:
            raise ValueError(
                "Cabeçalhos obrigatórios não reconhecidos nas abas: "
                + ", ".join(cabecalhos_invalidos) + ".")
    finally:
        modelo_wb.close()

    ano, mes = next(iter(competencias))
    return {
        "linhas": linhas,
        "clientes": len(clientes),
        "competencia": (ano, mes),
        "abas_origem": tuple(abas_origem),
        "abas_modelo": tuple(abas_modelo),
    }


def simular_arquivos_resumido(caminho_base, caminho_modelo, clientes):
    """Valida e monta a prévia exclusivamente para a seleção informada."""
    if not clientes:
        raise ValueError("Nenhum cliente selecionado; nenhum relatório será gerado.")
    info = validar_arquivos_resumido(caminho_base, caminho_modelo)
    registros, _ = _ler_registros_base(caminho_base)
    selecionados = filtrar_por_clientes(registros, clientes)
    if not selecionados:
        raise ValueError("A seleção não corresponde a nenhum Cliente preenchido na base.")
    resultado = simular_registros(selecionados)
    resultado.competencia = info["competencia"]
    return resultado


def gravar_relatorio_resumido(caminho_base, caminho_modelo, caminho_saida, clientes):
    """Grava uma nova cópia XLSX com cabeçalhos e somente os clientes selecionados."""
    saida = Path(caminho_saida).expanduser()
    base = Path(caminho_base).expanduser().resolve()
    modelo = Path(caminho_modelo).expanduser().resolve()
    if not clientes:
        raise ValueError("Nenhum cliente selecionado; nenhum relatório será gerado.")
    if saida.suffix.casefold() != ".xlsx":
        raise ValueError("A saída do Relatório Resumido deve ser um arquivo .xlsx.")
    if saida.resolve() in {base, modelo}:
        raise ValueError("A saída deve ser uma nova cópia, diferente da base e do modelo.")

    resultado = simular_arquivos_resumido(caminho_base, caminho_modelo, clientes)
    wb = load_workbook(modelo)
    aliases_destino = {
        "ATENDIMENTO": {"atendimento", "atendimentos"},
        "CONTATO ATIVO": {"contato ativo", "contatos ativos"},
        "AGENDAMENTO": {"agendamento", "agendamentos"},
        "TELESSAÚDE": {"telessaude", "teleconsulta", "teleconsultas"},
    }
    por_nome = {normalizar(ws.title): ws for ws in wb.worksheets}
    try:
        for destino, cabecalhos_esperados in DESTINOS.items():
            ws = next((por_nome[nome] for nome in aliases_destino[destino]
                       if nome in por_nome), None)
            if ws is None:
                raise ValueError(f"A aba de destino '{destino}' não existe no modelo XLSX.")
            cabecalhos = [celula.value for celula in ws[1]]
            indices = {normalizar(valor): indice + 1
                       for indice, valor in enumerate(cabecalhos)
                       if not vazio(valor)}
            esperados = {normalizar(valor) for valor in cabecalhos_esperados}
            if not esperados <= set(indices):
                raise ValueError(f"Os cabeçalhos da aba '{destino}' não correspondem ao modelo canônico.")

            estilos_dados = []
            altura_dados = None
            if ws.max_row >= 2:
                estilos_dados = [copy(ws.cell(2, col)._style)
                                 for col in range(1, len(cabecalhos) + 1)]
                altura_dados = ws.row_dimensions[2].height
            if ws.max_row > 1:
                ws.delete_rows(2, ws.max_row - 1)

            colunas_modelo = {m.normalizar_cabecalho(valor) for valor in cabecalhos}
            linha = 2
            for registro in resultado.linhas[destino]:
                valores = {normalizar(chave): valor for chave, valor in registro.items()}
                for normal, pne in COLUNAS_VALOR_PNE.items():
                    if pne not in colunas_modelo:
                        valores[normal] = m.valor_com_pne(valores.get(normal), valores.get(pne))
                for coluna, cabecalho in enumerate(cabecalhos, 1):
                    celula = ws.cell(linha, coluna)
                    valor = valores.get(m.normalizar_cabecalho(cabecalho))
                    data = (_para_data(valor)
                            if normalizar(cabecalho) in COLUNAS_DATA else None)
                    celula.value = valor if data is None else data
                    if estilos_dados:
                        celula._style = copy(estilos_dados[coluna - 1])
                    if data is not None and is_datetime(celula.number_format) not in {
                            "date", "datetime"}:
                        celula.number_format = FORMATO_DATA
                if altura_dados is not None:
                    ws.row_dimensions[linha].height = altura_dados
                linha += 1

            ultima = max(1, linha - 1)
            ultima_coluna = get_column_letter(len(cabecalhos))
            ws.auto_filter.ref = f"A1:{ultima_coluna}{ultima}"

        saida.parent.mkdir(parents=True, exist_ok=True)
        wb.save(saida)
    finally:
        wb.close()

    # Verificação pós-gravação: quatro abas, cabeçalhos preservados e contagens
    # iguais às da simulação. Nenhum dado de mês anterior pode permanecer.
    verificado = load_workbook(saida, read_only=True, data_only=False)
    try:
        for destino, cabecalhos_esperados in DESTINOS.items():
            ws = next((planilha for planilha in verificado.worksheets
                       if normalizar(planilha.title) in aliases_destino[destino]), None)
            if ws is None:
                raise ValueError(f"A verificação da saída não encontrou a aba '{destino}'.")
            cabecalhos = [celula.value for celula in next(
                ws.iter_rows(min_row=1, max_row=1, values_only=False))]
            if not {normalizar(valor) for valor in cabecalhos_esperados} <= {
                    normalizar(valor) for valor in cabecalhos if not vazio(valor)}:
                raise ValueError(f"A saída não preservou os cabeçalhos da aba '{destino}'.")
            linhas_saida = sum(1 for row in ws.iter_rows(min_row=2, values_only=True)
                               if any(not vazio(valor) for valor in row))
            if linhas_saida != len(resultado.linhas[destino]):
                raise ValueError(f"A contagem gravada na aba '{destino}' não confere com a simulação.")
    finally:
        verificado.close()
    return resultado


__all__ = [
    "ATENDIMENTO_COLUNAS", "CONTATO_ATIVO_COLUNAS", "AGENDAMENTO_COLUNAS",
    "TELESSAUDE_COLUNAS", "DESTINOS", "CAMPOS_ORIGEM", "construir_mapa_colunas",
    "validar_mapa", "extrair_clientes", "filtrar_por_clientes",
    "ResultadoResumido", "OcorrenciaResumido",
    "classificar_registro", "simular_registros", "validar_competencia",
    "validar_arquivos_resumido", "simular_arquivos_resumido",
    "gravar_relatorio_resumido",
]
