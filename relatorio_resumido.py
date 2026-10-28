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

from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Iterable, Mapping, Sequence

import pandas as pd

from planilhas import abrir_excel, ler_aba, linhas_dataframe
from texto import normalizar, vazio


# ---------------------------------------------------------------------------
# Contrato de saída observado no arquivo RelatórioResumidoSetembro2026.xlsx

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


# ---------------------------------------------------------------------------
# Aliases da base única de origem

CAMPOS_ORIGEM = {
    "origem": (
        "origem", "tipo de origem", "aba origem", "categoria", "destino",
        "tipo registro", "fonte",
    ),
    "data": ("data criação", "data criacao", "data", "data atendimento"),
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
    "valor_rede": (
        "valor redemais - (confirmado)", "valor redemais", "valor rms",
    ),
    "data_confirmada": ("data - (confirmada)", "data confirmada"),
    "cancelamento_motivo": ("cancelamento motivo", "motivo cancelamento"),
    "data_adesao": ("data adesão", "data adesao"),
}


def _normalizar_cabecalho(valor: object) -> str:
    return normalizar(valor).replace("_", " ")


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

    ``clientes=None`` deixa os registros sem filtro; uma seleção vazia retorna
    lista vazia. A semântica do seletor visual para seleção vazia ainda precisa
    ser confirmada antes de conectar a geração final.
    """
    if clientes is None:
        return list(registros)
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


def _competencia_data(valor):
    if isinstance(valor, (datetime, date)):
        return valor.year, valor.month
    if isinstance(valor, str) and valor.strip():
        data = pd.to_datetime(valor, dayfirst=True, errors="coerce")
        if not pd.isna(data):
            return data.year, data.month
    return None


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

    clientes = {}
    datas = []
    linhas = 0
    abas_origem = []
    wb = abrir_excel(base)
    try:
        for aba in wb.sheet_names:
            previa = ler_aba(wb, aba, nrows=35)
            cabecalho = None
            mapa = None
            for indice, valores in enumerate(linhas_dataframe(previa)):
                candidato = construir_mapa_colunas(valores)
                if not validar_mapa(candidato):
                    cabecalho, mapa = indice, candidato
                    break
            if cabecalho is None:
                continue

            abas_origem.append(aba)
            dataframe = ler_aba(wb, aba)
            indices = (mapa["data"], mapa["cliente"])
            for indice, registro in enumerate(linhas_dataframe(dataframe)):
                if indice <= cabecalho or not any(not vazio(valor) for valor in registro):
                    continue
                linhas += 1
                for coluna in indices:
                    if coluna >= len(registro):
                        continue
                    valor = registro[coluna]
                    if vazio(valor):
                        continue
                    if coluna == mapa["data"]:
                        datas.append(valor)
                    elif coluna == mapa["cliente"]:
                        chave = normalizar(valor)
                        if chave:
                            clientes.setdefault(chave, str(valor).strip())
    finally:
        wb.close()

    if not abas_origem:
        raise ValueError(
            "A base não contém abas com os campos Data, Cliente, Contrato, Plano e Status.")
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


__all__ = [
    "ATENDIMENTO_COLUNAS", "CONTATO_ATIVO_COLUNAS", "AGENDAMENTO_COLUNAS",
    "TELESSAÚDE_COLUNAS", "DESTINOS", "CAMPOS_ORIGEM", "construir_mapa_colunas",
    "validar_mapa", "extrair_clientes", "filtrar_por_clientes",
    "ResultadoResumido", "OcorrenciaResumido",
    "classificar_registro", "simular_registros", "validar_competencia",
    "validar_arquivos_resumido",
]
