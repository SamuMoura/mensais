"""Correspondência entre colunas de origem (ACIONAMENTOS) e destino (Relatório).

Tudo que depende de nomes de abas e colunas fica aqui, para que uma mudança
na planilha exija alterar apenas este arquivo.

Os cabeçalhos são comparados após normalização (sem acento, sem diferença de
maiúsculas/minúsculas, sem espaços sobrando), pois variam entre as abas de
origem (ex.: 'Canal Contato' x 'CANAL CONTATO', 'Uf' x 'UF').
"""
import re
from dataclasses import dataclass

from texto import normalizar, vazio

# ----------------------------------------------------------------- destino
ABA_ATENDIMENTOS = "Detalhes Atendimentos"
ABA_ONLINE = "Detalhes Consultas Online"
ABA_AGENDAMENTO = "Detalhes Agendamento"
ABA_CONTATOS_ATIVOS = "Contatos Ativos"

COLUNAS_ATENDIMENTOS = [
    "Data", "Canal de Contato", "Programa", "Nome", "CPF",
    "Tipo Usuário", "Cidade", "UF", "Motivo do contato", "Comentários",
]
COLUNAS_ONLINE = [
    "Data da consulta", "Especialidade", "Nome", "CPF",
    "Benemed", "Programa", "Observação",
]
COLUNAS_AGENDAMENTO = [
    "Data", "Canal de Contato", "Programa", "Nome", "CPF", "Cidade", "UF",
    "Motivo do contato", "Especialidades", "Data de Resposta",
    "Tempo de Resposta (Dias Úteis)", "Valor Particular", "Valor E+", "(%) Redução",
]
COLUNAS_CONTATOS_ATIVOS = [
    "Protocolo", "Data", "Canal de Contato", "Programa", "Nome", "CPF",
    "Cidade", "UF", "Motivo do contato", "Comentários",
]

DESTINOS = {
    "ATENDIMENTOS": (ABA_ATENDIMENTOS, COLUNAS_ATENDIMENTOS),
    "ONLINE": (ABA_ONLINE, COLUNAS_ONLINE),
    "AGENDAMENTO": (ABA_AGENDAMENTO, COLUNAS_AGENDAMENTO),
    "CONTATOS_ATIVOS": (ABA_CONTATOS_ATIVOS, COLUNAS_CONTATOS_ATIVOS),
}

# -------------------------------------------------- aliases de destino e origem
# Aliases dos títulos de destino encontrados nos modelos fornecidos.
ALIAS_ABA_DESTINO = {
    "ATENDIMENTOS": (ABA_ATENDIMENTOS, "Detalhado", "Detalhado Geral"),
    "ONLINE": (ABA_ONLINE, "Consultas online", "Teleconsultas", "Teleconsulta"),
    "AGENDAMENTO": (ABA_AGENDAMENTO, "Agendamentos e Orçamentos", "Agendamento"),
    "CONTATOS_ATIVOS": (
        ABA_CONTATOS_ATIVOS,
        "Base Contato Ativos",
        "Base Contato Ativo",
        "Contato Ativo",
        "Base Contatos Ativos",
    ),
}

# Campos mínimos para reconhecer cada aba na leitura/simulação. Os layouts de
# gravação são resolvidos separadamente por cabeçalho nos mapas abaixo.
ESQUEMA_LEITURA_DESTINO = {
    "ATENDIMENTOS": {
        "Data": ("Data", "Data Criação"),
        "Programa": ("Programa", "Plano"),
        "Nome": ("Nome",),
        "CPF": ("CPF",),
    },
    "ONLINE": {
        "Data da consulta": ("Data da consulta", "Data", "Data Agendada"),
        "Especialidade": ("Especialidade", "Especialidades"),
        "Nome": ("Nome",),
        "CPF": ("CPF",),
        "Programa": ("Programa", "Plano", "Contrato"),
    },
    "AGENDAMENTO": {
        "Data": ("Data", "Data Criação"),
        "Programa": ("Programa", "Plano"),
        "Nome": ("Nome",),
        "CPF": ("CPF",),
    },
    "CONTATOS_ATIVOS": {
        "Data": ("Data", "Data Criação"),
        "Canal de Contato": ("Canal de Contato", "Canal Contato", "Canal"),
        "Programa": ("Programa", "Plano"),
        "Nome": ("Nome",),
        "CPF": ("CPF",),
        "Motivo do contato": ("Motivo do contato", "Tipo Solicitação"),
        "Comentários": ("Comentários", "Comentário", "Observações"),
    },
}

# Aliases de abas de origem (nome normalizado -> nome de exibição).
ABAS_ORIGEM = {
    # Base principal de acionamentos: nomes usados em outubro e novembro.
    "acionamentos": "ACIONAMENTOS", "acionamento": "ACIONAMENTOS",
    "atendimento": "ACIONAMENTOS",
    # Agendamentos: somente nomes genéricos; abas com status real não são
    # aliases, pois possuem regras/status diferentes e não devem ser misturadas.
    "agendamentos": "AGENDAMENTOS", "agendamento": "AGENDAMENTOS",
    # Teleconsulta / telessaúde.
    "telessaude": "TELESSAÚDE", "telesaude": "TELESSAÚDE",
    "tele saude": "TELESSAÚDE", "teleconsultas": "TELESSAÚDE",
    # Contato ativo.
    "contato ativo e cobranca": "CONTATO ATIVO E COBRANÇA",
    "contato ativo": "CONTATO ATIVO E COBRANÇA",
}
ABAS_ORIGEM_ESPERADAS = {
    "acionamentos": "ACIONAMENTOS",
    "agendamentos": "AGENDAMENTOS",
    "telessaude": "TELESSAÚDE",
    "contato ativo e cobranca": "CONTATO ATIVO E COBRANÇA",
}

# Nome lógico usado pela aplicação -> cabeçalhos equivalentes no relatório.
# Na planilha real, a coluna chamada “Benemed” aparece como “Tipo Usuário”.
ALIAS_DESTINO = {
    "Benemed": ("Benemed", "Tipo Usuário"),
}

# Colunas de valor PNE: o separador, os parênteses e a abreviação variam entre
# arquivos ('Valor Particular - PNE', 'Vlr Particular- (PNE)', 'Vlr Rms - (PN E)').
CABECALHO_PARTICULAR_PNE = "valor particular - pne"
CABECALHO_REDE_PNE = "valor rms - pne"
_CABECALHOS_VALOR_PNE = {
    prefixo + nome + "pne": canonico
    for prefixo in ("valor", "vlr")
    for nome, canonico in (
        ("particular", CABECALHO_PARTICULAR_PNE), ("rms", CABECALHO_REDE_PNE),
        ("redemais", CABECALHO_REDE_PNE), ("e+", CABECALHO_REDE_PNE))
}
# Campo do valor normal -> campo do valor PNE correspondente.
PARES_VALOR_PNE = {
    "valor_particular": "valor_particular_pne",
    "valor_rede_mais": "valor_rede_mais_pne",
}


def normalizar_cabecalho(valor) -> str:
    """Como texto.normalizar, mas reúne as grafias das colunas de valor PNE."""
    nome = normalizar(valor)
    return _CABECALHOS_VALOR_PNE.get(re.sub(r"[^a-z0-9+]", "", nome), nome)


def valor_com_pne(normal, pne):
    """Valor para modelos sem coluna PNE: o PNE prevalece se preenchido (zero conta)."""
    return normal if vazio(pne) else pne


# Campo lógico -> cabeçalhos aceitos na origem (normalizados), por prioridade.
CAMPOS_ORIGEM = {
    "data": ["data criacao", "data", "data do atendimento"],
    "canal": ["canal contato"],
    "programa": ["plano"],
    "nome": ["nome", "nome do usuario"],
    "cpf": ["cpf"],
    "tipo_usuario": ["tipo usuario"],
    "cidade": ["cidade"],
    "uf": ["uf"],
    "motivo": ["tipo solicitacao"],
    "submotivo": ["submotivo solicitacao"],
    "especialidade": ["especialidade"],
    "status": ["status", "observacao"],
    "data_resposta": ["data envio ao cliente"],
    "tempo_resposta": ["sla retorno"],
    "valor_particular": ["valor particular", "valor particular - (confirmado)"],
    "valor_rede_mais": ["valor rede mais", "valor redemais - (confirmado)", "valor rms"],
    "valor_particular_pne": [CABECALHO_PARTICULAR_PNE],
    "valor_rede_mais_pne": [CABECALHO_REDE_PNE],
    "protocolo": ["protocolo"],
    "comentarios": ["comentario", "comentarios"],
    "cancelamento_motivo": ["cancelamento motivo"],
    "cpf_titular": ["cpf titular"],
    "sexo": ["sexo"],
    "data_nascimento": ["data nascimento"],
    "cod_externo": ["cod externo", "codigo externo"],
    "prestador_confirmado": ["prestador - (confirmado)"],
    "cidade_estado_confirmado": ["cidade estado - (confirmado)"],
    "data_confirmada": ["data - (confirmada)"],
    "prestador_pne": ["prestador - (pne)"],
    "cidade_estado_pne": ["cidade estado - (pne)"],
    "data_hora_pne": ["data hora - (pne)"],
    "data_adesao": ["data adesao"],
    "id_cliente_contrato": ["id cliente contrato"],
    "id_contrato_plano": ["id contrato plano"],
    "codigo_plano": ["codigo plano", "codigo do plano"],
    # Filtro por cliente: 'Cliente'/'Cliente Contrato' (ACIONAMENTOS, AGENDAMENTOS,
    # CONTATO ATIVO) ou 'CLIENTE'/'CONTRATO' (TELESSAÚDE).
    "cliente": ["cliente"],
    "contrato": ["cliente contrato", "contrato"],
}

_BASE = ["data", "canal", "programa", "nome", "cpf", "tipo_usuario",
         "cidade", "uf", "motivo", "especialidade"]
_CLIENTE = ["cliente", "contrato"]   # exigidos em TODAS as abas: base do filtro por cliente

OBRIGATORIOS = {
    "acionamentos": _BASE + ["submotivo"] + _CLIENTE,
    "agendamentos": _BASE + ["submotivo", "data_resposta", "tempo_resposta",
                              "valor_particular", "valor_rede_mais"] + _CLIENTE,
    # Em TELESSAÚDE não existe 'Submotivo Solicitação'; 'status' vira Observação.
    "telessaude": _BASE + ["status"] + _CLIENTE,
    "contato ativo e cobranca": ["data", "protocolo", "canal", "programa", "nome", "cpf",
                                 "cidade", "uf", "motivo", "comentarios"] + _CLIENTE,
}
OPCIONAIS = {
    "acionamentos": ["protocolo", "status", "cancelamento_motivo",
                     "cpf_titular", "sexo", "data_nascimento", "cod_externo",
                     "id_cliente_contrato", "id_contrato_plano", "codigo_plano",
                     "prestador_confirmado", "cidade_estado_confirmado", "data_confirmada",
                     "prestador_pne", "cidade_estado_pne", "data_hora_pne", "data_adesao"],
    "agendamentos": ["protocolo", "status", "cancelamento_motivo", "comentarios",
                     "valor_particular_pne", "valor_rede_mais_pne",
                     "cpf_titular", "sexo", "data_nascimento", "cod_externo",
                     "id_cliente_contrato", "id_contrato_plano", "codigo_plano",
                     "prestador_confirmado", "cidade_estado_confirmado", "data_confirmada",
                     "prestador_pne", "cidade_estado_pne", "data_hora_pne", "data_adesao"],
    "telessaude": ["submotivo"],
    "contato ativo e cobranca": ["id_cliente_contrato", "id_contrato_plano", "codigo_plano"],
}

# --------------------------------------------------------- mapeamento direto
# (coluna de destino, campo lógico de origem).
# Em Atendimentos, 'Comentários' é calculado em regras.py; em Contatos Ativos,
# vem diretamente do campo 'Comentário' da origem.
MAPA_ATENDIMENTOS = [
    ("Data", "data"),
    ("Canal de Contato", "canal"),
    ("Programa", "programa"),
    ("Nome", "nome"),
    ("CPF", "cpf"),
    ("Tipo Usuário", "tipo_usuario"),
    ("Cidade", "cidade"),
    ("UF", "uf"),
    ("Motivo do contato", "motivo"),
    ("Protocolo", "protocolo"),
]
# Confirmado pelo usuário: Benemed = Titular/Dependente; Observação = situação.
MAPA_ONLINE = [
    ("Data da consulta", "data"),
    ("Especialidade", "especialidade"),
    ("Nome", "nome"),
    ("CPF", "cpf"),
    ("Benemed", "tipo_usuario"),
    ("Programa", "programa"),
    ("Observação", "status"),
]
MAPA_AGENDAMENTO = [
    ("Data", "data"),
    ("Canal de Contato", "canal"),
    ("Programa", "programa"),
    ("Nome", "nome"),
    ("CPF", "cpf"),
    ("Cidade", "cidade"),
    ("UF", "uf"),
    ("Motivo do contato", "motivo"),
    ("Especialidades", "especialidade"),
    ("Data de Resposta", "data_resposta"),
    ("Tempo de Resposta (Dias Úteis)", "tempo_resposta"),
    ("Valor Particular", "valor_particular"),
    ("Valor E+", "valor_rede_mais"),
    ("(%) Redução", "reducao"),
]
MAPA_CONTATOS_ATIVOS = [
    ("Protocolo", "protocolo"),
    ("Data", "data"),
    ("Canal de Contato", "canal"),
    ("Programa", "programa"),
    ("Nome", "nome"),
    ("CPF", "cpf"),
    ("Cidade", "cidade"),
    ("UF", "uf"),
    ("Motivo do contato", "motivo"),
    ("Comentários", "comentarios"),
]

# Mapeamento de cabeçalhos reais de destino para campos lógicos da origem.
# O mapa é específico por destino, pois nomes como "Observações" têm regras
# diferentes em Atendimentos, Online e Contatos Ativos.
_MAPA_CABECALHOS_GRAVACAO = {
    "ATENDIMENTOS": {
        "Data": "data", "Data Criação": "data",
        "Canal de Contato": "canal", "Canal": "canal", "Canal Contato": "canal",
        "Contrato": "contrato", "Programa": "programa", "Plano": "programa",
        "Nome": "nome", "CPF": "cpf", "CPF Titular": "cpf_titular",
        "Tipo Usuário": "tipo_usuario",
        "Protocolo": "protocolo", "Protocolos": "protocolo",
        "Cidade": "cidade", "UF": "uf", "Motivo do contato": "motivo",
        "Tipo Solicitação": "motivo", "Comentários": "comentario_calculado",
        "Sub Motivo da Solicitação": "submotivo",
        "Sub-Motivo da Solicitação": "submotivo",
        "Comentários/Especialidade": "comentario_calculado",
        "Data de Adesão": "data_adesao", "Cód Externo": "cod_externo",
        "Observações": "observacoes_medicfacil", "Especialidade": "especialidade",
        "Especialidades": "especialidade",
        "Sub-Motivo Dúvidas e Informações": "submotivo_duvidas",
        "Sub- Motivo": "submotivo_duvidas",
    },
    "ONLINE": {
        "Data da consulta": "data", "Data": "data", "Data Agendada": "data",
        "Canal": "canal", "Canal de Contato": "canal",
        "Programa": "programa", "Plano": "programa", "Contrato": "programa",
        "Nome": "nome", "CPF": "cpf", "CPF Titular": "cpf_titular",
        "Benemed": "tipo_usuario", "Tipo Usuário": "tipo_usuario",
        "Especialidade": "especialidade", "Especialidades": "especialidade",
        "Observação": "status", "Observações": "status", "Situação": "status",
    },
    "AGENDAMENTO": {
        "Protocolo": "protocolo", "Data": "data", "Data Criação": "data",
        "Canal de Contato": "canal", "Canal Contato": "canal",
        "Contrato": "contrato", "Programa": "programa", "Plano": "programa",
        "Cliente": "cliente", "Cliente Contrato": "contrato",
        "Nome": "nome", "CPF": "cpf", "Cidade": "cidade", "UF": "uf",
        "Motivo do contato": "motivo", "Tipo Solicitação": "motivo",
        "Sub Motivo da Solicitação": "submotivo",
        "Sub-Motivo da Solicitação": "submotivo",
        "Comentário": "comentarios", "Comentários": "comentarios",
        "Especialidades": "especialidade", "Especialidade": "especialidade",
        "Data de Resposta": "data_resposta", "Data envio ao cliente": "data_resposta",
        "Tempo de Resposta (Dias Úteis)": "tempo_resposta", "SLA retorno em dias úteis": "tempo_resposta",
        "SLA retorno em dia uteis": "tempo_resposta",
        "Valor Particular": "valor_particular", "Valor Particular - (Confirmado)": "valor_particular",
        "Valor E+": "valor_rede_mais", "Valor RMS": "valor_rede_mais",
        "Valor Redemais - (Confirmado)": "valor_rede_mais", "(%) Redução": "reducao_formula",
        "Status": "status", "Cancelamento Motivo": "cancelamento_motivo",
        "Prestador - (Confirmado)": "prestador_confirmado",
        "Cidade Estado - (Confirmado)": "cidade_estado_confirmado",
        "Data - (Confirmada)": "data_confirmada",
        "Prestador - (PNE)": "prestador_pne", "Cidade Estado - (PNE)": "cidade_estado_pne",
        "Data Hora - (PNE)": "data_hora_pne",
        CABECALHO_PARTICULAR_PNE: "valor_particular_pne", CABECALHO_REDE_PNE: "valor_rede_mais_pne",
        "Data Adesão": "campo_vazio", "CPF Titular": "cpf_titular", "Sexo": "sexo",
        "Data Nascimento": "data_nascimento", "Cod Externo": "cod_externo",
        "Id Cliente Contrato": "id_cliente_contrato",
        "Id Contrato Plano": "id_contrato_plano", "Código Plano": "codigo_plano",
    },
    "CONTATOS_ATIVOS": {
        "Protocolo": "protocolo", "Protocolos": "protocolo",
        "Data": "data", "Data Criação": "data",
        "Canal de Contato": "canal", "Canal Contato": "canal", "Canal": "canal",
        "Contrato": "contrato", "Programa": "programa", "Plano": "programa",
        "Cliente": "cliente", "Cliente Contrato": "contrato",
        "Nome": "nome", "CPF": "cpf", "Cidade": "cidade", "UF": "uf",
        "Motivo do contato": "motivo", "Tipo Solicitação": "motivo",
        "Sub Motivo da Solicitação": "submotivo",
        "Sub-Motivo da Solicitação": "submotivo",
        "Comentários": "comentarios", "Comentário": "comentarios", "Observações": "comentarios",
    },
    "RECLAMACOES_BASE": {
        "Data do Atendimento": "data_atendimento", "Data da Reclamação": "data_reclamacao",
        "Data da reclamação": "data_reclamacao", "Data 1º Resposta": "data_resposta",
        "Data 1° resposta": "data_resposta", "Data 1ª resposta": "data_resposta",
        "1° resposta": "data_resposta", "1º resposta": "data_resposta",
        "Data Solução": "data_solucao", "Data de Solução": "data_solucao",
        "Finalização": "data_solucao", "Data Finalização": "data_solucao",
        "Canal de entrada": "canal_entrada", "Número do Atendimento": "numero_atendimento",
        "Protocolo": "numero_atendimento", "Usuário": "usuario", "Nome": "usuario",
        "CPF": "cpf", "Programa": "programa", "Plano": "programa",
        "Área Reclamada": "area_reclamada", "Área afetada": "area_reclamada",
        "Responsável pela Análise": "responsavel_analise",
        "Criado Por": "responsavel_analise", "Motivo": "motivo",
        "Tabulação - Reclamação": "motivo",
        "Resumo da Reclamação": "resumo", "Comentário": "resumo",
        "Análise e tratativas": "analise_tratativas", "Tratativa": "analise_tratativas",
        "Procedência": "procedencia", "Procedencia": "procedencia",
    },
    "NPS_BASE": {
        "Data Pesquisa": "data_pesquisa", "Data da Pesquisa": "data_pesquisa",
        "Data do Atendimento": "data_atendimento",
        "Cliente": "cliente", "Contrato": "contrato", "Programa": "contrato",
        "Plano": "plano", "Especialidade": "especialidade", "Modalidade": "modalidade",
        "Comparecimento": "comparecimento", "Compareceu ao Atendimento?": "comparecimento",
        "Nome": "nome", "CPF": "cpf", "NPS": "nps", "Nota NPS": "nps",
        "Comentário": "comentario", "Comentarios": "comentario",
        "Atendimento (1-5)": "csat_atendimento", "Satisfação Atendimento": "csat_atendimento",
        "Satisfação Atendimento (1-5)": "csat_atendimento",
        "Satisfação com Atendimento": "csat_atendimento",
        "Satisfação com Atendimento (1-5)": "csat_atendimento",
        "Credenciado (1-5)": "csat_credenciado", "Satisfação Credenciado": "csat_credenciado",
        "Satisfação Credenciado (1-5)": "csat_credenciado",
        "Satisfação com Rede Credenciada": "csat_credenciado",
        "Satisfação com a Rede Credenciada": "csat_credenciado",
        "Satisfação Telemedicina": "csat_telemedicina",
        "Satisfação Telemedicina (1-5)": "csat_telemedicina",
        "Satisfacao Telemedicina (1-5)": "csat_telemedicina",
        "Satisfação com Telemedicina": "csat_telemedicina",
        "Satisfação com Telemedicina (1-5)": "csat_telemedicina",
        "Comentários": "comentario", "Comentario": "comentario",
        "Solicitação": "solicitacao", "Número de pesquisas tentadas": "tentativas",
        "Procedência": "procedencia", "Avaliação e Tratativas": "avaliacao_tratativas",
        "Origem": "origem",
    },
    "REEMBOLSOS_PET": {
        "Data": "data", "Programa": "programa", "Nome": "nome", "CPF": "cpf",
        "Consulta": "consulta", "Consulta Especialista": "consulta especialista",
        "Procedimentos Ambulatoriais": "procedimentos ambulatoriais",
        "Exame": "exame", "Cirurgia": "cirurgia", "Internação": "internacao",
        "Internacao": "internacao",
    },
}

MAPA_CABECALHOS_GRAVACAO = {
    destino: {normalizar(cabecalho): campo for cabecalho, campo in mapa.items()}
    for destino, mapa in _MAPA_CABECALHOS_GRAVACAO.items()
}


def campo_gravacao(destino: str, cabecalho: str):
    """Resolve o cabeçalho real de destino para o campo lógico aprovado."""
    return MAPA_CABECALHOS_GRAVACAO.get(destino, {}).get(normalizar_cabecalho(cabecalho))


# ------------------------------------------------------ clientes e contratos
# Um relatório é gerado POR CLIENTE (todos os contratos do cliente juntos), exceto
# nos clientes listados em GRUPOS_POR_CLIENTE, cujos relatórios são separados por
# grupo de contratos (E+ Saúde e Cardif).
#
# Todos os nomes abaixo são comparados já normalizados (sem acento, minúsculas).

# Clientes que NÃO geram relatório próprio e por isso nunca aparecem na seleção.
# 'CASOS 99' reúne acionamentos de usuários ainda não cadastrados. No futuro, seus
# registros poderão ser incorporados ao cliente correspondente (ex.: ENEL X 99 ->
# ENEL X); por ora essa lógica não é necessária.
CLIENTES_SEM_RELATORIO = frozenset({"casos 99"})


@dataclass(frozen=True)
class GrupoContrato:
    """Conjunto de contratos que compõem UM relatório.

    contem: o nome do contrato contém o texto.  inicia: o nome começa com o texto.
    igual: o nome é exatamente o texto.  Basta uma das condições.
    """
    nome: str
    contem: tuple = ()
    inicia: tuple = ()
    igual: tuple = ()

    def __post_init__(self):
        for atributo in ("contem", "inicia", "igual"):
            valores = tuple(normalizar(v) for v in getattr(self, atributo))
            object.__setattr__(self, atributo, valores)

    def corresponde(self, contrato_normalizado: str) -> bool:
        c = contrato_normalizado
        return (any(p in c for p in self.contem)
                or any(c.startswith(p) for p in self.inicia)
                or c in self.igual)


# Contratos da E+ Saúde que NÃO pertencem a nenhum grupo (ex.: 'INSTITUCIONAL 77SEG',
# 'FORT SERV ...', 'E+SAUDE') ficam sem relatório e são ignorados.
GRUPOS_POR_CLIENTE = {
    "e+saude": (
        GrupoContrato("PLUGIN", contem=("plugin",)),
        GrupoContrato("77MED", inicia=("77med", "ubs digital sao caetano do sul")),
        GrupoContrato("BENEMED", inicia=("benemed",)),
        GrupoContrato("BOAVI", igual=("boavi",)),
    ),
    "cardif": (
        GrupoContrato("BRB", contem=("brb ap",), igual=("brb vida premiada plus",)),
        GrupoContrato("NEON", contem=("fatura protegida neon",),
                     igual=("neon vida",)),
        GrupoContrato("MAGALU", contem=("protecao bem estar", "protecao saude")),
    ),
}


def campos_da_aba(chave_aba: str) -> list:
    return OBRIGATORIOS[chave_aba] + OPCIONAIS[chave_aba]


def chave_aba_origem(titulo: str):
    """Devolve a chave normalizada se a aba é uma origem conhecida."""
    chave = normalizar(titulo)
    exibicao = ABAS_ORIGEM.get(chave)
    if exibicao is None:
        return None
    return next((k for k, v in ABAS_ORIGEM_ESPERADAS.items() if v == exibicao), None)
