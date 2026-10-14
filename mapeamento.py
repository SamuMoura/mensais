"""Correspondência entre colunas de origem (ACIONAMENTOS) e destino (Relatório).

Tudo que depende de nomes de abas e colunas fica aqui, para que uma mudança
na planilha exija alterar apenas este arquivo.

Os cabeçalhos são comparados após normalização (sem acento, sem diferença de
maiúsculas/minúsculas, sem espaços sobrando), pois variam entre as abas de
origem (ex.: 'Canal Contato' x 'CANAL CONTATO', 'Uf' x 'UF').
"""
from texto import normalizar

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

# ------------------------------------------------------------------ origem
# Aliases de abas de origem (nome normalizado -> nome de exibição).
ABAS_ORIGEM = {
    "acionamentos": "ACIONAMENTOS", "acionamento": "ACIONAMENTOS",
    "agendamentos": "AGENDAMENTOS", "agendamento": "AGENDAMENTOS",
    "telessaude": "TELESSAÚDE", "telesaude": "TELESSAÚDE",
    "contato ativo e cobranca": "CONTATO ATIVO E COBRANÇA",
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

# Campo lógico -> cabeçalhos aceitos na origem (normalizados), por prioridade.
CAMPOS_ORIGEM = {
    "data": ["data criacao", "data"],
    "canal": ["canal contato"],
    "programa": ["plano"],
    "nome": ["nome"],
    "cpf": ["cpf"],
    "tipo_usuario": ["tipo usuario"],
    "cidade": ["cidade"],
    "uf": ["uf"],
    "motivo": ["tipo solicitacao"],
    "submotivo": ["submotivo solicitacao"],
    "especialidade": ["especialidade"],
    "status": ["status"],
    "data_resposta": ["data envio ao cliente"],
    "tempo_resposta": ["sla retorno"],
    "valor_particular": ["valor particular"],
    "valor_rede_mais": ["valor rede mais"],
    "protocolo": ["protocolo"],
    "comentarios": ["comentario", "comentarios"],
}

_BASE = ["data", "canal", "programa", "nome", "cpf", "tipo_usuario",
         "cidade", "uf", "motivo", "especialidade"]

OBRIGATORIOS = {
    "acionamentos": _BASE + ["submotivo"],
    "agendamentos": _BASE + ["submotivo", "data_resposta", "tempo_resposta",
                              "valor_particular", "valor_rede_mais"],
    # Em TELESSAÚDE não existe 'Submotivo Solicitação'; 'status' vira Observação.
    "telessaude": _BASE + ["status"],
    "contato ativo e cobranca": ["data", "protocolo", "canal", "programa", "nome", "cpf",
                                 "cidade", "uf", "motivo", "comentarios"],
}
OPCIONAIS = {
    "acionamentos": [],
    "agendamentos": [],
    "telessaude": ["submotivo"],
    "contato ativo e cobranca": [],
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


def campos_da_aba(chave_aba: str) -> list:
    return OBRIGATORIOS[chave_aba] + OPCIONAIS[chave_aba]


def chave_aba_origem(titulo: str):
    """Devolve a chave normalizada se a aba é uma origem conhecida."""
    chave = normalizar(titulo)
    exibicao = ABAS_ORIGEM.get(chave)
    if exibicao is None:
        return None
    return next((k for k, v in ABAS_ORIGEM_ESPERADAS.items() if v == exibicao), None)
