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

COLUNAS_ATENDIMENTOS = [
    "Data", "Canal de Contato", "Programa", "Nome", "CPF",
    "Tipo Usuário", "Cidade", "UF", "Motivo do contato", "Comentários",
]
COLUNAS_ONLINE = [
    "Data da consulta", "Especialidade", "Nome", "CPF",
    "Benemed", "Programa", "Observação",
]

DESTINOS = {
    "ATENDIMENTOS": (ABA_ATENDIMENTOS, COLUNAS_ATENDIMENTOS),
    "ONLINE": (ABA_ONLINE, COLUNAS_ONLINE),
}

# ------------------------------------------------------------------ origem
# Abas de origem lidas (nome normalizado -> nome de exibição).
# 'CONTATO ATIVO E COBRANÇA' fica de fora por ora (sem dados de referência).
ABAS_ORIGEM = {
    ("acionamentos", "acionamento", "ACIONAMENTO"): "ACIONAMENTOS",
    ("agendamentos", "agendamento", "AGENDAMENTO"): "AGENDAMENTOS",
    ("telessaude", "telesaude", "TELESAUDE"): "TELESSAÚDE",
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
}

_BASE = ["data", "canal", "programa", "nome", "cpf", "tipo_usuario",
         "cidade", "uf", "motivo", "especialidade"]

OBRIGATORIOS = {
    "acionamentos": _BASE + ["submotivo"],
    "agendamentos": _BASE + ["submotivo"],
    # Em TELESSAÚDE não existe 'Submotivo Solicitação'; 'status' vira Observação.
    "telessaude": _BASE + ["status"],
}
OPCIONAIS = {
    "acionamentos": [],
    "agendamentos": [],
    "telessaude": ["submotivo"],
}

# --------------------------------------------------------- mapeamento direto
# (coluna de destino, campo lógico de origem).
# 'Comentários' não aparece aqui: é calculado em regras.py.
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


def campos_da_aba(chave_aba: str) -> list:
    return OBRIGATORIOS[chave_aba] + OPCIONAIS[chave_aba]


def chave_aba_origem(titulo: str):
    """Devolve a chave normalizada se a aba é uma origem conhecida."""
    chave = normalizar(titulo)
    return chave if chave in ABAS_ORIGEM else None
