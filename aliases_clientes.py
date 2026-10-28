"""Aliases explícitos de Cliente para cruzamento da base NPS com ACIONAMENTOS.

Este cadastro é deliberadamente independente do filtro principal: os nomes
jurídicos da fonte NPS só são resolvidos quando há equivalência aprovada. Não
há aproximação textual, e entidades documentadas como distintas permanecem
separadas.
"""
from __future__ import annotations

from texto import normalizar


# Chave lógica do cliente no aplicativo -> nomes aprovados observados no NPS.
# Os valores Contrato/Plano não são aliases de Cliente e não entram aqui.
ALIASES_CLIENTES = {
    "e+saude": (
        "E MAIS SAUDE SOLUÇÕES LTDA", "E+ Saúde",
    ),
    "santander": (
        "SANTANDER CORRETORA DE SEGUROS, INVESTIMENTOS E SERVICOS S.A.",
    ),
    "plugin": (
        "PLUGIN SAUDE, BENEFICIOS E SERVICOS LTDA",
    ),
    "cardif": (
        "CARDIF DO BRASIL VIDA E PREVIDENCIA S.A", "CARDIF",
    ),
    "life card": (
        "LIFE CARD ASSIST ADMINISTRADORA DE CARTOES LTDA",
        "LIFE CARD ASSIST",
    ),
    "doutor infinitto": ("INFINITTO INTERMEDIAÇÃO LTDA.", "DOUTOR INFINITO"),
    "medicfacil": ("CADRE ASSESSORIA LTDA", "MEDICFÁCIL"),
    "b2c rede mais saude": ("B2C - REDE MAIS SAÚDE",),
    "simplus": ("SIMPLUS SAÚDE",),
    "hebrom": ("HEBROM ADMINISTRADORA DE BENEFÍCIOS LTDA",),
    "viva voce": ("VIVA VOCÊ SOLUÇÕES CORPORATIVAS LTDA",),
    "elo": ("ELO SERVIÇOS SA",),
    "samed": ("REDE SAMED SAÚDE LTDA",),
    "tus": ("TUS UNIVERSAL LTDA",),
    "sabemi": ("SABEMI SEGURADORA S.A",),
    "meu cash card": (
        "MEUCASHCARD SERVICOS TECNOLOGICOS E FINANCEIROS LTDA.",
    ),
    "dm": ("DM INSTITUIÇÃO DE PAGAMENTO S.A",),
    "calcard": ("CALCARD ADMINISTRADORA DE CARTOES LTDA",),
    "marisa": ("MARISA LOJAS S.A.", "MARISA CUIDA"),
    "mok do brasil": ("MOK DO BRASIL LTDA", "MOK"),
    "ta na mao": ("TA NA MÃO CORRETORA DE SEGUROS DE VIDA LTDA",),
    "br negocios": ("BR NEGÓCIOS E PARTICIPAÇÕES LTDA",),
    "afinz": ("AFINZ",),
    "kim saude": ("KIM+ TECNOLOGIA EM MOBILIDADE LTDA",),
    "supermercado lopes": ("SUPERMERCADOS IRMÃOS LOPES S/A",),
    "hub insurance": ("HUB INSURANCE SERVIÇOS LTDA",),
    "enel x": ("ENEL X BRASIL S. A.",),
    "cbt mais": ("CLUBE DE BENEFICIOS DO TRABALHADOR – CBT MAIS",),
    "tokio marine": ("TOKIO MARINE SEGURADORA S/A",),
    "sns card": ("SNS CARD SISTEMA NACIONAL DE SAUDE EIRELI",),
    "prevident": ("PREVIDENT ASSISTENCIA ODONTOLOGICA LTDA",),
    "club mais": ("CLUB MAIS ADMINISTRADORA DE CARTÕES LTDA",),
    "allg": ("ALLG SAUDE MAIS PERTO ADMINISTRACAO DE BENEFICIOS LTDA",),
    "vigicred": ("VIGICRED SERVICOS FINANCEIROS LTDA",),
    "facile": ("FACILE ADMINISTRADORA DE CARTÕES LTDA",),
    "descontomed": ("DESCONTOMED SERVICOS INTEGRADOS LTDA",),
    "alvo mais saude": ("ALVO SERVICOS FINANCEIROS S. A",),
    "amareli": ("AMARELI REPRESENTACOES LTDA",),
    "coiban": ("COIBAN SOLUÇÕES EM NEGÓCIOS FINANCEIROS LTDA",),
    "torra": ("TORRA TORRA ADMINISTRADORA DE CARTÕES DE CRÉDITO LTDA",),
    "vc pode": ("VC PODE SAÚDE", "VC PODE"),
}

ALIAS_PARA_CLIENTE = {
    normalizar(alias): chave
    for chave, aliases in ALIASES_CLIENTES.items()
    for alias in (chave, *aliases)
}

# Não há aliases pendentes liberados para atribuição automática. Casos futuros
# podem ser registrados aqui e devem gerar pendência, nunca aproximação.
ALIASES_NPS_PENDENTES = frozenset()


def cliente_canonico(valor):
    """Retorna a chave lógica de um alias aprovado; sem correspondência, None."""
    chave = normalizar(valor)
    if not chave or chave in ALIASES_NPS_PENDENTES:
        return None
    return ALIAS_PARA_CLIENTE.get(chave)


def alias_reconhecido(valor):
    return cliente_canonico(valor) is not None


__all__ = ["ALIASES_CLIENTES", "ALIASES_NPS_PENDENTES", "cliente_canonico", "alias_reconhecido"]
