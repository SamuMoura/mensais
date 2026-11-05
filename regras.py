"""Regras de negócio (puras: sem leitura/gravação de arquivos).

4.1  Comentários  -> Especialidade ou Submotivo Solicitação, conforme o motivo.
4.2  Telessaúde   -> 'Triagem' vai para Atendimentos; demais para Consultas Online.

Pendência: registro que não pode ser encaminhado com segurança. Ele NÃO é
gravado em nenhuma aba e aparece no resumo para revisão manual.
"""
from dataclasses import dataclass, field
from difflib import SequenceMatcher

from texto import limpar, normalizar

ATENDIMENTOS = "ATENDIMENTOS"
ONLINE = "ONLINE"
PENDENCIA = "PENDENCIA"

MOTIVOS_COM_ESPECIALIDADE = frozenset(normalizar(m) for m in (
    "CONSULTA", "EXAME", "ORÇAMENTO DE CONSULTA",
    "ORÇAMENTO DE EXAME", "CONSULTA TELESAÚDE",
))
MOTIVO_TELESSAUDE = normalizar("CONSULTA TELESAÚDE")
MOTIVO_CANCELAMENTO = normalizar("CANCELAMENTO")
MOTIVOS_NAO_AUTOMATICOS = frozenset({MOTIVO_CANCELAMENTO, normalizar("CHAT SEM INTERAÇÃO")})
PENDENCIA_CANCELAMENTO = ("Tipo Solicitação 'CANCELAMENTO': não é gravado automaticamente; "
                          "tratar manualmente.")

TRIAGEM = "triagem"
# Especialidades já presentes no relatório recebido (comparação normalizada).
# Uma especialidade realmente nova continua sendo enviada para Consultas Online,
# mas aparece como aviso para revisão.
ESPECIALIDADES_CONHECIDAS = frozenset({
    "triagem", "psicologia", "clinico geral", "cardiologia", "dermatologia",
    "endocrinologia", "gastroenterologia", "geriatria", "ginecologia",
    "ginecologia e obstetricia", "neurologia", "neuropediatria",
    "ortopedia e traumatologia", "pediatria", "psiquiatria", "urologia",
    "otorrinolaringologia", "personal fitness", "nutricionista",
    "oftalmologia", "reumatologia", "infectologia",
})
# Grafia parecida com 'Triagem', porém diferente, é tratada como pendência.
LIMITE_SIMILARIDADE_TRIAGEM = 0.8


@dataclass
class Decisao:
    destino: str
    comentario: object = None
    pendencia: str = ""
    avisos: list = field(default_factory=list)


def eh_cancelamento(registro: dict) -> bool:
    """Motivos que não devem ser gravados automaticamente."""
    return normalizar(registro.get("motivo")) in MOTIVOS_NAO_AUTOMATICOS


def calcular_comentario(registro: dict):
    motivo = normalizar(registro.get("motivo"))
    if motivo in MOTIVOS_COM_ESPECIALIDADE:
        return limpar(registro.get("especialidade"))
    return limpar(registro.get("submotivo"))


def classificar(registro: dict, permitir_cancelamento: bool = False) -> Decisao:
    motivo = normalizar(registro.get("motivo"))
    if not motivo:
        return Decisao(PENDENCIA, pendencia="Motivo do contato (Tipo Solicitação) vazio.")

    if eh_cancelamento(registro) and not (
            permitir_cancelamento and motivo == MOTIVO_CANCELAMENTO):
        return Decisao(PENDENCIA, pendencia=PENDENCIA_CANCELAMENTO)

    # Motivo com cara de telessaúde, mas grafia divergente da esperada.
    if "teles" in motivo.replace(" ", "") and motivo != MOTIVO_TELESSAUDE:
        return Decisao(
            PENDENCIA,
            pendencia=f"Motivo '{registro.get('motivo')}' parece ser telessaúde, mas a grafia "
                      "difere de 'CONSULTA TELESAÚDE'.")

    comentario = calcular_comentario(registro)
    avisos = []

    if motivo == MOTIVO_TELESSAUDE:
        especialidade = normalizar(registro.get("especialidade"))
        if not especialidade:
            return Decisao(PENDENCIA, pendencia="Consulta telessaúde sem Especialidade.")
        if especialidade == TRIAGEM:
            return Decisao(ATENDIMENTOS, comentario, avisos=avisos)
        if SequenceMatcher(None, especialidade, TRIAGEM).ratio() >= LIMITE_SIMILARIDADE_TRIAGEM:
            return Decisao(
                PENDENCIA,
                pendencia=f"Especialidade '{registro.get('especialidade')}' parece uma "
                          "grafia incorreta de 'Triagem'.")
        if especialidade not in ESPECIALIDADES_CONHECIDAS:
            avisos.append(f"Especialidade '{registro.get('especialidade')}' não está na "
                          "lista conhecida; enviada para Consultas Online.")
        return Decisao(ONLINE, comentario, avisos=avisos)

    if motivo in MOTIVOS_COM_ESPECIALIDADE and comentario is None:
        avisos.append("Especialidade vazia; Comentários ficará em branco.")
    return Decisao(ATENDIMENTOS, comentario, avisos=avisos)
