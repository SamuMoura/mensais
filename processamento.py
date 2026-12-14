"""Leitura dos registros, aplicação das regras e simulação (sem gravar nada)."""
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from typing import NamedTuple

import filtro
import mapeamento as m
import regras
from leitura import ler_registros
from texto import compactar, limpar, normalizar, vazio
from validacao import ErroValidacao, entradas_inalteradas, validar


_MOTIVOS_FREQUENCIA_CONHECIDOS = frozenset({
    "cancelamento", "duvidas e informacoes", "desconto em medicamento",
    "descontos em medicamentos", "informacao sobre agendamento", "check up",
    "reclamacao", "reset de senha", "reset de senha app/portal",
    "validacao de cadastro", "inclusao de dependentes", "inclusao de dependente",
    "movimentacao cadastral", "subsidio em medicamentos", "chat bot",
    "solicitacao em atraso", "elogio", "consulta anual medicfacil", "checkup",
    "check-up", "assistencia pet", "estorno", "orcamento de consulta",
    "orcamento de exame", "orcamentos", "orcamento de consulta/exame",
    "orcamento de consulta/examaes", "orcamento consulta e exame",
    "orientacao de triagem", "triagem", "orientacao saude",
    "campanha mensal",
})


def _motivo_frequencia_conhecido(motivo):
    return normalizar(motivo) in _MOTIVOS_FREQUENCIA_CONHECIDOS


class LinhaSaida(NamedTuple):
    aba_origem: str
    linha_origem: int
    valores: list          # na ordem das colunas de destino
    cliente_chave: str = ""   # cliente/contrato de origem (normalizados), usados na
    contrato_chave: str = ""  # trava final que impede mistura de clientes
    campos: dict = None       # campos lógicos de origem para os layouts específicos


class Ocorrencia(NamedTuple):
    aba_origem: str
    linha_origem: int
    mensagem: str


@dataclass
class Resultado:
    atendimentos: list = field(default_factory=list)   # LinhaSaida
    online: list = field(default_factory=list)         # LinhaSaida
    agendamentos: list = field(default_factory=list)   # LinhaSaida
    contatos_ativos: list = field(default_factory=list) # LinhaSaida
    ignorados_contato_ativo: int = 0
    contatos_ativos_sem_destino: int = 0
    selecao: object = None                              # filtro.Selecao usada na simulação
    fora_do_filtro_por_aba: dict = field(default_factory=dict)  # registros de outros clientes/contratos
    contratos_fora_do_grupo: dict = field(default_factory=dict)  # contrato de cliente agrupado -> contagem
    alertas: list = field(default_factory=list)         # textos que exigem atenção antes de gravar
    pendencias: list = field(default_factory=list)     # Ocorrencia
    avisos: list = field(default_factory=list)         # Ocorrencia (do arquivo/registros)
    gravacao_suportada: bool = True                    # formato/layout aceito pelo gravador atual
    lidos_por_aba: dict = field(default_factory=dict)  # título da aba -> nº de registros
    linha_livre: dict = field(default_factory=dict)    # chave do destino -> linha
    validacao: object = None                           # snapshot reutilizável para gravação
    frequencia: dict = field(default_factory=dict)     # resumo preenchido durante a gravação

    @property
    def total_lidos(self):
        """Registros do cliente/grupo selecionado (os únicos que são processados)."""
        return sum(self.lidos_por_aba.values())

    @property
    def total_fora_do_filtro(self):
        return sum(self.fora_do_filtro_por_aba.values())


# ------------------------------------------------------- conversão de valores
def converter_cpf(valor):
    """CPF deve ser gravado como NÚMERO. Devolve (valor, aviso|None).

    Se não for possível (ex.: CPF mascarado com 'x'), mantém o original e avisa.
    """
    if vazio(valor):
        return None, None
    if isinstance(valor, bool):
        return valor, "CPF em formato inesperado."
    if isinstance(valor, (int, float)):
        numero = int(valor)
        return (numero, None) if len(str(numero)) <= 11 else (valor, "CPF com mais de 11 dígitos.")
    texto = str(valor).strip()
    if re.search(r"[^\d.\-/\s]", texto):
        return texto, f"CPF '{texto}' não é numérico; mantido como texto."
    digitos = re.sub(r"\D", "", texto)
    if not digitos or len(digitos) > 11:
        return texto, f"CPF '{texto}' inválido; mantido como texto."
    return int(digitos), None


_FORMATOS_DATA = ("%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d")


def converter_data(valor):
    """Data deve ser gravada como DATA. Devolve (valor, aviso|None)."""
    if vazio(valor):
        return None, None
    if isinstance(valor, (datetime, date)):
        return valor, None
    if isinstance(valor, str):
        texto = valor.strip()
        for formato in _FORMATOS_DATA:
            try:
                return datetime.strptime(texto, formato), None
            except ValueError:
                continue
    return valor, f"Data '{valor}' não reconhecida; mantida como veio."


def converter_dias_uteis(valor):
    """Extrai o número de dias do campo textual do ACIONAMENTOS."""
    if vazio(valor):
        return None, None
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        return int(valor), None
    texto = str(valor).strip()
    encontrado = re.search(r"\d+", texto)
    if encontrado:
        return int(encontrado.group()), None
    return valor, f"Prazo de resposta '{texto}' não reconhecido; mantido como veio."


def _valores_para_modelo(registro, destino):
    """Aplica o valor PNE nas colunas normais quando o modelo não tem a coluna PNE."""
    campos_modelo = {m.campo_gravacao("AGENDAMENTO", nome)
                     for nome in (destino.colunas if destino else ())}
    ajustado = dict(registro)
    for normal, pne in m.PARES_VALOR_PNE.items():
        if pne not in campos_modelo:
            ajustado[normal] = m.valor_com_pne(registro.get(normal), registro.get(pne))
    return ajustado


def _montar_linha(mapa, registro, comentario, destino_cols, aba, num, avisos):
    valores = []
    campos_por_coluna = dict(mapa)
    for coluna in destino_cols:
        if coluna == "Comentários" and coluna not in campos_por_coluna:
            valores.append(comentario)
            continue
        campo = campos_por_coluna[coluna]
        valor = registro.get(campo)
        if coluna == "CPF":
            valor, aviso = converter_cpf(valor)
        elif coluna in ("Data", "Data da consulta", "Data de Resposta"):
            valor, aviso = converter_data(valor)
        elif coluna == "Tempo de Resposta (Dias Úteis)":
            valor, aviso = converter_dias_uteis(valor)
        elif coluna == "(%) Redução":
            particular = registro.get("valor_particular")
            rede = registro.get("valor_rede_mais")
            if isinstance(particular, (int, float)) and isinstance(rede, (int, float)) and particular:
                valor, aviso = (particular - rede) / particular, None
            else:
                valor, aviso = None, None
        else:
            valor, aviso = limpar(valor), None
        if aviso:
            avisos.append(Ocorrencia(aba, num, aviso))
        valores.append(valor)
    campos_gravacao = dict(registro)
    campos_gravacao["comentario_calculado"] = comentario
    return LinhaSaida(aba, num, valores, normalizar(registro.get("cliente")),
                      normalizar(registro.get("contrato")), campos_gravacao)


# -------------------------------------------------------------------- simulação
def _conferir_programas(res, validacao, programas):
    """Detecta relatório possivelmente trocado: os 'Programa' (= Plano) do cliente
    selecionado não existem em nenhuma aba do relatório que já tem histórico."""
    existentes = frozenset().union(*(d.programas for d in validacao.destinos.values()))
    if not existentes or not programas:
        return
    em_comum = existentes & set(programas)
    nome = res.selecao.descricao
    if not em_comum:
        res.alertas.append(
            f"Nenhum dos {len(programas)} Programa(s) de '{nome}' existe no relatório informado. "
            "Confira se este relatório realmente pertence a esse cliente.")
        return
    novos = sorted(rotulo for chave, rotulo in programas.items() if chave not in existentes)
    if novos:
        exemplo = ", ".join(novos[:5]) + ("…" if len(novos) > 5 else "")
        res.avisos.append(Ocorrencia(
            "(conferência)", 0,
            f"{len(novos)} Programa(s) ainda não existem no relatório: {exemplo}."))


def simular(caminho_relatorio, caminho_origem, caminho_saida=None, selecao=None,
            validacao_previa=None) -> Resultado:
    """Valida, lê, filtra pelo cliente selecionado e classifica.

    NÃO grava nem altera nenhum arquivo. 'selecao' (filtro.Selecao) é obrigatória:
    só registros do cliente/grupo de contratos escolhido são processados.
    """
    erros_selecao = filtro.validar_selecao(selecao)
    if erros_selecao:
        raise ErroValidacao(erros_selecao)

    if validacao_previa is None:
        validacao = validar(caminho_relatorio, caminho_origem, caminho_saida, somente_leitura=True)
    else:
        if not entradas_inalteradas(
                validacao_previa, caminho_relatorio, caminho_origem, completa=False):
            raise ErroValidacao([
                "Os arquivos de entrada mudaram desde a validação. Valide-os novamente antes de simular."
            ])
        validacao = validacao_previa
    validacao.levantar_se_erro()

    res = Resultado(selecao=selecao, validacao=validacao)
    res.gravacao_suportada = validacao.gravacao_suportada
    res.linha_livre = {k: d.primeira_linha_livre for k, d in validacao.destinos.items()}
    res.avisos.extend(Ocorrencia("(arquivos)", 0, a) for a in validacao.avisos)

    programas = {}   # Programa normalizado -> rótulo (apenas do cliente selecionado)
    for aba, num, reg in ler_registros(caminho_origem, validacao.origens):
        if not filtro.pertence(selecao, reg):
            res.fora_do_filtro_por_aba[aba] = res.fora_do_filtro_por_aba.get(aba, 0) + 1
            if (reg.get("cliente") and normalizar(reg.get("cliente")) == selecao.cliente
                    and selecao.grupo
                    and filtro.grupo_do_contrato(
                        selecao.cliente, normalizar(reg.get("contrato"))) != selecao.grupo):
                rotulo_contrato = compactar(reg.get("contrato")) or "(sem contrato)"
                res.contratos_fora_do_grupo[rotulo_contrato] = (
                    res.contratos_fora_do_grupo.get(rotulo_contrato, 0) + 1)
            continue

        res.lidos_por_aba[aba] = res.lidos_por_aba.get(aba, 0) + 1
        programa = normalizar(reg.get("programa"))
        if programa:
            programas.setdefault(programa, compactar(reg.get("programa")))

        permitir_cancelamento = (
            selecao.cliente == normalizar("FortBrasil")
            and normalizar(reg.get("motivo")) == regras.MOTIVO_CANCELAMENTO
        )
        if regras.eh_cancelamento(reg) and not permitir_cancelamento:
            res.pendencias.append(Ocorrencia(aba, num, regras.PENDENCIA_CANCELAMENTO))
            continue

        if m.chave_aba_origem(aba) == "contato ativo e cobranca":
            if normalizar(reg.get("motivo")) != "contato ativo":
                res.ignorados_contato_ativo += 1
                continue
            if "CONTATOS_ATIVOS" not in validacao.destinos:
                res.contatos_ativos_sem_destino += 1
                continue
            res.contatos_ativos.append(_montar_linha(
                m.MAPA_CONTATOS_ATIVOS, reg, None,
                m.COLUNAS_CONTATOS_ATIVOS, aba, num, res.avisos))
            continue

        decisao = regras.classificar(reg, permitir_cancelamento=permitir_cancelamento)
        for aviso in decisao.avisos:
            res.avisos.append(Ocorrencia(aba, num, aviso))

        if (m.chave_aba_origem(aba) == "acionamentos"
                and normalizar(reg.get("motivo")) not in regras.MOTIVOS_COM_ESPECIALIDADE
                and not _motivo_frequencia_conhecido(reg.get("motivo"))):
            res.pendencias.append(Ocorrencia(
                aba, num,
                f"Motivo '{reg.get('motivo')}' não está entre as categorias da frequência; "
                "o registro será contabilizado em 'Dúvidas e Informações'."
            ))

        if decisao.destino == regras.PENDENCIA:
            res.pendencias.append(Ocorrencia(aba, num, decisao.pendencia))
        else:
            if m.chave_aba_origem(aba) == "agendamentos":
                res.agendamentos.append(_montar_linha(
                    m.MAPA_AGENDAMENTO,
                    _valores_para_modelo(reg, validacao.destinos.get("AGENDAMENTO")), None,
                    m.COLUNAS_AGENDAMENTO, aba, num, res.avisos))
            if decisao.destino == regras.ATENDIMENTOS:
                res.atendimentos.append(_montar_linha(
                    m.MAPA_ATENDIMENTOS, reg, decisao.comentario,
                    m.COLUNAS_ATENDIMENTOS, aba, num, res.avisos))
            else:
                res.online.append(_montar_linha(
                    m.MAPA_ONLINE, reg, None, m.COLUNAS_ONLINE, aba, num, res.avisos))

    if res.total_lidos == 0:
        raise ErroValidacao([f"Nenhum registro de '{selecao.descricao}' foi encontrado no "
                             "arquivo ACIONAMENTOS (confira o nome do cliente/grupo)."])

    if res.online and "ONLINE" not in validacao.destinos:
        raise ErroValidacao([
            f"O relatório não possui aba de Consultas Online, mas há {len(res.online)} "
            f"registro(s) Online para '{selecao.descricao}'. Nenhum arquivo foi alterado."
        ])

    filtro.verificar_resultado(res, selecao)
    _conferir_programas(res, validacao, programas)
    if not entradas_inalteradas(
            validacao, caminho_relatorio, caminho_origem, completa=False):
        raise ErroValidacao([
            "Um arquivo de entrada foi alterado durante a simulação. Repita a validação e a simulação."
        ])
    return res


def formatar_resumo(res: Resultado) -> str:
    """Texto do resumo da execução (usado pela interface e pela linha de comando)."""
    linhas = ["RESUMO DA SIMULAÇÃO (nenhum arquivo foi alterado)", ""]
    if res.selecao is not None:
        linhas += [f"Relatório de: {res.selecao.descricao}", ""]
    for alerta in res.alertas:
        linhas += [f"*** ATENÇÃO: {alerta}", ""]

    linhas.append(f"Registros do cliente selecionado: {res.total_lidos}")
    for aba, n in res.lidos_por_aba.items():
        linhas.append(f"  - {aba}: {n}")
    if res.total_fora_do_filtro:
        linhas.append(f"Registros de outros clientes/contratos (ignorados): {res.total_fora_do_filtro}")
    if res.contratos_fora_do_grupo:
        total_sem_grupo = sum(res.contratos_fora_do_grupo.values())
        linhas.append(f"Registros do cliente fora do grupo selecionado (não processados): {total_sem_grupo}")
        linhas.extend(f"  - {contrato}: {quantidade}"
                      for contrato, quantidade in sorted(res.contratos_fora_do_grupo.items()))
    linhas += ["", "Destino dos registros:"]
    linhas.append(f"  - {m.ABA_ATENDIMENTOS}: {len(res.atendimentos)} "
                  f"(entrariam a partir da linha {res.linha_livre.get('ATENDIMENTOS', '?')})")
    if "ONLINE" in res.linha_livre:
        linhas.append(f"  - {m.ABA_ONLINE}: {len(res.online)} "
                      f"(entrariam a partir da linha {res.linha_livre['ONLINE']})")
    else:
        linhas.append(f"  - {m.ABA_ONLINE}: destino ausente; registros encontrados: {len(res.online)}.")
    linhas.append(f"  - {m.ABA_AGENDAMENTO}: {len(res.agendamentos)} "
                  f"(entrariam a partir da linha {res.linha_livre.get('AGENDAMENTO', '?')})")
    if res.agendamentos:
        linhas.append("  - Observação: registros da origem AGENDAMENTOS também são incluídos em "
                      f"'{m.ABA_ATENDIMENTOS}'.")
    if "CONTATOS_ATIVOS" in res.linha_livre:
        linhas.append(f"  - {m.ABA_CONTATOS_ATIVOS}: {len(res.contatos_ativos)} "
                      f"(entrariam a partir da linha {res.linha_livre['CONTATOS_ATIVOS']})")
    else:
        linhas.append(f"  - {m.ABA_CONTATOS_ATIVOS}: destino ausente; "
                      f"registros elegíveis não gravados: {res.contatos_ativos_sem_destino}.")
    if not res.gravacao_suportada:
        linhas.append("  - Gravação indisponível: o formato ou layout do relatório não atende ao contrato "
                      "de gravação. Revise os avisos acima e valide novamente os arquivos.")
    if res.ignorados_contato_ativo:
        linhas.append("  - Contatos ativos ignorados por Tipo Solicitação diferente de "
                      f"'CONTATO ATIVO': {res.ignorados_contato_ativo}.")
    if res.frequencia:
        abas = ", ".join(res.frequencia.get("abas", ())) or "nenhuma aba compatível encontrada"
        meses = ", ".join(str(mes) for mes in res.frequencia.get("meses", ())) or "nenhum"
        linhas.append(f"  - Frequência: ano {res.frequencia.get('ano', '?')}, "
                      f"mês(es) {meses}; abas atualizadas: {abas}.")
    linhas.append(f"  - Pendências (não gravadas): {len(res.pendencias)}")

    if res.pendencias:
        linhas += ["", "PENDÊNCIAS — exigem revisão manual:"]
        linhas += [f"  - {o.aba_origem}, linha {o.linha_origem}: {o.mensagem}" for o in res.pendencias]
    if res.avisos:
        linhas += ["", "AVISOS:"]
        for o in res.avisos:
            local = o.aba_origem if o.linha_origem == 0 else f"{o.aba_origem}, linha {o.linha_origem}"
            linhas.append(f"  - {local}: {o.mensagem}")
    return "\n".join(linhas)


__all__ = ["simular", "formatar_resumo", "Resultado", "ErroValidacao",
           "converter_cpf", "converter_data"]
