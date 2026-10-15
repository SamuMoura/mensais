"""Seleção de cliente (e grupo de contratos) para impedir que clientes se misturem.

Regra de negócio:
  * Um relatório é de UM cliente (todos os contratos dele reunidos).
  * Exceção: nos clientes de mapeamento.GRUPOS_POR_CLIENTE (E+ Saúde) o relatório
    é por GRUPO de contratos (PLUGIN, 77MED, BENEMED, BOAVI).
  * Clientes de mapeamento.CLIENTES_SEM_RELATORIO (CASOS 99) não geram relatório.

A comparação usa sempre o texto NORMALIZADO (sem acento/caixa/espaços/tabulações),
nunca o texto de exibição.
"""
import re
from dataclasses import dataclass, field

import mapeamento as m
from leitura import ler_registros
from texto import compactar, normalizar
from validacao import ErroValidacao, Validacao, validar_origem


# --------------------------------------------------------------------- seleção
@dataclass(frozen=True)
class Selecao:
    cliente: str               # chave normalizada (usada na comparação)
    rotulo_cliente: str = ""   # como exibir
    grupo: str = ""            # nome canônico do grupo ('' = todos os contratos)

    @property
    def descricao(self) -> str:
        base = self.rotulo_cliente or self.cliente
        return f"{base} › {self.grupo}" if self.grupo else base

    @property
    def sugestao_nome_arquivo(self) -> str:
        texto = self.descricao.replace("›", "-")
        return re.sub(r'[<>:"/\\|?*]', "", texto).strip()


def grupos_do_cliente(cliente_normalizado: str) -> tuple:
    return m.GRUPOS_POR_CLIENTE.get(cliente_normalizado, ())


def exige_grupo(cliente_normalizado: str) -> bool:
    return bool(grupos_do_cliente(cliente_normalizado))


def grupo_do_contrato(cliente_normalizado: str, contrato_normalizado: str) -> str:
    """Nome do grupo do contrato ('' se o contrato não pertence a nenhum grupo)."""
    for grupo in grupos_do_cliente(cliente_normalizado):
        if grupo.corresponde(contrato_normalizado):
            return grupo.nome
    return ""


def criar_selecao(cliente: str, grupo: str = "") -> Selecao:
    """Monta a seleção a partir de textos digitados (ex.: linha de comando)."""
    chave = normalizar(cliente)
    canonico = next((g.nome for g in grupos_do_cliente(chave)
                     if normalizar(g.nome) == normalizar(grupo)), (grupo or "").strip())
    return Selecao(chave, compactar(cliente), canonico)


def validar_selecao(selecao) -> list:
    """Devolve a lista de erros (vazia se a seleção é utilizável)."""
    if selecao is None or not selecao.cliente:
        return ["Selecione o cliente do relatório."]
    nome = selecao.rotulo_cliente or selecao.cliente
    if selecao.cliente in m.CLIENTES_SEM_RELATORIO:
        return [f"O cliente '{nome}' não possui relatório próprio."]
    grupos = [g.nome for g in grupos_do_cliente(selecao.cliente)]
    if grupos:
        if not selecao.grupo:
            return [f"O cliente '{nome}' tem relatórios separados por contrato: selecione "
                    f"o grupo de contratos ({', '.join(grupos)})."]
        if selecao.grupo not in grupos:
            return [f"Grupo de contratos '{selecao.grupo}' não existe para '{nome}' "
                    f"(opções: {', '.join(grupos)})."]
    elif selecao.grupo:
        return [f"O cliente '{nome}' não utiliza grupos de contratos."]
    return []


def pertence_chaves(selecao: Selecao, cliente_normalizado: str, contrato_normalizado: str) -> bool:
    if cliente_normalizado != selecao.cliente:
        return False
    if selecao.grupo:
        return grupo_do_contrato(cliente_normalizado, contrato_normalizado) == selecao.grupo
    return True


def pertence(selecao: Selecao, registro: dict) -> bool:
    """O registro de origem pertence ao relatório selecionado?"""
    return pertence_chaves(selecao, normalizar(registro.get("cliente")),
                           normalizar(registro.get("contrato")))


def verificar_resultado(resultado, selecao: Selecao):
    """Trava final: nenhuma linha destinada ao relatório pode ser de outro cliente.

    É uma segunda verificação, independente do filtro aplicado na leitura.
    """
    for lista in (resultado.atendimentos, resultado.online,
                  resultado.agendamentos, resultado.contatos_ativos):
        for linha in lista:
            if not pertence_chaves(selecao, linha.cliente_chave, linha.contrato_chave):
                raise RuntimeError(
                    "Falha de segurança: registro de outro cliente/contrato detectado "
                    f"({linha.aba_origem}, linha {linha.linha_origem}). Nada foi gravado.")


# -------------------------------------------------------------------- catálogo
@dataclass
class InfoCliente:
    chave: str
    rotulo: str
    por_aba: dict = field(default_factory=dict)     # título da aba -> nº de registros
    contratos: dict = field(default_factory=dict)   # contrato normalizado -> [rótulo, nº]
    grupos: dict = field(default_factory=dict)      # nome do grupo -> nº de registros
    sem_grupo: int = 0                              # registros de contratos sem relatório

    @property
    def total(self) -> int:
        return sum(self.por_aba.values())

    @property
    def exige_grupo(self) -> bool:
        return exige_grupo(self.chave)

    @property
    def total_selecionavel(self) -> int:
        """Registros que entrariam em algum relatório deste cliente."""
        return self.total - self.sem_grupo


@dataclass
class Catalogo:
    clientes: dict = field(default_factory=dict)        # chave -> InfoCliente
    sem_relatorio: dict = field(default_factory=dict)   # rótulo -> nº (ex.: CASOS 99)
    sem_cliente: int = 0                                # linhas sem Cliente preenchido
    total_registros: int = 0

    def ordenados(self) -> list:
        return sorted(self.clientes.values(), key=lambda c: c.rotulo.casefold())


def catalogar(caminho_origem) -> Catalogo:
    """Varre as abas de origem e conta registros por cliente/contrato (só leitura)."""
    v = Validacao()
    validar_origem(caminho_origem, v)
    v.levantar_se_erro()

    cat = Catalogo()
    for aba, _num, reg in ler_registros(caminho_origem, v.origens):
        cat.total_registros += 1
        cliente = normalizar(reg.get("cliente"))
        if not cliente:
            cat.sem_cliente += 1
            continue
        rotulo = compactar(reg.get("cliente"))
        if cliente in m.CLIENTES_SEM_RELATORIO:
            cat.sem_relatorio[rotulo] = cat.sem_relatorio.get(rotulo, 0) + 1
            continue
        info = cat.clientes.setdefault(cliente, InfoCliente(cliente, rotulo))
        info.por_aba[aba] = info.por_aba.get(aba, 0) + 1
        contrato = normalizar(reg.get("contrato"))
        entrada = info.contratos.setdefault(contrato, [compactar(reg.get("contrato")), 0])
        entrada[1] += 1
        if info.exige_grupo:
            grupo = grupo_do_contrato(cliente, contrato)
            if grupo:
                info.grupos[grupo] = info.grupos.get(grupo, 0) + 1
            else:
                info.sem_grupo += 1
    return cat


__all__ = ["Selecao", "criar_selecao", "validar_selecao", "pertence", "verificar_resultado",
           "catalogar", "Catalogo", "InfoCliente", "grupos_do_cliente", "exige_grupo",
           "grupo_do_contrato", "ErroValidacao"]
