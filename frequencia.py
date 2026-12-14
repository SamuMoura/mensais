"""Atualização das abas de frequência mensal sem regravar o workbook inteiro.

As contagens são calculadas exclusivamente a partir das linhas que a simulação
já destinou às abas operacionais do relatório. Fórmulas, estilos e tabelas da
aba de frequência são preservados; somente células de quantidade são alteradas.
"""
from collections import defaultdict
from copy import deepcopy
from datetime import date, datetime
import re
from xml.etree import ElementTree as ET

from openpyxl.formula.translate import Translator

from ooxml import _NS_MAIN, _q, _xml_serializar
from texto import normalizar

_MONTHS = {
    "janeiro": 1, "fevereiro": 2, "marco": 3, "abril": 4,
    "maio": 5, "junho": 6, "julho": 7, "agosto": 8,
    "setembro": 9, "outubro": 10, "novembro": 11, "dezembro": 12,
}
_FREQUENCIA_ALIASES = (
    "% Frequencia Serviço", "% Frequencia de Uso", "% Frequencia de Uso - UBS",
)
_FREQUENCIA_COMBO_OURO_PARVI = "% Frequencia - COMBO OURO PARVI"
_PROGRAMAS_COMBO_OURO = ("combo infinitto ouro", "combo ouro parvi")
_PLANOS_CHECKUP_MULHER_TOPMED = frozenset({
    normalizar("COMBO CHECK-UP MULHER FAMILIAR"),
    normalizar("COMBO CHECK-UP MULHER INDIVIDUAL"),
})
_SUFIXO_CHECKUP_PLANO = re.compile(r"\s*-\s*check-up\s*$")
_ESPECIALIDADES_FREQUENCIA = frozenset({
    "cardiologia", "clinico geral", "dermatologia",
    "ginecologia e obstetricia", "odontologia", "oftalmologia",
    "ortopedia e traumatologia", "pediatria", "exame de analises clinicas",
    "exame de imagem",
})
_FALLBACK_SEM_REGRA_PREFIX = "__fallback_sem_regra__:"
_FALLBACK_AVISO_PREFIX = "__fallback_aviso__:"
_CATEGORIAS_COM_FALLBACK_PROPRIO = frozenset({
    "__orcamento__", "__campanha_mensal__", "__teleconsultas__",
    "__tele_psicologia__", "__triagem__",
})


def _coluna_referencia(ref):
    return re.match(r"([A-Z]+)", ref or "").group(1)


def _coluna_numero(ref):
    texto = _coluna_referencia(ref)
    valor = 0
    for caractere in texto:
        valor = valor * 26 + ord(caractere) - 64
    return valor


def _valor_compartilhado(zipfile, indice, compartilhadas):
    try:
        raiz = compartilhadas[indice]
    except (IndexError, TypeError):
        return ""
    textos = [n.text or "" for n in raiz.iter(_q(_NS_MAIN, "t"))]
    return "".join(textos)


def _compartilhadas(zipfile):
    nome = "xl/sharedStrings.xml"
    if nome not in zipfile.namelist():
        return []
    raiz = ET.fromstring(zipfile.read(nome))
    return list(raiz.findall(_q(_NS_MAIN, "si")))


def _texto_celula(celula, compartilhadas):
    tipo = celula.get("t")
    if tipo == "s":
        valor = celula.find(_q(_NS_MAIN, "v"))
        return _valor_compartilhado(None, int(valor.text), compartilhadas) if valor is not None else ""
    if tipo == "inlineStr":
        return "".join(n.text or "" for n in celula.iter(_q(_NS_MAIN, "t")))
    valor = celula.find(_q(_NS_MAIN, "v"))
    return valor.text if valor is not None and valor.text is not None else ""


def _linhas(raiz, compartilhadas):
    resultado = []
    dados = raiz.find(_q(_NS_MAIN, "sheetData"))
    if dados is None:
        return resultado
    for linha in dados.findall(_q(_NS_MAIN, "row")):
        valores = {}
        for celula in linha.findall(_q(_NS_MAIN, "c")):
            ref = celula.get("r", "")
            if ref:
                valores[_coluna_numero(ref)] = _texto_celula(celula, compartilhadas)
        resultado.append((int(linha.get("r", len(resultado) + 1)), valores, linha))
    return resultado


def _definir_vazio(celula):
    celula.attrib.pop("t", None)
    for nome in ("v", "is", "f"):
        filho = celula.find(_q(_NS_MAIN, nome))
        if filho is not None:
            celula.remove(filho)


def _definir_numero(celula, valor):
    celula.attrib.pop("t", None)
    for nome in ("is", "f"):
        filho = celula.find(_q(_NS_MAIN, nome))
        if filho is not None:
            celula.remove(filho)
    filho = celula.find(_q(_NS_MAIN, "v"))
    if filho is None:
        filho = ET.SubElement(celula, _q(_NS_MAIN, "v"))
    filho.text = str(int(valor))


def _achar_celula(linha, coluna):
    for celula in linha.findall(_q(_NS_MAIN, "c")):
        if _coluna_numero(celula.get("r", "")) == coluna:
            return celula
    celula = ET.Element(_q(_NS_MAIN, "c"), {"r": _numero_coluna(coluna) + str(linha.get("r"))})
    linha.append(celula)
    return celula


def _numero_coluna(numero):
    letras = ""
    while numero:
        numero, resto = divmod(numero - 1, 26)
        letras = chr(65 + resto) + letras
    return letras


def _data_valor(valor):
    if isinstance(valor, datetime):
        return valor
    if isinstance(valor, date):
        return datetime(valor.year, valor.month, valor.day)
    if isinstance(valor, str):
        texto = valor.strip()
        for formato in ("%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y",
                        "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
            try:
                return datetime.strptime(texto, formato)
            except ValueError:
                pass
    return None


def _categoria(linha):
    """Retorna a categoria lógica da linha de atendimento ou ``None``."""
    campos = linha.campos or {}
    motivo = normalizar(campos.get("motivo"))
    especialidade = _especialidade_frequencia(campos.get("especialidade"))

    if motivo == "chat sem interacao":
        return None
    if motivo == "cancelamento":
        return "cancelamento" if linha.cliente_chave == normalizar("FortBrasil") else None
    if "orcament" in motivo:
        return "__orcamento__"
    if motivo == "campanha mensal":
        return "__campanha_mensal__"
    if motivo in {"consulta anual medicfacil"}:
        return "consulta anual"
    if motivo in {"checkup", "check up", "check-up"}:
        return "check-up"
    if motivo == "estorno":
        return "estorno"
    if motivo == "assistencia pet":
        return "assistencia pet"
    if motivo in {"orientacao de triagem", "triagem", "orientacao saude"}:
        return "__triagem__"
    if motivo in {"consulta", "exame", "consulta telesaude"}:
        if _eh_triagem(especialidade):
            return "__triagem__"
        return (especialidade if especialidade in _ESPECIALIDADES_FREQUENCIA
                else "__demais__")

    categorias = {
        "chat bot": "duvidas e informacoes",
        "solicitacao em atraso": "duvidas e informacoes",
        "elogio": "duvidas e informacoes",
        "cancelamento": "cancelamento",
        "duvidas e informacoes": "duvidas e informacoes",
        "desconto em medicamento": "descontos em medicamentos",
        "descontos em medicamentos": "descontos em medicamentos",
        "informacao sobre agendamento": "informacao sobre agendamento",
        "check up": "check-up",
        "reclamacao": "reclamacao",
        "reset de senha": "reset de senha app/portal",
        "reset de senha app/portal": "reset de senha app/portal",
        "inclusao de dependente": "inclusao/exclusao de dependentes",
        "inclusao de dependentes": "inclusao/exclusao de dependentes",
        "exclusao de dependente": "inclusao/exclusao de dependentes",
        "exclusao de dependentes": "inclusao/exclusao de dependentes",
        "subsidio em medicamentos": "subsidio em medicamentos",
    }
    if motivo in categorias:
        return categorias[motivo]
    # Motivos ainda sem regra explícita seguem para Dúvidas e Informações,
    # mas preservamos o rótulo para avisar o usuário e permitir revisão.
    return _FALLBACK_SEM_REGRA_PREFIX + (motivo or "motivo nao informado")


def _especialidade_frequencia(valor):
    chave = normalizar(valor)
    if chave in {
        "analises clinica ( hemograma completo, urina e outros)",
        "analises clinicas ( hemograma completo, urina e outros)",
    }:
        return "exame de analises clinicas"
    return chave


def _eh_triagem(valor):
    return normalizar(valor) in {"triagem", "orientacao de triagem", "orientacao saude"}


def _eh_programa_combo_ouro(valor):
    """Reconhece as famílias aprovadas, aceitando variações de espaços/sufixos."""
    compacto = re.sub(r"[^a-z0-9]+", " ", normalizar(valor)).strip()
    return any(compacto == prefixo or compacto.startswith(prefixo + " ")
               for prefixo in _PROGRAMAS_COMBO_OURO)


def _eh_plano_checkup_mulher_topmed(linha):
    campos = linha.campos or {}
    if linha.cliente_chave != normalizar("Topmed"):
        return False
    programa = normalizar(campos.get("programa"))
    # A base de produção usa os nomes sem sufixo; outros modelos/versões usam
    # a mesma família com " - CHECK-UP" ao final.
    programa = _SUFIXO_CHECKUP_PLANO.sub("", programa).strip()
    return programa in _PLANOS_CHECKUP_MULHER_TOPMED


def _categoria_linha(rotulo):
    chave = normalizar(rotulo)
    if not chave:
        return None
    if chave in {"total", "total geral", "base ativa de beneficiarios"}:
        return None
    if chave in {"demais agendamentos", "demais agendamento"}:
        return "__demais__"
    if chave in {"check-up mulher", "check up mulher", "checkup mulher"}:
        return "check-up mulher"
    if chave in {"campanha mensal", "campanhas mensais"}:
        return "__campanha_mensal__"
    if chave in {
        "orcamento", "orcamentos", "orcamento de consulta/exame",
        "orcamento de consulta / exame",
        "orcamento de consulta/examaes", "orcamento consulta e exame",
    }:
        return "__orcamento__"
    if chave in {"cancelamento", "cancelamentos", "cancelamento/retencao"}:
        return "cancelamento"
    if chave in {
        "inclusao de dependente", "inclusao de dependentes",
        "exclusao de dependente", "exclusao de dependentes",
        "inclusao/exclusao de dependentes",
    }:
        return "inclusao/exclusao de dependentes"
    if chave == "consulta anual":
        return "consulta anual"
    if chave == "check-up anual":
        return "check-up"
    if chave == "assistencia pet":
        return "assistencia pet"
    if "tele psicologia" in chave or "psicologia online" in chave:
        return "__tele_psicologia__"
    if chave in {
        "triagem", "orientacao de triagem", "orientacao saude",
        "orientacao saude e tele medicina", "orientacao saude e telemedicina",
    }:
        return "__triagem__"
    if "orientacao saude" in chave and "triagem" in chave:
        return "__triagem__"
    compacto = chave.replace(" ", "")
    if ("teleconsulta" in compacto or "consultasonline" in compacto
            or "consultaonline" in compacto or "telemedicina" in compacto):
        return "__teleconsultas__"
    if chave == "estorno":
        return "estorno"
    aliases = {
        "desconto em medicamento": "descontos em medicamentos",
        "descontos em medicamentos": "descontos em medicamentos",
        "check up": "check-up",
        "checkup": "check-up",
        "inclusao de dependente": "inclusao de dependentes",
        "consulta anual medicfacil": "consulta anual",
    }
    return aliases.get(chave, chave)


def _arquivo_frequencia(abas, preferir_ubs=False):
    desejada = "% frequencia de uso - ubs" if preferir_ubs else None
    candidatos = []
    for chave, valor in abas.items():
        nome, caminho = valor
        normalizado = normalizar(nome)
        if normalizado in {normalizar(a) for a in _FREQUENCIA_ALIASES}:
            candidatos.append((normalizado, nome, caminho))
    if desejada:
        for item in candidatos:
            if item[0] == desejada:
                return item[1], item[2]
        return None
    for item in candidatos:
        if item[0] != normalizar("% Frequencia de Uso - UBS"):
            return item[1], item[2]
    return None


def _contagens(resultado):
    linhas = list(resultado.atendimentos) + list(resultado.online)
    datas = [_data_valor((linha.campos or {}).get("data")) for linha in linhas]
    anos = [d.year for d in datas if d is not None]
    if not anos:
        return {}, {}, None, set(), set()
    ano = max(anos)
    contagens = defaultdict(lambda: defaultdict(lambda: defaultdict(int)))
    combo_ouro = defaultdict(lambda: defaultdict(lambda: defaultdict(int)))
    checkup_mulher = defaultdict(lambda: defaultdict(lambda: defaultdict(int)))
    meses = set()
    meses_combo = set()
    for linha, data in zip(linhas, datas):
        if data is None or data.year != ano:
            continue
        contrato = linha.contrato_chave
        bucket = "ubs" if contrato == normalizar("UBS DIGITAL SÃO CAETANO DO SUL") else "padrao"
        if linha in resultado.online:
            especialidade = normalizar((linha.campos or {}).get("especialidade"))
            categoria = ("__tele_psicologia__" if especialidade == "psicologia"
                         else "__teleconsultas__")
        else:
            categoria = _categoria(linha)
        if categoria is None:
            continue
        if categoria == "__duvidas_fallback__":
            categoria = "duvidas e informacoes"
        contagens[bucket][data.month][categoria] += 1
        meses.add(data.month)
        if _eh_plano_checkup_mulher_topmed(linha):
            categoria_recorte = "check-up mulher" if categoria == "check-up" else categoria
            checkup_mulher[bucket][data.month][categoria_recorte] += 1
        if _eh_programa_combo_ouro((linha.campos or {}).get("programa")):
            combo_ouro[bucket][data.month][categoria] += 1
            meses_combo.add(data.month)
    return contagens, combo_ouro, ano, meses, meses_combo, checkup_mulher


def _localizar_estrutura(raiz, compartilhadas, secao=None):
    linhas = _linhas(raiz, compartilhadas)
    cabecalho = None
    quantidades = {}
    linha_secao = None
    if secao:
        alvo = normalizar(secao)
        for numero, valores, _ in linhas:
            # O título do bloco pode ocupar sozinho a célula C da linha; no
            # modelo TopMed os meses/cabeçalhos podem começar na linha seguinte.
            rotulo_secao = valores.get(3, "")
            corresponde = normalizar(rotulo_secao) == alvo
            if not corresponde:
                corresponde = any(normalizar(texto) == alvo for texto in valores.values())
            if corresponde:
                linha_secao = numero
                break
        if linha_secao is None:
            return None
    for numero, valores, _ in linhas:
        if linha_secao is not None and numero <= linha_secao:
            continue
        encontrados = {col: texto for col, texto in valores.items()
                       if normalizar(texto).startswith("quantidade")}
        if len(encontrados) >= 2:
            cabecalho = numero
            quantidades = encontrados
            break
    if cabecalho is None:
        return None
    meses = {}
    for numero, valores, _ in linhas:
        if linha_secao is not None and numero < linha_secao:
            continue
        if numero > cabecalho:
            break
        for col, texto in valores.items():
            mes = _MONTHS.get(normalizar(texto))
            if mes:
                meses[col] = mes
    quantidade_mes = {}
    for col in quantidades:
        anteriores = [c for c in meses if c <= col]
        if anteriores:
            quantidade_mes[col] = meses[max(anteriores)]
    linha_rotulo = None
    for numero, valores, _ in linhas:
        if numero != cabecalho:
            continue
        for col, texto in valores.items():
            if normalizar(texto) in {"solicitacao"}:
                linha_rotulo = col
                break
    if linha_rotulo is None:
        linha_rotulo = 3
    por_categoria = {}
    for numero, valores, linha in linhas:
        if numero <= cabecalho:
            continue
        rotulo = valores.get(linha_rotulo, "")
        if normalizar(rotulo) == "total geral":
            break
        categoria = _categoria_linha(rotulo)
        if categoria:
            if secao:
                por_categoria[categoria] = (numero, linha)
            else:
                por_categoria.setdefault(categoria, (numero, linha))
    return linhas, quantidade_mes, por_categoria


def _categorias_sem_linha(contagens, por_categoria):
    """Soma categorias com eventos que o modelo não possui como linha própria."""
    disponiveis = set(por_categoria)
    if "__teleconsultas__" in disponiveis and "__tele_psicologia__" not in disponiveis:
        disponiveis.add("__tele_psicologia__")  # agregada na linha genérica
    if "__teleconsultas__" in disponiveis and "__triagem__" not in disponiveis:
        disponiveis.add("__triagem__")  # agregada se não houver linha de triagem
    if "duvidas e informacoes" in disponiveis:
        for por_mes in contagens.values():
            for categoria, quantidade in por_mes.items():
                if (quantidade and categoria not in disponiveis
                        and categoria not in _CATEGORIAS_COM_FALLBACK_PROPRIO):
                    disponiveis.add(categoria)
    totais = defaultdict(int)
    for por_mes in contagens.values():
        for categoria, quantidade in por_mes.items():
            if quantidade and categoria not in disponiveis:
                totais[categoria] += quantidade
    return dict(totais)


def _quantidade_categoria(por_mes, categoria, por_categoria):
    """Calcula o valor de destino, aplicando agregações permitidas pelo modelo."""
    valor = por_mes.get(categoria, 0)
    if categoria == "__teleconsultas__" and "__tele_psicologia__" not in por_categoria:
        valor += por_mes.get("__tele_psicologia__", 0)
    if categoria == "__teleconsultas__" and "__triagem__" not in por_categoria:
        valor += por_mes.get("__triagem__", 0)
    if categoria == "duvidas e informacoes":
        valor += sum(
            quantidade for chave, quantidade in por_mes.items()
            if chave not in por_categoria
            and chave not in _CATEGORIAS_COM_FALLBACK_PROPRIO
        )
    return valor


def _ajustar_referencias_formula(formula, linha_inserida):
    """Aumenta em um as referências A1 que apontam para linhas deslocadas."""
    padrao = re.compile(r"(?<![A-Za-z0-9_])(\$?[A-Z]{1,3}\$?)(\d+)")

    def substituir(match):
        numero = int(match.group(2))
        return match.group(1) + str(numero + 1 if numero >= linha_inserida else numero)

    return padrao.sub(substituir, formula)


def _expandir_formulas_compartilhadas(raiz):
    """Converte fórmulas OOXML compartilhadas em fórmulas A1 explícitas.

    Após inserir uma linha, grupos ``t=shared`` exigem atualização coordenada de
    ``si``/``ref`` e das células seguidoras. Expandir os grupos antes da inserção
    evita deixar seguidores fora do intervalo declarado, o que faz o Excel
    reparar a planilha removendo fórmulas.
    """
    masters = {}
    for celula in raiz.findall(f".//{_q(_NS_MAIN, 'c')}"):
        formula = celula.find(_q(_NS_MAIN, "f"))
        if formula is not None and formula.get("t") == "shared" and formula.text:
            masters[formula.get("si")] = (celula.get("r"), formula.text)

    for celula in raiz.findall(f".//{_q(_NS_MAIN, 'c')}"):
        formula = celula.find(_q(_NS_MAIN, "f"))
        if formula is None or formula.get("t") != "shared":
            continue
        master = masters.get(formula.get("si"))
        if master is None:
            raise ValueError(
                f"Fórmula compartilhada sem célula-mestre em {celula.get('r', '?')}."
            )
        origem, expressao = master
        try:
            formula.text = Translator("=" + expressao, origin=origem).translate_formula(
                celula.get("r", origem)
            ).lstrip("=")
        except Exception as exc:
            raise ValueError(
                f"Não foi possível expandir a fórmula compartilhada em "
                f"{celula.get('r', '?')}."
            ) from exc
        for atributo in ("t", "si", "ref"):
            formula.attrib.pop(atributo, None)


def _inserir_linha_categoria(raiz, compartilhadas, contagens, categoria, rotulo):
    """Insere uma categoria abaixo de Demais, copiando formato e fórmulas."""
    estrutura = _localizar_estrutura(raiz, compartilhadas)
    if estrutura is None:
        return False
    linhas, _quantidade_mes, por_categoria = estrutura
    if categoria in por_categoria:
        return False
    if not any(por_mes.get(categoria, 0) for por_mes in contagens.values()):
        return False
    demais = por_categoria.get("__demais__")
    if not demais:
        return False
    linha_fonte = demais[1]
    indice_insercao = int(linha_fonte.get("r")) + 1
    dados = raiz.find(_q(_NS_MAIN, "sheetData"))
    _expandir_formulas_compartilhadas(raiz)
    linha_modelo_insercao = deepcopy(linha_fonte)
    linhas_existentes = list(dados.findall(_q(_NS_MAIN, "row")))

    # Desloca primeiro as linhas originais abaixo do ponto de inserção.
    for linha in linhas_existentes:
        numero = int(linha.get("r", "0"))
        for celula in linha.findall(_q(_NS_MAIN, "c")):
            ref = celula.get("r", "")
            formula = celula.find(_q(_NS_MAIN, "f"))
            if formula is not None and formula.text:
                formula.text = _ajustar_referencias_formula(formula.text, indice_insercao)
            if numero >= indice_insercao:
                match = re.fullmatch(r"([A-Z]+)(\d+)", ref)
                if match:
                    celula.set("r", match.group(1) + str(int(match.group(2)) + 1))
        if numero >= indice_insercao:
            linha.set("r", str(numero + 1))

    nova = linha_modelo_insercao
    nova.set("r", str(indice_insercao))
    coluna_rotulo = None
    for celula in nova.findall(_q(_NS_MAIN, "c")):
        ref = celula.get("r", "")
        match = re.fullmatch(r"([A-Z]+)(\d+)", ref)
        if not match:
            continue
        coluna, linha = match.groups()
        celula.set("r", coluna + str(indice_insercao))
        if _categoria_linha(_texto_celula(celula, compartilhadas)) == "__demais__":
            coluna_rotulo = coluna
        formula = celula.find(_q(_NS_MAIN, "f"))
        if formula is not None and formula.text:
            origem = f"{coluna}{linha}"
            destino = f"{coluna}{indice_insercao}"
            formula.text = _ajustar_referencias_formula(
                formula.text, indice_insercao)
            try:
                formula.text = Translator("=" + formula.text, origin=origem).translate_formula(
                    destino
                ).lstrip("=")
            except Exception:
                pass
    if coluna_rotulo is None:
        return False
    celula_rotulo = next((c for c in nova.findall(_q(_NS_MAIN, "c"))
                          if c.get("r") == f"{coluna_rotulo}{indice_insercao}"), None)
    if celula_rotulo is None:
        return False
    celula_rotulo.attrib.pop("t", None)
    for filho in list(celula_rotulo):
        celula_rotulo.remove(filho)
    celula_rotulo.set("t", "inlineStr")
    inline = ET.SubElement(celula_rotulo, _q(_NS_MAIN, "is"))
    ET.SubElement(inline, _q(_NS_MAIN, "t")).text = rotulo

    atualizadas = [linha for linha in dados.findall(_q(_NS_MAIN, "row"))]
    atualizadas.append(nova)
    atualizadas.sort(key=lambda linha: int(linha.get("r", "0")))
    for linha in list(dados.findall(_q(_NS_MAIN, "row"))):
        dados.remove(linha)
    dados.extend(atualizadas)

    # Atualiza dimensões e referências de intervalos mantidas nesta aba.
    dimension = raiz.find(_q(_NS_MAIN, "dimension"))
    if dimension is not None and dimension.get("ref"):
        dimension.set("ref", _ajustar_intervalo(dimension.get("ref"), indice_insercao))
    for elemento in raiz.iter():
        if elemento is dimension or elemento.tag == _q(_NS_MAIN, "c") or elemento.tag == _q(_NS_MAIN, "f"):
            continue
        for atributo in ("ref", "sqref"):
            valor = elemento.get(atributo)
            if valor:
                elemento.set(atributo, _ajustar_intervalo(valor, indice_insercao))
    return True


def _inserir_linha_orcamentos(raiz, compartilhadas, contagens):
    """Mantém o ponto de entrada histórico da inserção de Orçamentos."""
    return _inserir_linha_categoria(
        raiz, compartilhadas, contagens, "__orcamento__", "Orçamentos")


def _ajustar_intervalo(valor, linha_inserida):
    """Desloca limites de intervalos A1 no XML ao inserir uma linha."""
    padrao = re.compile(r"(?<![A-Za-z0-9_])(\$?[A-Z]{1,3}\$?)(\d+)")

    def substituir(match):
        numero = int(match.group(2))
        return match.group(1) + str(numero + 1 if numero >= linha_inserida else numero)

    return padrao.sub(substituir, valor)


def _atualizar_aba(zipfile, caminho, contagens, meses, *, secao=None,
                   original_xml=None):
    original = original_xml if original_xml is not None else zipfile.read(caminho)
    raiz = ET.fromstring(original)
    compartilhadas = _compartilhadas(zipfile)
    if secao is None:
        # Inserções independentes, com a mesma regra de Orçamentos: somente
        # quando há volume e o modelo ainda não possui a linha específica.
        _inserir_linha_categoria(
            raiz, compartilhadas, contagens, "__campanha_mensal__", "Campanha Mensal")
        _inserir_linha_orcamentos(raiz, compartilhadas, contagens)
    estrutura = _localizar_estrutura(raiz, compartilhadas, secao=secao)
    if estrutura is None:
        return None, "", {}, {}, set()
    linhas, quantidade_mes, por_categoria = estrutura
    sem_linha = _categorias_sem_linha(contagens, por_categoria)
    if secao is None and "duvidas e informacoes" in por_categoria:
        for por_mes in contagens.values():
            for categoria, quantidade in por_mes.items():
                if quantidade and categoria.startswith(_FALLBACK_SEM_REGRA_PREFIX):
                    rotulo = categoria[len(_FALLBACK_SEM_REGRA_PREFIX):]
                    chave_aviso = _FALLBACK_AVISO_PREFIX + rotulo
                    sem_linha[chave_aviso] = sem_linha.get(chave_aviso, 0) + quantidade
    totais_por_mes = {}
    for coluna, mes in quantidade_mes.items():
        if mes not in meses:
            continue
        for categoria, (numero, linha) in por_categoria.items():
            celula = _achar_celula(linha, coluna)
            valor = _quantidade_categoria(
                contagens.get(mes, {}), categoria, por_categoria)
            if valor:
                _definir_numero(celula, valor)
            else:
                _definir_vazio(celula)
        # Reproduz o total da linha Total Geral: soma somente categorias que
        # têm uma linha de quantidade no modelo e que, portanto, foram gravadas.
        total = 0
        for categoria in por_categoria:
            total += _quantidade_categoria(
                contagens.get(mes, {}), categoria, por_categoria)
        totais_por_mes[mes] = total
    # O 77 Med declara namespaces adicionais usados por mc:Ignorable mesmo
    # quando não aparecem em tags editadas. Reutilizar o serializador do
    # gravador mantém essas declarações e evita XML inválido no Excel.
    return (_xml_serializar(raiz, original), caminho, sem_linha,
            totais_por_mes, set(por_categoria))


def atualizar_frequencias(zipfile, abas, resultado):
    """Atualiza frequência e devolve ``(substituicoes, resumo)``."""
    contagens, combo_ouro, ano, meses, meses_combo, checkup_mulher = _contagens(resultado)
    if ano is None:
        return {}, {"ano": None, "meses": (), "abas": ()}
    substituicoes = {}
    atualizadas = []
    sem_linha_total = defaultdict(int)
    fallback_sem_regra = defaultdict(int)
    totais_gerais = defaultdict(int)
    totais_por_grupo = {}
    total_77med_por_mes = {}
    for bucket in ("padrao", "ubs"):
        if not contagens.get(bucket):
            continue
        escolhido = _arquivo_frequencia(abas, preferir_ubs=bucket == "ubs")
        if escolhido is None:
            continue
        nome, caminho = escolhido
        xml, _, sem_linha, totais, categorias_destino = _atualizar_aba(
            zipfile, caminho, contagens[bucket], meses)
        if xml is not None:
            substituicoes[caminho] = xml
            atualizadas.append(nome)
            totais_por_grupo[bucket] = dict(totais)
            for mes, total in totais.items():
                totais_gerais[mes] += total
            for categoria, quantidade in sem_linha.items():
                if categoria.startswith(_FALLBACK_AVISO_PREFIX):
                    rotulo = categoria[len(_FALLBACK_AVISO_PREFIX):]
                    fallback_sem_regra[rotulo] += quantidade
                else:
                    sem_linha_total[categoria] += quantidade
            if bucket == "padrao" and "__teleconsultas__" in categorias_destino:
                for mes, categorias in contagens[bucket].items():
                    teleconsultas = categorias.get("__teleconsultas__", 0)
                    triagem = categorias.get("__triagem__", 0)
                    if "__triagem__" not in categorias_destino:
                        teleconsultas += triagem
                        triagem = 0
                    total_77med_por_mes[mes] = teleconsultas + triagem
    # A tabela CHECK-UP MULHER é um recorte dos mesmos registros por Programa.
    # Ela é atualizada no mesmo worksheet, mas seus totais não entram no total
    # geral da tabela principal.
    for bucket in ("padrao", "ubs"):
        if not checkup_mulher.get(bucket):
            continue
        escolhido = _arquivo_frequencia(abas, preferir_ubs=bucket == "ubs")
        if escolhido is None:
            continue
        nome, caminho = escolhido
        xml, _caminho, sem_linha, _totais, _cats = _atualizar_aba(
            zipfile, caminho, checkup_mulher[bucket],
            set(checkup_mulher[bucket]), secao="CHECK-UP MULHER",
            original_xml=substituicoes.get(caminho))
        if xml is not None:
            substituicoes[caminho] = xml
            if nome not in atualizadas:
                atualizadas.append(nome)
            for categoria, quantidade in sem_linha.items():
                sem_linha_total[categoria] += quantidade
    combo_aba = next((item for item in abas.values()
                      if normalizar(item[0]) == normalizar(_FREQUENCIA_COMBO_OURO_PARVI)), None)
    if combo_aba and meses_combo:
        combo_agregado = defaultdict(lambda: defaultdict(int))
        for por_bucket in combo_ouro.values():
            for mes, categorias in por_bucket.items():
                for categoria, quantidade in categorias.items():
                    combo_agregado[mes][categoria] += quantidade
        nome, caminho = combo_aba
        xml, _, sem_linha, _totais, _categorias = _atualizar_aba(
            zipfile, caminho, combo_agregado, meses_combo)
        if xml is not None:
            substituicoes[caminho] = xml
            atualizadas.append(nome)
            for categoria, quantidade in sem_linha.items():
                if not categoria.startswith(_FALLBACK_AVISO_PREFIX):
                    sem_linha_total[categoria] += quantidade
    return substituicoes, {
        "ano": ano,
        "meses": tuple(sorted(meses)),
        "abas": tuple(atualizadas),
        "categorias_sem_linha": dict(sem_linha_total),
        "categorias_fallback_sem_regra": dict(fallback_sem_regra),
        "total_geral_por_mes": dict(totais_gerais),
        "total_geral_por_mes_por_grupo": totais_por_grupo,
        "total_77med_por_mes": total_77med_por_mes,
    }


__all__ = ["atualizar_frequencias"]
