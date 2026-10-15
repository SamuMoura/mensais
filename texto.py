"""Utilitários de texto usados na comparação de cabeçalhos e valores."""
import re
import unicodedata


def normalizar(valor) -> str:
    #Minúsculas, sem acentos, sem espaços sobrando.
    #'Clínico  Geral ' e 'CLINICO GERAL' viram o mesmo texto.
    if valor is None:
        return ""
    texto = unicodedata.normalize("NFKD", str(valor))
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", texto).strip().casefold()


def vazio(valor) -> bool:
    return valor is None or str(valor).strip() == ""


def limpar(valor):
    #Remove espaços das pontas de textos; 
    #Texto vazio -> None.
    if isinstance(valor, str):
        valor = valor.strip()
        return valor or None
    return valor


def compactar(valor) -> str:
    """Texto para EXIBIÇÃO: preserva caixa e acentos, mas remove tabulações,
    quebras de linha e espaços repetidos (ex.: '\\t+ SORRISOS' -> '+ SORRISOS')."""
    if valor is None:
        return ""
    return " ".join(str(valor).split())
