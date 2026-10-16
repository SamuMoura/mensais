"""Leitura de registros do arquivo ACIONAMENTOS (somente leitura)."""
import mapeamento as m
from planilhas import abrir_excel, ler_aba, linhas_dataframe
from texto import vazio


def ler_registros(caminho, origens):
    """Gera (título_aba, nº_linha, registro) para cada linha com algum dado.

    O formato do registro lógico permanece igual ao usado pelo processamento.
    Calamine é usado para .xlsx, .xlsm e .xlsb; o workbook nunca é salvo.
    """
    with abrir_excel(caminho) as workbook:
        for titulo in workbook.sheet_names:
            chave = m.chave_aba_origem(titulo)
            info = origens.get(chave)
            if not info:
                continue

            dataframe = ler_aba(workbook, titulo)
            # A linha do cabeçalho é baseada em numeração Excel (1-based); o
            # índice correspondente no DataFrame é, portanto, esse valor - 1.
            for numero, valores in enumerate(linhas_dataframe(dataframe), 1):
                if numero <= info.linha_cabecalho:
                    continue
                registro = {
                    campo: (valores[indice] if indice < len(valores) else None)
                    for campo, indice in info.colunas.items()
                }
                if all(vazio(valor) for valor in registro.values()):
                    continue
                yield info.titulo, numero, registro
