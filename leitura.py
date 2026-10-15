"""Leitura de registros do arquivo ACIONAMENTOS (somente leitura)."""
import warnings

from openpyxl import load_workbook

import mapeamento as m
from texto import vazio


def ler_registros(caminho, origens):
    """Gera (título_aba, nº_linha, registro) para cada linha com algum dado.

    'registro' é um dict {campo lógico: valor}. Linhas totalmente vazias são ignoradas.
    """
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = load_workbook(caminho, read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            chave = m.chave_aba_origem(ws.title)
            info = origens.get(chave)
            if not info:
                continue
            for num, valores in enumerate(
                    ws.iter_rows(min_row=info.linha_cabecalho + 1, values_only=True),
                    info.linha_cabecalho + 1):
                registro = {campo: (valores[i] if i < len(valores) else None)
                            for campo, i in info.colunas.items()}
                if all(vazio(v) for v in registro.values()):
                    continue
                yield info.titulo, num, registro
    finally:
        wb.close()
