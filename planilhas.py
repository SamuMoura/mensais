"""Acesso somente leitura a formatos Excel por pandas com engine Calamine.

A escrita de relatórios XLSX continua isolada em gravacao.py. Esta camada não
altera nem salva workbooks.
"""
from pathlib import Path

import numpy as np
import pandas as pd

EXTENSOES_LEITURA = frozenset({".xlsx", ".xlsm", ".xlsb"})


def abrir_excel(caminho):
    """Abre um workbook em modo leitura, escolhendo explicitamente Calamine."""
    extensao = Path(caminho).suffix.lower()
    if extensao not in EXTENSOES_LEITURA:
        raise ValueError(
            f"Formato '{extensao}' não suportado para leitura; use .xlsx, .xlsm ou .xlsb."
        )
    return pd.ExcelFile(caminho, engine="calamine")


def ler_aba(workbook, nome_aba, *, nrows=None):
    """Lê uma aba sem promover linha a cabeçalho e sem inferir tipos de coluna."""
    return pd.read_excel(
        workbook,
        sheet_name=nome_aba,
        header=None,
        nrows=nrows,
        engine="calamine",
        dtype=object,
        keep_default_na=False,
    )


def valor_python(valor):
    """Converte valores pandas/numpy para tipos compatíveis com as regras atuais."""
    if valor is None:
        return None
    if isinstance(valor, str) and valor == "":
        return None
    try:
        if pd.isna(valor):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(valor, pd.Timestamp):
        return valor.to_pydatetime()
    if isinstance(valor, np.generic):
        return valor.item()
    return valor


def linhas_dataframe(dataframe):
    """Itera linhas em tuplas de valores nativos; os índices físicos ficam no chamador."""
    for linha in dataframe.itertuples(index=False, name=None):
        yield tuple(valor_python(valor) for valor in linha)
