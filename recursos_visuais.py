"""Helpers para carregar recursos visuais em tamanho adequado à interface."""
from math import ceil


def fator_subamostragem(largura, altura, limite):
    """Calcula fator inteiro para manter uma imagem Tk dentro de limite em pixels."""
    maior_lado = max(int(largura), int(altura))
    return max(1, ceil(maior_lado / max(1, int(limite))))


def carregar_imagem_ajustada(caminho, limite):
    """Carrega um PNG e o reduz para caber no espaço sem distorcer a proporção."""
    import tkinter as tk

    imagem = tk.PhotoImage(file=str(caminho))
    fator = fator_subamostragem(imagem.width(), imagem.height(), limite)
    return imagem.subsample(fator, fator) if fator > 1 else imagem
