"""Ponto de entrada.

Uso normal (interface gráfica):      python main.py
Uso por linha de comando (teste):    python main.py --simular RELATORIO.xlsx ACIONAMENTOS.xlsx
Gravação por linha de comando:        python main.py --gravar RELATORIO.xlsx ACIONAMENTOS.xlsx SAIDA.xlsx
"""
import sys


def _linha_de_comando(args):
    from processamento import ErroValidacao, formatar_resumo, simular
    if len(args) != 3:
        print("Uso: python main.py --simular RELATORIO.xlsx ACIONAMENTOS.xlsx")
        return 2
    try:
        print(formatar_resumo(simular(args[1], args[2])))
    except ErroValidacao as exc:
        print("Não foi possível continuar:")
        for erro in exc.erros:
            print(f"  - {erro}")
        return 1
    return 0


def _gravar_linha_de_comando(args):
    from gravacao import gravar
    from processamento import ErroValidacao, formatar_resumo
    sobrescrever = "--sobrescrever" in args
    argumentos = [arg for arg in args if arg != "--sobrescrever"]
    if len(argumentos) != 4:
        print("Uso: python main.py --gravar RELATORIO.xlsx ACIONAMENTOS.xlsx SAIDA.xlsx [--sobrescrever]")
        return 2
    try:
        resultado = gravar(argumentos[1], argumentos[2], argumentos[3], sobrescrever=sobrescrever)
        print(formatar_resumo(resultado))
        print(f"\nArquivo gravado: {argumentos[3]}")
    except ErroValidacao as exc:
        print("Não foi possível continuar:")
        for erro in exc.erros:
            print(f"  - {erro}")
        return 1
    except (FileExistsError, ValueError, OSError) as exc:
        print(f"Não foi possível gravar: {exc}")
        return 1
    return 0


def main():
    if len(sys.argv) > 1 and sys.argv[1] == "--simular":
        sys.exit(_linha_de_comando(sys.argv[1:]))
    if len(sys.argv) > 1 and sys.argv[1] == "--gravar":
        sys.exit(_gravar_linha_de_comando(sys.argv[1:]))
    from interface import iniciar
    iniciar()


if __name__ == "__main__":
    main()
