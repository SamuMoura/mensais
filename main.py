"""Ponto de entrada.

Interface gráfica:   python main.py

Linha de comando (o cliente é SEMPRE obrigatório, para não misturar clientes):
  Listar clientes do arquivo (.xlsx, .xlsm ou .xlsb):
      python main.py --listar-clientes ACIONAMENTOS.xlsb
  Simular (não grava nada):
      python main.py --simular RELATORIO.xlsb ACIONAMENTOS.xlsx --cliente "CARDIF"
      python main.py --simular RELATORIO.xlsx ACIONAMENTOS.xlsx --cliente "E+SAUDE" --grupo PLUGIN
  Gravar uma nova cópia XLSX nos quatro layouts:
      python main.py --gravar RELATORIO.xlsx ACIONAMENTOS.xlsx SAIDA.xlsx --cliente "CARDIF" [--sobrescrever]
      (se RELATORIO estiver em .xlsb, salve-o como .xlsx no Excel antes)
"""
import argparse
import sys


def _criar_parser():
    p = argparse.ArgumentParser(prog="main.py", description="Automação do Relatório de Qualidade")
    p.add_argument("--listar-clientes", metavar="ACIONAMENTOS",
                   help="lista clientes e grupos disponíveis (.xlsx, .xlsm ou .xlsb)")
    p.add_argument("--simular", nargs=2, metavar=("RELATORIO", "ACIONAMENTOS"),
                   help="simula a importação sem gravar")
    p.add_argument("--gravar", nargs=3, metavar=("RELATORIO", "ACIONAMENTOS", "SAIDA"),
                   help="grava uma nova cópia .xlsx nos quatro layouts reconhecidos; o modelo de entrada deve ser .xlsx")
    p.add_argument("--cliente", help="cliente do relatório (obrigatório em --simular/--gravar)")
    p.add_argument("--grupo", default="", help="grupo de contratos (ex.: PLUGIN, 77MED, BENEMED, BOAVI na E+ SAUDE)")
    p.add_argument("--sobrescrever", action="store_true", help="permite substituir uma saída existente")
    return p


def _imprimir_erros(exc):
    print("Não foi possível continuar:")
    for erro in exc.erros:
        print(f"  - {erro}")


def _listar_clientes(caminho):
    from filtro import catalogar
    from processamento import ErroValidacao
    try:
        cat = catalogar(caminho)
    except ErroValidacao as exc:
        _imprimir_erros(exc)
        return 1
    print(f"{cat.total_registros} registros lidos; {len(cat.clientes)} clientes com relatório.\n")
    for c in cat.ordenados():
        print(f"{c.rotulo}  —  {c.total} registros, {len(c.contratos)} contrato(s)")
        if c.exige_grupo:
            for grupo, n in c.grupos.items():
                print(f"    --grupo {grupo}: {n} registros")
            if c.sem_grupo:
                print(f"    (sem relatório: {c.sem_grupo} registros de contratos fora dos grupos)")
    for rotulo, n in cat.sem_relatorio.items():
        print(f"\n[sem relatório próprio] {rotulo}: {n} registros")
    return 0


def _simular(args):
    from filtro import criar_selecao
    from processamento import ErroValidacao, formatar_resumo, simular
    try:
        selecao = criar_selecao(args.cliente or "", args.grupo)
        print(formatar_resumo(simular(args.simular[0], args.simular[1], selecao=selecao)))
    except ErroValidacao as exc:
        _imprimir_erros(exc)
        return 1
    return 0


def _gravar(args):
    from filtro import criar_selecao
    from gravacao import gravar
    from processamento import ErroValidacao, formatar_resumo
    relatorio, origem, saida = args.gravar
    try:
        selecao = criar_selecao(args.cliente or "", args.grupo)
        resultado = gravar(relatorio, origem, saida, sobrescrever=args.sobrescrever, selecao=selecao)
        print(formatar_resumo(resultado))
        print(f"\nArquivo gravado: {saida}")
    except ErroValidacao as exc:
        _imprimir_erros(exc)
        return 1
    except (FileExistsError, ValueError, OSError) as exc:
        print(f"Não foi possível gravar: {exc}")
        return 1
    return 0


def main(argv=None):
    args = _criar_parser().parse_args(argv)
    if args.listar_clientes:
        return _listar_clientes(args.listar_clientes)
    if args.simular:
        return _simular(args)
    if args.gravar:
        return _gravar(args)
    from interface import iniciar
    iniciar()
    return 0


if __name__ == "__main__":
    sys.exit(main())
