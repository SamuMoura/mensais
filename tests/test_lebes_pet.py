from datetime import datetime
from shutil import copyfile
from types import SimpleNamespace

from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

import bases_adicionais
from relatorio_lebes_pet import (
    AVISO_PROGRAMA,
    PROGRAMA_PADRAO,
    assinaturas_arquivos,
    competencias_lebes_pet,
    gravar_relatorio_lebes_pet,
    gravar_relatorio_mensal_com_pet,
    validar_arquivos_lebes_pet,
    _aviso_programa,
    _programa_pet,
)


def _criar_modelo(caminho):
    wb = Workbook()
    ws = wb.active
    ws.title = "Reembolsos Pet"
    cabecalhos = (
        "Data", "Programa", "Nome", "CPF", "Consulta", "Consulta Especialista",
        "Procedimentos Ambulatoriais", "Exame", "Cirurgia", "Internação",
    )
    for indice, cabecalho in enumerate(cabecalhos, start=2):
        ws.cell(4, indice, cabecalho)
    for linha in range(5, 48):
        ws.cell(linha, 2, datetime(2026, 9, 15))
        ws.cell(linha, 3, PROGRAMA_PADRAO)
        ws.cell(linha, 4, "Cliente existente")
        ws.cell(linha, 5, "12345678901")
    # Imita as linhas esparsas e apenas formatadas que o XLSB real converte.
    preenchimento = PatternFill(fill_type="solid", fgColor="FFF1D1")
    for linha in (48, 51, 56, 61, 72, 88, 101):
        for coluna in range(2, 12):
            ws.cell(linha, coluna).fill = preenchimento
    wb.save(caminho)
    wb.close()


def _criar_base(caminho):
    wb = Workbook()
    ws = wb.active
    ws.title = "Análises Sinistros"
    ws.append((
        "Sinistro", "Dt Pagto", "Sinistrado", "CPF", "Consulta",
        "Consulta Especialista", "Proced.Ambulatoriais", "Exame", "Cirurgia", "Internação",
    ))
    for indice in range(56):
        ws.append((
            f"S-{indice + 1:04d}", datetime(2026, 10, indice % 28 + 1),
            "Pet Teste", f"{indice + 1:011d}", 1, None, None, None, None, None,
        ))
    wb.save(caminho)
    wb.close()


def test_gravacao_pet_insere_linhas_faltantes_em_ordem_e_preserva_origens(tmp_path):
    modelo = tmp_path / "modelo.xlsx"
    base = tmp_path / "sinistros.xlsx"
    saida = tmp_path / "saida.xlsx"
    _criar_modelo(modelo)
    # Reproduz o erro observado: na última linha antiga, a maior parte das
    # categorias está vazia, mas tem estilo monetário; há linhas vazias à frente
    # com formatação inconsistente. A nova Consulta deve herdar o estilo da coluna.
    wb_modelo = load_workbook(modelo)
    ws_modelo = wb_modelo["Reembolsos Pet"]
    for linha in range(5, 48):
        for coluna in range(6, 12):
            ws_modelo.cell(linha, coluna).number_format = '"R$" #,##0.00'
    ws_modelo["I47"] = 80.1
    wb_modelo.save(modelo)
    wb_modelo.close()
    _criar_base(base)
    originais = (modelo.read_bytes(), base.read_bytes())

    assert competencias_lebes_pet(base) == [(2026, 10)]
    info = validar_arquivos_lebes_pet(modelo, base)
    assert info["competencias"] == [(2026, 10)]
    assert info["destino"]["primeira_linha_livre"] == 48
    resultado = gravar_relatorio_lebes_pet(
        modelo, base, saida, (2026, 10), assinaturas_esperadas=info["assinaturas"])

    wb = load_workbook(saida, data_only=False)
    ws = wb["Reembolsos Pet"]
    linhas = list(ws.iter_rows(min_row=48, max_row=103, values_only=True))
    assert resultado.total == 56
    assert len(linhas) == 56
    assert all(linha[1] == datetime(2026, 10, linha[1].day) for linha in linhas)
    assert all(linha[2] == PROGRAMA_PADRAO for linha in linhas)
    assert ws["F48"].value == 1
    assert "R$" in ws["F48"].number_format
    assert ws["B3"].value == AVISO_PROGRAMA
    wb.close()
    assert (modelo.read_bytes(), base.read_bytes()) == originais


def test_fluxo_mensal_e_pet_publica_uma_unica_copia(tmp_path, monkeypatch):
    modelo = tmp_path / "modelo.xlsx"
    base_pet = tmp_path / "sinistros.xlsx"
    acionamentos = tmp_path / "acionamentos.xlsx"
    saida = tmp_path / "relatorio-mensal-lebes.xlsx"
    _criar_modelo(modelo)
    _criar_base(base_pet)
    acionamentos.write_text("fixture de acionamentos", encoding="utf-8")
    mensal = SimpleNamespace(bases_adicionais=None)

    def gravar_mensal_mock(relatorio, origem, destino, adicional, **kwargs):
        assert relatorio == modelo
        assert origem == acionamentos
        assert adicional is None
        copyfile(relatorio, destino)
        wb = load_workbook(destino)
        wb["Reembolsos Pet"]["A1"] = "PROCESSAMENTO RMS CONCLUÍDO"
        wb.save(destino)
        wb.close()
        return mensal

    monkeypatch.setattr(bases_adicionais, "gravar_com_bases", gravar_mensal_mock)
    assinatura_base = assinaturas_arquivos(modelo, base_pet)[1]
    resultado_mensal, resultado_pet = gravar_relatorio_mensal_com_pet(
        modelo, acionamentos, base_pet, saida, (2026, 10),
        selecao=object(), resultado_previo=mensal,
        assinatura_base_pet_esperada=assinatura_base,
    )

    wb = load_workbook(saida, data_only=False)
    ws = wb["Reembolsos Pet"]
    assert resultado_mensal is mensal
    assert resultado_pet.total == 56
    assert ws["A1"].value == "PROCESSAMENTO RMS CONCLUÍDO"
    assert ws["C48"].value == PROGRAMA_PADRAO
    assert ws["B3"].value == AVISO_PROGRAMA
    wb.close()


def test_programa_provisorio_usa_cliente_selecionado():
    programa = _programa_pet("  Cliente Exemplo  ")
    assert programa == "PET CLIENTE EXEMPLO"
    assert _aviso_programa(programa).startswith(
        "ATENÇÃO — Programa preenchido como PET CLIENTE EXEMPLO ")
