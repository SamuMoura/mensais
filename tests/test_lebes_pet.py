import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from shutil import copyfile
from types import SimpleNamespace
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

import bases_adicionais
from relatorio_lebes_pet import (
    AVISO_PROGRAMA,
    PROGRAMA_PADRAO,
    ErroRelatorioPet,
    _ler_fonte,
    assinaturas_arquivos,
    competencias_lebes_pet,
    gravar_relatorio_lebes_pet,
    gravar_relatorio_mensal_com_pet,
    simular_lebes_pet,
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


class TestLebesPet(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp_path = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    def test_gravacao_pet_insere_linhas_faltantes_em_ordem_e_preserva_origens(self):
        tmp_path = self.tmp_path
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


    def test_fluxo_mensal_e_pet_publica_uma_unica_copia(self):
        tmp_path = self.tmp_path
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

        assinatura_base = assinaturas_arquivos(modelo, base_pet)[1]
        with patch.object(bases_adicionais, "gravar_com_bases", gravar_mensal_mock):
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


    def test_programa_sem_nome_de_cliente_fixo(self):
        """Regressão T6.1: o programa e o aviso não podem citar um cliente fixo."""
        tmp_path = self.tmp_path
        modelo = tmp_path / "modelo.xlsx"
        base = tmp_path / "sinistros.xlsx"
        saida = tmp_path / "saida.xlsx"
        _criar_modelo(modelo)
        _criar_base(base)
        info = validar_arquivos_lebes_pet(modelo, base)
        plano = simular_lebes_pet(
            modelo, base, (2026, 10), info_prevalidada=info, cliente_nome="Cliente Exemplo")
        assert plano.total > 0
        assert all(r.campos["programa"] == "PET CLIENTE EXEMPLO" for r in plano.registros)
        gravar_relatorio_lebes_pet(
            modelo, base, saida, (2026, 10), assinaturas_esperadas=info["assinaturas"],
            cliente_nome="Cliente Exemplo")
        wb = load_workbook(saida)
        ws = wb["Reembolsos Pet"]
        novas = list(ws.iter_rows(min_row=48, max_row=47 + plano.total, values_only=True))
        assert all(linha[2] == "PET CLIENTE EXEMPLO" for linha in novas)
        assert "PET CLIENTE EXEMPLO" in ws["B3"].value
        assert "LEBES" not in ws["B3"].value.upper()
        wb.close()
        assert _programa_pet(None) == PROGRAMA_PADRAO == "PET"
        assert "LEBES" not in AVISO_PROGRAMA.upper()

    def test_programa_provisorio_usa_cliente_selecionado(self):
        programa = _programa_pet("  Cliente Exemplo  ")
        assert programa == "PET CLIENTE EXEMPLO"
        assert _aviso_programa(programa).startswith(
            "ATENÇÃO — Programa preenchido como PET CLIENTE EXEMPLO ")


def _criar_base_variada(caminho, linhas):
    """Base Análises Sinistros com linhas livres (sinistro, pagamento, cpf, consulta)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Análises Sinistros"
    ws.append(("Sinistro", "Dt Pagto", "Sinistrado", "CPF", "Consulta"))
    for sinistro, pagamento, cpf, consulta in linhas:
        ws.append((sinistro, pagamento, "Pet Teste", cpf, consulta))
    wb.save(caminho)
    wb.close()


def _cpf_como_float_no_xml(caminho, cpf):
    """Reescreve o número no XML como o Excel exporta (1.2345678901E10)."""
    from zipfile import ZipFile, ZIP_DEFLATED
    origem = Path(caminho)
    temporario = origem.with_suffix(".tmp")
    with ZipFile(origem) as zin, ZipFile(temporario, "w", ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            dados = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/"):
                dados = dados.replace(f"<v>{cpf}</v>".encode(),
                                      f"<v>{float(cpf):.10E}</v>".encode())
            zout.writestr(item, dados)
    temporario.replace(origem)


class TestFontePet(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)
        self.base = self.dir / "sinistros.xlsx"

    def tearDown(self):
        self._tmp.cleanup()

    def test_data_invalida_e_sem_id_sao_ignoradas_e_cpf_float_vira_texto(self):
        _criar_base_variada(self.base, [
            ("S-1", datetime(2026, 10, 3), 12345678901.0, 100),
            ("S-2", "data ruim", "00000000191", 50),
            (None, datetime(2026, 10, 4), "00000000191", 10),
            ("S-3", "05/10/2026", "00000000272", None),
        ])
        _cpf_como_float_no_xml(self.base, 12345678901)
        fonte = _ler_fonte(self.base)
        self.assertEqual(fonte["sem_id"], 1)
        self.assertEqual(fonte["data_invalida"], 1)
        self.assertEqual([r.sinistro for r in fonte["registros"]], ["S-1", "S-3"])
        self.assertEqual(fonte["registros"][0].campos["cpf"], "12345678901")
        self.assertEqual(fonte["registros"][1].campos["data"], datetime(2026, 10, 5))
        self.assertEqual(fonte["meses"], {(2026, 10): 2})
        self.assertFalse(fonte["categorias_presentes"]["Cirurgia"])
        self.assertTrue(fonte["categorias_presentes"]["Consulta"])

    def test_base_sem_cabecalho_reconhecido(self):
        wb = Workbook()
        wb.active.append(("Coluna", "Outra"))
        wb.save(self.base)
        wb.close()
        with self.assertRaisesRegex(ErroRelatorioPet, "Análises Sinistros"):
            _ler_fonte(self.base)

    def test_base_sem_registros_validos(self):
        _criar_base_variada(self.base, [("S-1", "sem data", "1", 1)])
        with self.assertRaisesRegex(ErroRelatorioPet, "não contém sinistros"):
            _ler_fonte(self.base)

    def test_formato_da_base_precisa_ser_xlsx(self):
        with self.assertRaisesRegex(ErroRelatorioPet, r"\.xlsx ou \.xlsm"):
            _ler_fonte(self.dir / "sinistros.csv")


class TestValidacaoEGravacaoPet(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)
        self.modelo = self.dir / "modelo.xlsx"
        self.base = self.dir / "sinistros.xlsx"
        self.saida = self.dir / "saida.xlsx"
        _criar_modelo(self.modelo)

    def tearDown(self):
        self._tmp.cleanup()

    def test_validacao_lista_avisos_de_linhas_ignoradas_e_categorias_ausentes(self):
        _criar_base_variada(self.base, [
            ("S-1", datetime(2026, 10, 3), "00000000191", 100),
            ("S-2", "data ruim", "00000000191", 50),
            (None, datetime(2026, 10, 4), "00000000191", 10),
        ])
        info = validar_arquivos_lebes_pet(self.modelo, self.base)
        self.assertEqual(info["competencia_padrao"], (2026, 10))
        self.assertEqual(info["categorias_por_competencia"], {(2026, 10): {"Consulta": 1}})
        avisos = " ".join(info["avisos"])
        self.assertIn("1 linha(s) sem identificador", avisos)
        self.assertIn("1 sinistro(s) com data de pagamento inválida", avisos)
        self.assertIn("Cirurgia", avisos)

    def test_modelo_e_base_iguais_sao_recusados(self):
        with self.assertRaisesRegex(ErroRelatorioPet, "arquivos diferentes"):
            validar_arquivos_lebes_pet(self.modelo, self.modelo)

    def test_modelo_sem_aba_reembolsos_pet(self):
        _criar_base_variada(self.base, [("S-1", datetime(2026, 10, 3), "1", 1)])
        wb = Workbook()
        wb.active.title = "Outra"
        wb.save(self.modelo)
        wb.close()
        with self.assertRaisesRegex(ErroRelatorioPet, "não existe no relatório"):
            validar_arquivos_lebes_pet(self.modelo, self.base)

    def test_competencia_ja_gravada_bloqueia_duplicidade(self):
        # O modelo já tem 43 linhas de 09/2026.
        _criar_base_variada(self.base, [("S-1", datetime(2026, 9, 20), "1", 1)])
        info = validar_arquivos_lebes_pet(self.modelo, self.base)
        plano = simular_lebes_pet(self.modelo, self.base, (2026, 9), info_prevalidada=info)
        self.assertEqual(plano.existentes_na_competencia, 43)
        self.assertTrue(any("bloqueada" in aviso for aviso in plano.avisos))
        with self.assertRaisesRegex(ErroRelatorioPet, "evitar duplicidades"):
            gravar_relatorio_lebes_pet(self.modelo, self.base, self.saida, (2026, 9))
        self.assertFalse(self.saida.exists())

    def test_competencia_fora_da_base_e_recusada(self):
        _criar_base_variada(self.base, [("S-1", datetime(2026, 10, 3), "1", 1)])
        with self.assertRaisesRegex(ErroRelatorioPet, "não aparece nas datas"):
            simular_lebes_pet(self.modelo, self.base, (2026, 11))

    def test_arquivo_alterado_apos_validacao_bloqueia_simulacao(self):
        _criar_base_variada(self.base, [("S-1", datetime(2026, 10, 3), "1", 1)])
        info = validar_arquivos_lebes_pet(self.modelo, self.base)
        _criar_base_variada(self.base, [("S-1", datetime(2026, 10, 3), "1", 2)])
        with self.assertRaisesRegex(ErroRelatorioPet, "alterados após a validação"):
            simular_lebes_pet(self.modelo, self.base, (2026, 10), info_prevalidada=info)

    def test_aviso_em_b3_so_quando_a_celula_esta_livre(self):
        _criar_base_variada(self.base, [("S-1", datetime(2026, 10, 3), "1", 1)])
        wb = load_workbook(self.modelo)
        wb["Reembolsos Pet"]["B3"] = "Observação do modelo"
        wb.save(self.modelo)
        wb.close()

        plano = gravar_relatorio_lebes_pet(
            self.modelo, self.base, self.saida, (2026, 10), cliente_nome="Cliente Exemplo")

        self.assertTrue(any("B3" in aviso for aviso in plano.avisos))
        wb = load_workbook(self.saida)
        try:
            ws = wb["Reembolsos Pet"]
            self.assertEqual(ws["B3"].value, "Observação do modelo")
            self.assertEqual(ws["C48"].value, "PET CLIENTE EXEMPLO")
        finally:
            wb.close()

    def test_saida_existente_nao_e_sobrescrita(self):
        _criar_base_variada(self.base, [("S-1", datetime(2026, 10, 3), "1", 1)])
        self.saida.write_bytes(b"nao sobrescrever")
        with self.assertRaises(FileExistsError):
            gravar_relatorio_lebes_pet(self.modelo, self.base, self.saida, (2026, 10))
        self.assertEqual(self.saida.read_bytes(), b"nao sobrescrever")

    def test_saida_igual_a_entrada_e_recusada(self):
        _criar_base_variada(self.base, [("S-1", datetime(2026, 10, 3), "1", 1)])
        with self.assertRaisesRegex(ErroRelatorioPet, "diferente dos dois arquivos"):
            gravar_relatorio_lebes_pet(self.modelo, self.base, self.modelo, (2026, 10))


if __name__ == "__main__":
    unittest.main()
