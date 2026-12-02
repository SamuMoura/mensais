from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook

from bases_adicionais import _mensais_telefone_aba
from filtro import criar_selecao
from gravacao import (
    FormulaExcel,
    _aplicar_updates_xml,
    _mapear_abas,
    _planejar_indicadores_volume,
)


class TestIndicadoresVolume(unittest.TestCase):
    @staticmethod
    def _criar_modelo(caminho):
        wb = Workbook()
        ws = wb.active
        ws.title = "Indicadores Mensais"
        meses = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
                 "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]
        ws.append(["Indicador", *meses, "Anual"])
        ws.append(["Atendimentos totais"])
        ws.append(["Atendimentos registrados (CRM)"])
        ws["N2"] = "=SUM(B2:M2)"
        wb.save(caminho)
        wb.close()

    def test_sem_telefonia_usa_detalhes_e_avisa_divergencia_com_formula_anual(self):
        with TemporaryDirectory() as temp:
            caminho = Path(temp) / "modelo.xlsx"
            saida = Path(temp) / "saida.xlsx"
            self._criar_modelo(caminho)
            atendimento = SimpleNamespace(campos={"data": datetime(2026, 9, 4)})
            online = SimpleNamespace(campos={"data": datetime(2026, 9, 5)})
            resultado = SimpleNamespace(atendimentos=[atendimento], online=[online])
            updates = _planejar_indicadores_volume(
                caminho, resultado, {"total_geral_por_mes": {9: 1}}
            )
            por_celula = {(aba, celula): valor for aba, celula, valor in updates}
            self.assertEqual(por_celula[("Indicadores Mensais", "J2")], 2)
            self.assertEqual(por_celula[("Indicadores Mensais", "J3")], 2)
            self.assertEqual(len(resultado.avisos), 1)
            self.assertIn("Frequência = 1", resultado.avisos[0].mensagem)
            self.assertNotIn(("Indicadores Mensais", "N2"), por_celula)
            formula_anual = por_celula[("Indicadores Mensais", "N3")]
            self.assertIsInstance(formula_anual, FormulaExcel)
            self.assertEqual(str(formula_anual), "SUM(B3:M3)")

            with ZipFile(caminho, "r") as zin:
                abas, epoch = _mapear_abas(zin)
                substituicoes = _aplicar_updates_xml(
                    zin, {}, abas, updates, epoch, lambda estilo: estilo
                )
                with ZipFile(saida, "w") as zout:
                    for entrada in zin.infolist():
                        zout.writestr(entrada, substituicoes.get(
                            entrada.filename, zin.read(entrada.filename)))
            check = load_workbook(saida, data_only=False)
            ws = check["Indicadores Mensais"]
            self.assertEqual(ws["J2"].value, 2)
            self.assertEqual(ws["J3"].value, 2)
            self.assertEqual(ws["N2"].value, "=SUM(B2:M2)")
            self.assertEqual(ws["N3"].value, "=SUM(B3:M3)")
            check.close()

    def test_com_telefonia_total_de_chamadas_nao_substitui_crm(self):
        with TemporaryDirectory() as temp:
            caminho = Path(temp) / "modelo.xlsx"
            self._criar_modelo(caminho)
            updates, _avisos = _mensais_telefone_aba(
                caminho,
                "Indicadores Mensais",
                criar_selecao("Benemed"),
                "Setembro",
                {"ATENDIMENTO": {"recebidas": 55}},
            )
            por_celula = {celula: valor for aba, celula, valor in updates
                          if aba == "Indicadores Mensais"}
            self.assertEqual(por_celula["J2"], 55)
            self.assertNotIn("J3", por_celula)


if __name__ == "__main__":
    unittest.main()
