from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest

from openpyxl import Workbook, load_workbook

from bases_adicionais import _cliente_ok, _mensais_telefone_aba
from filtro import criar_selecao
from gravacao import FormulaExcel


class TestPlanosBenemedReclamacoes(unittest.TestCase):
    def test_aceita_planos_benemed_aprovados_sob_cliente_eplus(self):
        selecao = criar_selecao("E+ Saúde", "BENEMED")
        self.assertTrue(_cliente_ok(
            selecao, "E+SAUDE", "PREMIUM SAÚDE MENTAL BM | FAMILIAR"))
        self.assertTrue(_cliente_ok(
            selecao, "BENEMED", "E+SAÚDE INDIVIDUAL | CONCIERGE DE AGENDAMENTO"))

    def test_rejeita_plano_nao_cadastrado_para_benemed(self):
        selecao = criar_selecao("E+ Saúde", "BENEMED")
        self.assertFalse(_cliente_ok(selecao, "E+SAUDE", "PLUGIN | INDIVIDUAL"))


class TestFormulasSlaMok(unittest.TestCase):
    def test_replica_formulas_a_partir_de_tmo_e_preserva_metricas_importadas(self):
        with TemporaryDirectory() as temp:
            caminho = Path(temp) / "mok.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "SLAs Mensal 2026"
            ws.cell(2, 3, "Ligações e Nível de Serviço - Mensal")
            ws.cell(4, 2, "Indicador")
            for col, mes in enumerate(("Janeiro", "Fevereiro", "Março", "Abril", "Maio",
                                       "Junho", "Julho", "Agosto", "Setembro", "Outubro",
                                       "Novembro", "Dezembro"), 3):
                ws.cell(4, col, mes)
            labels = (
                "Chamadas Recebidas", "Chamadas Atendidas", "Chamadas Abandonadas",
                "% de Abandono", "Atendidas <20", "TME", "TMA", "TMO",
                "Nível de Serviço", "NPS", "Satisfação geral", "% Reclamações Registradas",
            )
            for row, label in enumerate(labels, 5):
                ws.cell(row, 2, label)
            ws["J12"] = "=SUM(J10:J11)"
            ws["J13"] = "=J9/J5"
            ws["J14"] = "='NPS e CSAT '!J20"
            ws["J15"] = "='NPS e CSAT '!J30"
            ws["J16"] = "=Reclamações!J9"
            wb.save(caminho)
            wb.close()

            updates, avisos = _mensais_telefone_aba(
                caminho,
                "SLAs Mensal 2026",
                criar_selecao("MOK"),
                "Setembro",
                {"ATENDIMENTO": {
                    "recebidas": 23, "atendidas": 22, "abandonadas": 1,
                    "abandono": 1 / 23, "ate20": 20, "tme": 0.001,
                    "tma": 0.002, "tmo": 0.003,
                }},
            )

            por_celula = {celula: valor for aba, celula, valor in updates
                          if aba == "SLAs Mensal 2026"}
            self.assertEqual(por_celula["K5"], 23)
            self.assertEqual(por_celula["K6"], 22)
            self.assertEqual(por_celula["K7"], 1)
            self.assertIsInstance(por_celula["K12"], FormulaExcel)
            self.assertEqual(str(por_celula["K12"]), "=SUM(K10:K11)")
            self.assertEqual(str(por_celula["K13"]), "=K9/K5")
            self.assertEqual(str(por_celula["K14"]), "='NPS e CSAT '!K20")
            self.assertEqual(str(por_celula["K15"]), "='NPS e CSAT '!K30")
            self.assertEqual(str(por_celula["K16"]), "=Reclamações!K9")
            self.assertFalse(avisos)


if __name__ == "__main__":
    unittest.main()
