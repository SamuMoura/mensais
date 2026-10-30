from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest

from openpyxl import Workbook

from bases_nps import FormulaPlanejada, _localizar_resumo


class TestSatisfacaoTelemedicina(unittest.TestCase):
    def test_grava_media_das_duas_notas_na_linha_existente(self):
        with TemporaryDirectory() as temp:
            caminho = Path(temp) / "modelo.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "NPS e CSAT"
            ws.append(["MOK — Resumo mensal"])
            ws.append(["Indicadores", "Janeiro", "Fevereiro", "Março", "Abril",
                       "Maio", "Junho", "Julho", "Agosto", "Setembro",
                       "Outubro", "Novembro", "Dezembro", "Anual"])
            for rotulo in (
                "Promotores", "Neutros", "Detratores", "Pesquisas respondidas",
                "Pesquisas tentadas", "NPS", "Satisfação com Atendimento",
                "Satisfação com Rede Credenciada",
                "Satisfação com Telemedicina", "Satisfação Geral",
            ):
                ws.append([rotulo])
            wb.save(caminho)
            selecao = SimpleNamespace(cliente="mok", grupo="")
            bloco = {
                "aba": "NPS e CSAT",
                "header_idx": 1,
                "referencia": {"valor": 100},
                "tentativas": 100,
            }
            metricas = {
                "promotores": 4,
                "neutros": 2,
                "detratores": 1,
                "respondidas": 7,
                "csat_atendimento": 4.0,
                "csat_credenciado": 3.0,
            }

            updates, avisos, _conflitos = _localizar_resumo(
                caminho, selecao, (2026, 9), metricas, None, 12, bloco
            )

            update = next(
                valor for aba, celula, valor in updates
                if aba == "NPS e CSAT" and celula == "J11"
            )
            self.assertIsInstance(update, FormulaPlanejada)
            self.assertEqual(
                update.formula,
                'IF(COUNT(J9,J10)=2,AVERAGE(J9,J10),"")',
            )
            self.assertFalse(avisos)
            wb.close()


if __name__ == "__main__":
    unittest.main()
