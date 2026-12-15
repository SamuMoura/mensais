from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest

from openpyxl import Workbook

from bases_nps import (
    _cabecalho_destino,
    _linhas_existentes,
    _localizar_resumo,
    _token_bloco,
    simular_nps,
)
from filtro import criar_selecao
from validacao import ErroValidacao


class TestCSATManual(unittest.TestCase):
    def test_nao_atualiza_resumo_csat_automaticamente(self):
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
            }

            updates, avisos, _conflitos = _localizar_resumo(
                caminho, selecao, (2026, 9), metricas, None, 12, bloco
            )

            celulas = {celula for aba, celula, _ in updates if aba == "NPS e CSAT"}
            self.assertIn("J8", celulas)  # NPS específico segue automático.
            self.assertTrue(celulas.isdisjoint({"J9", "J10", "J11", "J12"}))
            self.assertTrue(any("CSAT" in aviso and "manual" in aviso for aviso in avisos))
            wb.close()


    def test_csat_obsoleto_nao_e_calculado(self):
        """T5.5: sem média de CSAT nem Satisfação Telemedicina calculada."""
        with TemporaryDirectory() as temp:
            base = Path(temp) / "nps.xlsx"
            modelo = Path(temp) / "cardif.xlsx"
            TestCardifPlanoNps._criar_base(base)
            TestCardifPlanoNps._criar_modelo(modelo)
            resultado = simular_nps(modelo, base, criar_selecao("Cardif", "BRB"))
        campos = resultado.registros[0].campos
        self.assertEqual((campos["csat_atendimento"], campos["csat_credenciado"]), (5, 4))
        self.assertIsNone(campos["csat_telemedicina"])
        self.assertFalse(any(chave.startswith("csat") for chave in resultado.metricas))
        self.assertFalse(any("CSAT será exibido em branco" in a for a in resultado.avisos))


class TestCardifPlanoNps(unittest.TestCase):
    @staticmethod
    def _criar_base(caminho):
        wb = Workbook()
        ws = wb.active
        ws.title = "Base"
        ws.append([
            "Data da Pesquisa", "Cliente", "Contrato", "Plano", "NPS",
            "Atendimento (1-5)", "Credenciado (1-5)",
        ])
        ws.append([datetime(2026, 9, 2), "CARDIF", "CONTRATO COMUM", "BRB", 10, 5, 4])
        ws.append([datetime(2026, 9, 3), "CARDIF", "CONTRATO COMUM", "NEON", 6, 4, 5])
        ws.append([datetime(2026, 9, 4), "CARDIF", "CONTRATO COMUM", "MAGALU", 8, 3, 4])
        wb.save(caminho)
        wb.close()

    @staticmethod
    def _criar_modelo(caminho):
        wb = Workbook()
        ws = wb.active
        ws.title = "NPS e CSAT"
        labels = (
            "Promotores", "Neutros", "Detratores", "NPS",
            "Qtde. de pesquisas realizadas", "Qtde. de pesquisas respondidas",
            "% de aderência das respostas",
        )
        months = ["Indicadores", "Janeiro", "Fevereiro", "Março", "Abril",
                  "Maio", "Junho", "Julho", "Agosto", "Setembro",
                  "Outubro", "Novembro", "Dezembro", "Anual"]
        for title in ("Pesquisa de NPS - Mensal", "Pesquisa de NPS - Cardif"):
            ws.append([title])
            ws.append([])
            ws.append(months)
            for label in labels:
                ws.append([label])
            if title != "Pesquisa de NPS - Cardif":
                ws.append([])
        detalhe = wb.create_sheet("Base NPS e CSAT")
        detalhe.append([
            "Data Pesquisa", "Cliente", "Contrato", "Plano", "Nota NPS",
            "Satisfação Atendimento", "Satisfação Credenciado",
        ])
        wb.save(caminho)
        wb.close()

    def test_separa_as_pesquisas_pelo_plano_em_vez_do_contrato(self):
        with TemporaryDirectory() as temp:
            base = Path(temp) / "nps.xlsx"
            modelo = Path(temp) / "cardif.xlsx"
            self._criar_base(base)
            self._criar_modelo(modelo)

            for grupo in ("BRB", "NEON", "MAGALU"):
                with self.subTest(grupo=grupo):
                    selecao = criar_selecao("Cardif", grupo)
                    resultado = simular_nps(modelo, base, selecao)
                    self.assertEqual(_token_bloco(selecao), "cardif")
                    self.assertEqual(len(resultado.registros), 1)
                    self.assertEqual(resultado.registros[0].campos["plano"], grupo)
                    self.assertTrue(resultado.updates_resumo)
                    self.assertTrue(any(
                        aba == "NPS e CSAT" and celula == "J18"
                        for aba, celula, _ in resultado.updates_resumo
                    ))
                    self.assertFalse(any(
                        aba == "NPS e CSAT" and celula == "J7"
                        for aba, celula, _ in resultado.updates_resumo
                    ))
                    self.assertNotIn(
                        "por regra vigente, a Pesquisa de NPS - Cardif permanece em branco",
                        " ".join(resultado.avisos),
                    )

    def test_delimita_substituicao_por_plano_e_bloqueia_sem_plano_no_destino(self):
        with TemporaryDirectory() as temp:
            destino = Path(temp) / "base-nps.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "Base NPS e CSAT"
            ws.append(["Data Pesquisa", "Cliente", "Contrato", "Plano", "Nota NPS"])
            ws.append([datetime(2026, 9, 2), "CARDIF", "CONTRATO COMUM", "NEON", 6])
            ws.append([datetime(2026, 9, 3), "CARDIF", "CONTRATO COMUM", "MAGALU", 8])
            wb.save(destino)
            wb.close()

            info, dataframe = _cabecalho_destino(destino)
            rows, _ = _linhas_existentes(
                dataframe, info, (2026, 9), criar_selecao("Cardif", "NEON")
            )
            self.assertEqual(rows, (2,))

            # Um detalhe sem coluna Plano não permite separar grupos Cardif.
            info.colunas.pop("Plano")
            with self.assertRaisesRegex(ErroValidacao, "não guarda a coluna Plano"):
                _linhas_existentes(
                    dataframe, info, (2026, 9), criar_selecao("Cardif", "NEON")
                )


if __name__ == "__main__":
    unittest.main()
