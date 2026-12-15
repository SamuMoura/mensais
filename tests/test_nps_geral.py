"""Fase 5: NPS geral a partir dos quadros da aba Consolidado (dados sintéticos)."""
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import Workbook

from bases_nps import _ler_quadros_nps


def criar_consolidado(ws, quadros, inicio=40):
    """Escreve quadros no layout do arquivo de NPS a partir da linha ``inicio``.

    Cada quadro: ``(mes|None, titulo, promotores, neutros|None, detratores,
    nps_na_coluna_das_quantidades)``. Rótulos na coluna H, quantidades em J e
    percentuais em K.
    """
    linha = inicio
    for mes, titulo, p, n, d, nps_em_j in quadros:
        if mes:
            ws.cell(linha, 8, mes)
            linha += 1
        ws.cell(linha, 8, titulo)
        linha += 1
        total = p + (n or 0) + d
        for rotulo, valor in (("Promotores", p), ("Neutros", n), ("Detratores", d)):
            ws.cell(linha, 8, rotulo)
            if valor is not None:
                ws.cell(linha, 10, valor)
                ws.cell(linha, 11, valor / total)
            linha += 1
        ws.cell(linha, 8, "NPS  ")
        ws.cell(linha, 10 if nps_em_j else 11, round(100 * (p - d) / total, 1))
        linha += 2
    return linha


class TestLerQuadrosNps(unittest.TestCase):
    def _arquivo(self, temp, com_consolidado=True):
        caminho = Path(temp) / "nps.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "Base"
        ws.append(["Data da Pesquisa", "Cliente", "Contrato", "NPS"])
        if com_consolidado:
            cons = wb.create_sheet("Consolidado ")
            # Tabela dinâmica acima com os rótulos na horizontal: não é quadro.
            cons.append(["Rótulos de Linha", "Promotores", "Neutros", "Detratores"])
            cons.append(["CLIENTE A", 3, 1, 1])
            cons.append(["Total Geral", 3, 1, 1])
            criar_consolidado(cons, [
                ("Novembro", "Rede Mais Saúde", 120, 7, 11, False),
                ("Novembro", "Santander  - Teleconsulta - Fone + APP", 20, 2, 3, True),
                (None, "Santander  - Presencial", 4, None, 1, False),
            ])
        wb.save(caminho)
        wb.close()
        return caminho

    def test_le_quadros_com_variacoes_de_layout(self):
        with TemporaryDirectory() as temp:
            quadros = _ler_quadros_nps(self._arquivo(temp))
        resumo = [(q["titulo"], q["mes"], q["promotores"], q["neutros"], q["detratores"])
                  for q in quadros]
        self.assertEqual(resumo, [
            ("Rede Mais Saúde", 11, 120, 7, 11),
            ("Santander - Teleconsulta - Fone + APP", 11, 20, 2, 3),
            ("Santander - Presencial", None, 4, 0, 1),
        ])
        self.assertEqual(quadros[0]["linha"], 42)

    def test_sem_consolidado_devolve_lista_vazia(self):
        with TemporaryDirectory() as temp:
            self.assertEqual(_ler_quadros_nps(self._arquivo(temp, False)), [])
        self.assertEqual(_ler_quadros_nps(None), [])


if __name__ == "__main__":
    unittest.main()
