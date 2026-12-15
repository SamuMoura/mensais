"""Fase 5: NPS geral a partir dos quadros da aba Consolidado (dados sintéticos)."""
from datetime import datetime
import hashlib
from pathlib import Path
import shutil
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.table import Table

import bases_adicionais as ba
from bases_nps import (
    _blocos_nps, _classificar_blocos_nps, _ler_quadros_nps, _updates_bloco_geral,
    simular_nps,
)
from filtro import criar_selecao

MESES = ("Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
         "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro")
ROTULOS = ("Promotores", "Neutros", "Detratores", "Qtde. de pesquisas respondidas",
           "Qtde. de tentativas de pesquisas", "NPS", "% de aderência das respostas")
SELECAO = criar_selecao("CLIENTE X")
NOVEMBRO = (2026, 11)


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


def criar_bloco(ws, linha, rotulo, nome_tabela, outubro=None, novembro=None,
                realizadas_nov=None):
    """Bloco mensal como Tabela do Excel: rótulo em B, meses em C:N, Anual em O.

    ``outubro``/``novembro`` são tuplas (P, N, D). Devolve a última linha.
    """
    ws.cell(linha, 2, rotulo)
    for i, mes in enumerate(MESES, 3):
        ws.cell(linha, i, mes)
    ws.cell(linha, 15, "Anual")
    for k, texto in enumerate(ROTULOS, 1):
        ws.cell(linha + k, 2, texto)
    p, n, d, resp, tent, nps, ader = range(linha + 1, linha + 8)
    for coluna, valores in (("L", outubro), ("M", novembro)):
        if valores:
            for r, v in zip((p, n, d), valores):
                ws[f"{coluna}{r}"] = v
    if realizadas_nov is not None:
        ws[f"M{tent}"] = realizadas_nov
    for r in (p, n, d, resp, tent):
        ws[f"O{r}"] = f"=SUM(C{r}:N{r})"
    ws[f"O{nps}"] = f"=AVERAGE(C{nps}:N{nps})"
    ws.add_table(Table(displayName=nome_tabela, ref=f"B{linha}:O{ader}"))
    return ader


def criar_relatorio(caminho, blocos, total_outubro=None):
    """``blocos``: lista de (rótulo, outubro, novembro). Inclui Base NPS e Frequência.

    Com ``total_outubro``, o primeiro bloco e a Frequência têm o mesmo total em
    outubro, para o bloco do cliente ser reconhecido pela regra dos 5%.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "NPS e CSAT"
    linha = 3
    for i, (rotulo, outubro, novembro) in enumerate(blocos, 1):
        if i == 1 and total_outubro:
            ws[f"L{linha + 5}"] = total_outubro  # realizadas do cliente = Frequência
        linha = criar_bloco(ws, linha, rotulo, f"Tabela{i}", outubro, novembro) + 3
    detalhe = wb.create_sheet("Base NPS e CSAT")
    detalhe.append(["Data Pesquisa", "Cliente", "Contrato", "Nota NPS"])
    if total_outubro:
        freq = wb.create_sheet("% Frequência de Uso")
        freq.append(["Categoria", *MESES])
        freq.append(["Total Geral", *([None] * 9), total_outubro])
    wb.save(caminho)
    wb.close()


def criar_base_nps(caminho, quadros):
    """Base com 4 pesquisas do CLIENTE X (2/1/1) e 5 de outro (3/1/1)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Base"
    ws.append(["Data da Pesquisa", "Cliente", "Contrato", "NPS"])
    for nota in (10, 9, 8, 3):
        ws.append([datetime(2026, 11, 5), "CLIENTE X", "CONTRATO X", nota])
    for nota in (10, 10, 7, 0, 9):
        ws.append([datetime(2026, 11, 6), "CLIENTE Y", "CONTRATO Y", nota])
    ws.append([datetime(2026, 11, 7), "CLIENTE Y", "CONTRATO Y", "-"])
    if quadros is not None:
        criar_consolidado(wb.create_sheet("Consolidado"), quadros)
    wb.save(caminho)
    wb.close()


QUADRO_GERAL = ("Novembro", "Rede Mais Saúde", 5, 2, 2, False)


def _hash(caminho):
    return hashlib.sha256(Path(caminho).read_bytes()).hexdigest()


class TestReconhecerBlocoGeral(unittest.TestCase):
    def setUp(self):
        self._temp = TemporaryDirectory()
        self.dir = Path(self._temp.name)

    def tearDown(self):
        self._temp.cleanup()

    def _classificar(self, blocos, quadros=(QUADRO_GERAL,)):
        rel = self.dir / "rel.xlsx"
        nps = self.dir / "nps.xlsx"
        criar_relatorio(rel, blocos)
        criar_base_nps(nps, list(quadros))
        return _classificar_blocos_nps(
            _blocos_nps(rel), SELECAO, NOVEMBRO, _ler_quadros_nps(nps))

    def test_a_rotulo_do_cliente_e_rms_geral_no_cabecalho(self):
        gerais, excluir, avisos = self._classificar([
            ("CLIENTE X", (1, 1, 0), None), ("RMS GERAL", (6, 2, 1), None)])
        self.assertEqual([b["header_idx"] for b in gerais], [12])
        self.assertEqual(excluir, {("NPS e CSAT", 12)})
        self.assertEqual(avisos, [])

    def test_b_sem_rotulo_na_ordem_do_total_geral_e_geral(self):
        gerais, excluir, avisos = self._classificar([("Coluna1", (6, 2, 1), None)])
        self.assertEqual(len(gerais), 1)
        self.assertEqual(excluir, {("NPS e CSAT", 2)})
        self.assertEqual(avisos, [])

    def test_c_sem_rotulo_com_mes_anterior_pequeno_e_do_cliente(self):
        gerais, excluir, avisos = self._classificar([("Coluna1", (1, 0, 0), None)])
        self.assertEqual((gerais, excluir, avisos), ([], set(), []))

    def test_d_sem_rotulo_sem_mes_anterior_numerico_fica_manual(self):
        gerais, excluir, avisos = self._classificar([("Coluna1", None, None)])
        self.assertEqual(gerais, [])
        self.assertEqual(excluir, {("NPS e CSAT", 2)})
        self.assertIn("nenhum mês anterior", avisos[0])

    def test_e_sem_rotulo_com_razao_intermediaria_fica_manual(self):
        # 2 + 1 + 0 = 3 contra 9 do quadro geral: r = 0,33.
        gerais, excluir, avisos = self._classificar([("Coluna1", (2, 1, 0), None)])
        self.assertEqual(gerais, [])
        self.assertEqual(excluir, {("NPS e CSAT", 2)})
        self.assertIn("não indica se ela é do cliente ou geral", avisos[0])

    def test_sem_quadro_geral_mantem_a_escolha_de_sempre(self):
        gerais, excluir, avisos = self._classificar([("Coluna1", (6, 2, 1), None)], quadros=())
        self.assertEqual((gerais, excluir, avisos), ([], set(), []))


class TestGravarBlocoGeral(unittest.TestCase):
    def setUp(self):
        self._temp = TemporaryDirectory()
        self.dir = Path(self._temp.name)
        self.rel = self.dir / "rel.xlsx"
        self.nps = self.dir / "nps.xlsx"

    def tearDown(self):
        self._temp.cleanup()

    def _planejar(self, quadros, novembro_geral=None):
        criar_relatorio(self.rel, [("CLIENTE X", (1, 1, 0), None),
                                   ("RMS GERAL", (6, 2, 1), novembro_geral)])
        criar_base_nps(self.nps, quadros)
        gerais = [b for b in _blocos_nps(self.rel) if b["tipo"] == "geral"]
        return _updates_bloco_geral(gerais, _ler_quadros_nps(self.nps), NOVEMBRO, (5, 2, 2))

    def test_planeja_quadro_e_formulas_sem_mexer_em_realizadas_e_anual(self):
        updates, avisos, conflitos, descricao = self._planejar([QUADRO_GERAL])
        celulas = {coord: valor for _aba, coord, valor in updates}
        self.assertEqual((celulas["M14"], celulas["M15"], celulas["M16"]), (5, 2, 2))
        self.assertEqual(celulas["M17"].formula, "SUM(M14:M16)")
        self.assertEqual(celulas["M19"].formula,
                         'IFERROR(100*(M14-M16)/(M14+M15+M16),"")')
        self.assertEqual(celulas["M20"].formula, 'IFERROR(M17/M18,"")')
        self.assertNotIn("M18", celulas)  # Realizadas: manual
        self.assertFalse(any(c.startswith("O") for c in celulas))  # Anual
        self.assertEqual((avisos, conflitos), ([], []))
        self.assertIn("5/2/2", descricao)

    def test_contagem_da_base_diferente_grava_o_quadro_e_avisa(self):
        updates, avisos, _c, _d = self._planejar([("Novembro", "Rede Mais Saúde", 6, 2, 2, False)])
        self.assertIn(("NPS e CSAT", "M14", 6), updates)
        self.assertIn("6/2/2", avisos[0])
        self.assertIn("5/2/2", avisos[0])

    def test_mes_do_quadro_diferente_nao_grava_o_bloco_geral(self):
        updates, avisos, _c, _d = self._planejar([("Outubro", "Rede Mais Saúde", 5, 2, 2, False)])
        self.assertEqual(updates, [])
        self.assertIn("não foi alterado", avisos[0])

    def test_quadro_sem_mes_assume_a_competencia_e_avisa(self):
        updates, avisos, _c, _d = self._planejar([(None, "Rede Mais Saúde", 5, 2, 2, False)])
        self.assertIn(("NPS e CSAT", "M14", 5), updates)
        self.assertIn("não informa o mês", avisos[0])

    def test_sem_quadro_geral_o_bloco_fica_manual(self):
        updates, avisos, _c, _d = self._planejar([])
        self.assertEqual(updates, [])
        self.assertIn("não tem o quadro 'Rede Mais Saúde'", avisos[0])

    def test_conflito_so_quando_p_n_ou_d_ja_preenchidos(self):
        _u, _a, conflitos, _d = self._planejar([QUADRO_GERAL], novembro_geral=(5, 2, None))
        self.assertEqual(conflitos, ["NPS e CSAT!M14 (bloco geral)",
                                     "NPS e CSAT!M15 (bloco geral)"])

    def test_simula_e_grava_os_dois_blocos(self):
        criar_relatorio(self.rel, [("CLIENTE X", (1, 1, 0), None),
                                   ("RMS GERAL", (6, 2, 1), None)], total_outubro=2)
        criar_base_nps(self.nps, [QUADRO_GERAL])
        hashes = (_hash(self.rel), _hash(self.nps))

        resultado = simular_nps(self.rel, self.nps, SELECAO,
                                frequencia_prevista={"total_geral_por_mes": {11: 40}})
        self.assertFalse(resultado.exige_confirmacao, resultado.conflitos)
        self.assertEqual(len(resultado.registros), 4)
        self.assertIn("5/2/2", resultado.bloco_geral)

        saida = self.dir / "saida.xlsx"
        shutil.copyfile(self.rel, saida)
        ba.aplicar_bases_adicionais(saida, {"nps": resultado}, SimpleNamespace(avisos=[]))

        self.assertEqual((_hash(self.rel), _hash(self.nps)), hashes)
        wb = load_workbook(saida)
        try:
            ws = wb["NPS e CSAT"]
            self.assertEqual([ws[f"M{r}"].value for r in (4, 5, 6)], [2, 1, 1])   # cliente
            self.assertEqual([ws[f"M{r}"].value for r in (14, 15, 16)], [5, 2, 2])  # geral
            self.assertEqual(ws["M17"].value, "=SUM(M14:M16)")
            self.assertIsNone(ws["M18"].value)  # Realizadas do geral
            self.assertEqual(ws["O19"].value, "=AVERAGE(C19:N19)")  # Anual do geral
            self.assertEqual(ws["O14"].value, "=SUM(C14:N14)")
            self.assertEqual(wb["Base NPS e CSAT"].max_row, 5)
        finally:
            wb.close()

    def test_so_bloco_geral_grava_sem_aba_de_detalhe(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "NPS"
        criar_bloco(ws, 3, "Coluna1", "Tabela1", outubro=(6, 2, 1))
        wb.save(self.rel)
        wb.close()
        criar_base_nps(self.nps, [QUADRO_GERAL])
        resultado = simular_nps(self.rel, self.nps, SELECAO)
        self.assertEqual(resultado.registros, [])
        saida = self.dir / "saida.xlsx"
        shutil.copyfile(self.rel, saida)
        ba.aplicar_bases_adicionais(saida, {"nps": resultado}, SimpleNamespace(avisos=[]))
        wb = load_workbook(saida)
        try:
            self.assertEqual([wb["NPS"][f"M{r}"].value for r in (4, 5, 6)], [5, 2, 2])
        finally:
            wb.close()


class TestSantanderSomaDosQuadros(unittest.TestCase):
    """O Santander tem tabela única sem rótulo e quadros próprios na Consolidado."""

    def setUp(self):
        self._temp = TemporaryDirectory()
        self.dir = Path(self._temp.name)
        self.rel = self.dir / "rel.xlsx"
        self.nps = self.dir / "nps.xlsx"
        criar_relatorio(self.rel, [("Coluna1", (1, 1, 1), None)])

    def tearDown(self):
        self._temp.cleanup()

    def _simular(self, quadros):
        wb = Workbook()
        ws = wb.active
        ws.title = "Base"
        ws.append(["Data da Pesquisa", "Cliente", "Contrato", "NPS"])
        for nota in (10, 9, 7, 2):  # Base do Santander: 2/1/1
            ws.append([datetime(2026, 11, 5), "SANTANDER", "CONTRATO S", nota])
        ws.append([datetime(2026, 11, 6), "CLIENTE Y", "CONTRATO Y", 10])
        criar_consolidado(wb.create_sheet("Consolidado"), [QUADRO_GERAL, *quadros])
        wb.save(self.nps)
        wb.close()
        resultado = simular_nps(self.rel, self.nps, criar_selecao("Santander"),
                                frequencia_prevista={"total_geral_por_mes": {11: 40}})
        celulas = {coord: valor for aba, coord, valor in resultado.updates_resumo
                   if aba == "NPS e CSAT"}
        return resultado, celulas

    def test_soma_os_quadros_e_quadro_sem_mes_herda_o_mes(self):
        resultado, celulas = self._simular([
            ("Novembro", "Santander  - Teleconsulta - Fone + APP", 1, 1, 1, True),
            (None, "Santander  - Presencial", 1, None, 0, False),
        ])
        self.assertEqual([celulas[f"M{r}"] for r in (4, 5, 6, 7)], [2, 1, 1, 4])
        self.assertEqual(resultado.bloco_geral, "")  # tabela única é do cliente
        self.assertFalse([a for a in resultado.avisos if "Santander" in a], resultado.avisos)
        self.assertEqual(len(resultado.registros), 4)

    def test_soma_diferente_da_base_grava_a_soma_e_avisa(self):
        resultado, celulas = self._simular([
            ("Novembro", "Santander  - Teleconsulta - Fone + APP", 1, 1, 1, True),
            (None, "Santander  - Presencial", 3, None, 0, False),
        ])
        self.assertEqual([celulas[f"M{r}"] for r in (4, 5, 6, 7)], [4, 1, 1, 6])
        self.assertTrue(any("4/1/1" in a and "2/1/1" in a for a in resultado.avisos))

    def test_sem_quadros_do_santander_usa_a_base_e_avisa(self):
        resultado, celulas = self._simular([])
        self.assertEqual([celulas[f"M{r}"] for r in (4, 5, 6)], [2, 1, 1])
        self.assertTrue(any("não tem quadros do Santander" in a for a in resultado.avisos))

    def test_mes_dos_quadros_diferente_nao_grava_o_bloco(self):
        resultado, celulas = self._simular([
            ("Outubro", "Santander  - Teleconsulta - Fone + APP", 1, 1, 1, True),
        ])
        self.assertEqual(celulas, {})
        self.assertEqual(len(resultado.registros), 4)  # o detalhe segue normal
        self.assertTrue(any("não foi alterado" in a for a in resultado.avisos))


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
