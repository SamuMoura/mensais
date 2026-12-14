"""Colunas de valor PNE da base nos modelos com 2 e com 4 colunas de valor."""
import hashlib
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

import mapeamento as m
import relatorio_resumido as rr
from filtro import criar_selecao
from gravacao import gravar
from tests import test_relatorio_resumido as resumido
from tests.test_processamento import CAB_ORIGEM, criar_origem, criar_relatorio

SELECAO = criar_selecao("CLIENTE A")
PNE = ("Valor particular - PNE", "Valor RMS - PNE")
# (particular, RMS, particular PNE, RMS PNE) -> (particular, RMS) no modelo de 2 colunas
CASOS = (
    ((100, 80, 150, 120), (150, 120)),
    ((100, 80, None, None), (100, 80)),
    ((None, None, 150, 120), (150, 120)),
    ((None, None, None, None), (None, None)),
    ((100, 80, 0, 0), (0, 0)),          # zero conta como preenchido
    ((100, 80, "  ", "  "), (100, 80)),
    ((100, 80, 150, None), (150, 80)),  # cada par é decidido separadamente
)


def _hash(caminho):
    return hashlib.sha256(Path(caminho).read_bytes()).hexdigest()


class _Base(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)
        self.base = self.dir / "base.xlsx"
        self.modelo = self.dir / "modelo.xlsx"
        self.saida = self.dir / "saida.xlsx"

    def tearDown(self):
        self._tmp.cleanup()


class TestMensal(_Base):
    def _gravar(self, linhas, *, cab_pne=PNE, modelo_pne=(), cab_rede="Valor Rede Mais"):
        criar_origem(self.base)
        wb = load_workbook(self.base)
        del wb["AGENDAMENTOS"]
        ws = wb.create_sheet("AGENDAMENTOS")
        ws.append(["Data Criação", "Data Envio Ao Cliente"]
                  + [cab_rede if c == "Valor Rede Mais" else c for c in CAB_ORIGEM[1:]]
                  + list(cab_pne))
        for linha in linhas:
            ws.append([datetime(2026, 9, 30), None, "APP", "PLANO A", "BIA", 12345678901,
                       "Titular", "CASCAVEL", "PR", "ORÇAMENTO DE CONSULTA", None, "ORTOPEDIA",
                       None, linha[0], linha[1], "CLIENTE A", "PLANO A", *linha[2:]])
        wb.save(self.base)
        wb.close()
        criar_relatorio(self.modelo)
        if modelo_pne:
            wb = load_workbook(self.modelo)
            ws = wb["Detalhes Agendamento"]
            for i, nome in enumerate(modelo_pne):
                ws.cell(4, 16 + i, nome)
            tabela = ws.tables["TabelaAg"]
            del ws.tables["TabelaAg"]
            tabela.ref = f"B4:{ws.cell(4, 15 + len(modelo_pne)).column_letter}5"
            tabela.tableColumns = []
            tabela.autoFilter = None
            ws.add_table(tabela)
            wb.save(self.modelo)
            wb.close()
        antes = (_hash(self.base), _hash(self.modelo))
        resultado = gravar(str(self.modelo), str(self.base), str(self.saida), selecao=SELECAO)
        self.assertEqual((_hash(self.base), _hash(self.modelo)), antes)
        wb = load_workbook(self.saida)
        try:
            ws = wb["Detalhes Agendamento"]
            colunas = {c.value: c.column for c in ws[4] if c.value}
            nomes = ("Valor Particular", "Valor E+", *modelo_pne)
            return resultado, [tuple(ws.cell(5 + i, colunas[n]).value for n in nomes)
                               for i in range(len(linhas))]
        finally:
            wb.close()

    def test_modelo_de_2_colunas_usa_o_pne_quando_preenchido(self):
        resultado, gravados = self._gravar([base for base, _ in CASOS])
        self.assertEqual(gravados, [esperado for _, esperado in CASOS])
        # A prévia da simulação mostra os mesmos valores que vão para o arquivo.
        i = m.COLUNAS_AGENDAMENTO.index("Valor Particular")
        self.assertEqual([tuple(linha.valores[i:i + 2]) for linha in resultado.agendamentos],
                         gravados)

    def test_base_sem_colunas_pne_nao_muda_nem_avisa(self):
        resultado, gravados = self._gravar([(100, 80), (None, None)], cab_pne=())
        self.assertEqual(gravados, [(100, 80), (None, None)])
        self.assertFalse([a for a in resultado.avisos if "pne" in str(a).casefold()])

    def test_cabecalhos_pne_com_variacao(self):
        for cab in (("valor particular – pne", "VALOR  RMS – PNE"),
                    ("Vlr Particular- (PNE)", "Vlr Rms - (PN E)"),
                    ("Valor Particular - (PNE)", "Valor Redemais - (PNE)")):
            with self.subTest(cab=cab):
                self.saida.unlink(missing_ok=True)
                self.assertEqual(self._gravar([(100, 80, 150, 120)], cab_pne=cab)[1],
                                 [(150, 120)])

    def test_base_com_cabecalho_valor_rms(self):
        self.assertEqual(self._gravar([(100, 80, None, None)], cab_rede="Valor RMS")[1],
                         [(100, 80)])

    def test_modelo_de_4_colunas_grava_cada_coluna_na_sua(self):
        for nomes in (PNE, ("Vlr Particular - (PNE)", "Vlr Rms - (PN E)")):
            with self.subTest(nomes=nomes):
                self.saida.unlink(missing_ok=True)
                linhas = [(100, 80, 150, 120), (100, 80, None, None), (None, None, 150, 0)]
                self.assertEqual(self._gravar(linhas, modelo_pne=nomes)[1], linhas)

    def test_modelo_de_4_colunas_com_base_de_2(self):
        self.assertEqual(self._gravar([(100, 80)], cab_pne=(), modelo_pne=PNE)[1],
                         [(100, 80, None, None)])


class TestResumido(_Base):
    def _gravar(self, linhas, *, cab_pne=PNE, modelo_pne=()):
        resumido.criar_base_abas(self.base)
        wb = load_workbook(self.base)
        ws = wb["AGENDAMENTO"]
        ws.delete_rows(1, ws.max_row)
        for coluna, nome in enumerate(
                (*resumido.CABECALHO_BASE, "Valor Particular", "Valor RMS", *cab_pne), 1):
            ws.cell(1, coluna, nome)
        for i, linha in enumerate(linhas):
            registro = resumido._linha(10 + i, 4, "CLIENTE A", "Consulta")
            for coluna, valor in enumerate((*registro, *linha), 1):
                ws.cell(2 + i, coluna, valor)
        wb.save(self.base)
        wb.close()
        resumido.criar_modelo(self.modelo)
        if modelo_pne:
            wb = load_workbook(self.modelo)
            for i, nome in enumerate(modelo_pne):
                wb["AGENDAMENTO"].cell(1, len(rr.AGENDAMENTO_COLUNAS) + 1 + i, nome)
            wb.save(self.modelo)
            wb.close()
        antes = (_hash(self.base), _hash(self.modelo))
        rr.gravar_relatorio_resumido(self.base, self.modelo, self.saida, ["CLIENTE A"])
        self.assertEqual((_hash(self.base), _hash(self.modelo)), antes)
        wb = load_workbook(self.saida)
        try:
            ws = wb["AGENDAMENTO"]
            colunas = {c.value: c.column for c in ws[1]}
            nomes = ("Valor Particular - (Confirmado)", "Valor Redemais - (Confirmado)",
                     *modelo_pne)
            return [tuple(ws.cell(2 + i, colunas[n]).value for n in nomes)
                    for i in range(len(linhas))]
        finally:
            wb.close()

    def test_modelo_de_2_colunas_usa_o_pne_quando_preenchido(self):
        self.assertEqual(self._gravar([base for base, _ in CASOS]),
                         [esperado for _, esperado in CASOS])

    def test_base_sem_colunas_pne_nao_muda(self):
        self.assertEqual(self._gravar([(100, 80)], cab_pne=()), [(100, 80)])

    def test_modelo_de_4_colunas(self):
        linhas = [(100, 80, 150, 120), (None, None, 150, 0)]
        self.assertEqual(self._gravar(linhas, modelo_pne=PNE), linhas)

    def test_modelo_de_4_colunas_com_base_de_2(self):
        self.assertEqual(self._gravar([(100, 80)], cab_pne=(), modelo_pne=PNE),
                         [(100, 80, None, None)])


if __name__ == "__main__":
    unittest.main()
