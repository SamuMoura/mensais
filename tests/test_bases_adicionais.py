"""Testes de Reclamações, Telefonia e da aplicação das bases adicionais."""
import re
import shutil
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace
from unittest import mock
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook

import bases_adicionais as ba
from filtro import criar_selecao
from processamento import ErroValidacao

MESES = ("Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
         "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro")
SELECAO = criar_selecao("CLIENTE A")


def criar_relatorio(caminho):
    """Modelo com Base Reclamações, resumo Reclamações e Indicadores Mensais."""
    wb = Workbook()
    base = wb.active
    base.title = "Base Reclamações"
    base.append(("Data da Reclamação", "Protocolo", "Usuário", "CPF",
                 "Análise e tratativas", "Procedência"))

    resumo = wb.create_sheet("Reclamações")
    resumo.append(("Indicador", *MESES))
    for rotulo in ("Quantidade de acionamentos", "Quantidade de reclamações",
                   "Reclamações procedentes", "Reclamações improcedentes",
                   "% Reclamações", "% Reclamações procedentes"):
        resumo.append((rotulo,))

    ind = wb.create_sheet("Indicadores Mensais")
    ind.append(("Atendimento Telefônico",))
    ind.append(("Indicador", *MESES))
    for rotulo in ("Chamadas Recebidas", "Chamadas Atendidas", "Chamadas Abandonadas",
                   "% de Abandono", "Atendidas <60 seg", "TME", "TMA", "TMO"):
        ind.append((rotulo,))
    ind.append(())
    ind.append(("Atendimentos totais",))
    wb.save(caminho)
    wb.close()


def criar_reclamacoes(caminho, linhas, *, com_tratativa=False):
    wb = Workbook()
    ws = wb.active
    ws.title = "Reclamações"
    cabecalho = ["Cliente", "Data Criação", "Protocolo", "Usuário", "CPF", "Procedência"]
    if com_tratativa:
        cabecalho.append("Tratativa")
    ws.append(cabecalho)
    for linha in linhas:
        ws.append(linha)
    wb.save(caminho)
    wb.close()


def criar_telefonia(caminho, linhas):
    wb = Workbook()
    ws = wb.active
    ws.title = "Chamadas"
    ws.append(("Data", "Agente", "Status", "Fila", "Conversação"))
    for linha in linhas:
        ws.append(linha)
    wb.save(caminho)
    wb.close()


class _Base(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)
        self.rel = self.dir / "rel.xlsx"
        self.rec = self.dir / "reclamacoes.xlsx"
        self.tel = self.dir / "telefonia.xlsx"
        criar_relatorio(self.rel)

    def tearDown(self):
        self._tmp.cleanup()


class TestReclamacoes(_Base):
    def _simular(self):
        return ba.simular_bases_adicionais(self.rel, self.rec, None, SELECAO)

    def test_coluna_opcional_ausente_gera_aviso(self):
        criar_reclamacoes(self.rec, [
            ("CLIENTE A", datetime(2026, 10, 2), 101, "Pessoa 1", "00000000191", "Procedente"),
        ])
        out = self._simular()
        self.assertEqual(len(out["reclamacoes"]), 1)
        self.assertTrue(any("analise_tratativas" in aviso and "em branco" in aviso
                            for aviso in out["avisos"]), out["avisos"])

    def test_com_todas_as_colunas_nao_ha_aviso_de_campo(self):
        criar_reclamacoes(self.rec, [
            ("CLIENTE A", datetime(2026, 10, 2), 101, "Pessoa 1", "00000000191",
             "Procedente", "Contato realizado"),
        ], com_tratativa=True)
        out = self._simular()
        self.assertFalse(any("em branco" in aviso for aviso in out["avisos"]), out["avisos"])
        self.assertEqual(out["reclamacoes"][0].campos["analise_tratativas"], "Contato realizado")

    def test_filtra_cliente_marca_duplicidade_e_monta_resumo(self):
        criar_reclamacoes(self.rec, [
            ("CLIENTE A", datetime(2026, 10, 2), 101, "Pessoa 1", "00000000191", "Procedente"),
            ("CLIENTE A", datetime(2026, 10, 3), 101, "Pessoa 1", "00000000191", "Improcedente"),
            ("CLIENTE A", datetime(2026, 10, 4), 102, "Pessoa 2", "00000000272", "Improcedente"),
            ("CLIENTE B", datetime(2026, 10, 5), 103, "Pessoa 3", "00000000353", "Procedente"),
        ])
        out = self._simular()
        self.assertEqual(len(out["reclamacoes"]), 3)
        self.assertEqual(out["periodo_reclamacoes"], (2026, 10))
        duplicados = [p for p in out["pendencias"] if "Protocolo duplicado" in p.mensagem]
        self.assertEqual([p.linha_origem for p in duplicados], [3])
        updates = {coord: valor for _aba, coord, valor in out["updates_reclamacoes"]}
        # Outubro é a coluna K; linhas 2..7 do resumo.
        self.assertEqual(updates["K3"], 3)
        self.assertEqual(updates["K4"], 1)
        self.assertEqual(updates["K5"], 2)
        self.assertEqual(updates["K2"], (ba._MARCADOR_TOTAL_FREQUENCIA, 10))
        self.assertEqual(str(updates["K6"]), "K3/K2")
        self.assertEqual(str(updates["K7"]), "(K4/K2)")

    def test_data_ilegivel_vira_pendencia(self):
        criar_reclamacoes(self.rec, [
            ("CLIENTE A", datetime(2026, 10, 2), 101, "Pessoa 1", "00000000191", "Procedente"),
            ("CLIENTE A", "sem data", 102, "Pessoa 2", "00000000272", "Procedente"),
        ])
        out = self._simular()
        self.assertEqual(len(out["reclamacoes"]), 1)
        self.assertTrue(any("Data de criação ausente" in p.mensagem for p in out["pendencias"]))

    def test_mais_de_um_mes_e_recusado(self):
        criar_reclamacoes(self.rec, [
            ("CLIENTE A", datetime(2026, 10, 2), 101, "Pessoa 1", "00000000191", "Procedente"),
            ("CLIENTE B", datetime(2026, 11, 2), 102, "Pessoa 2", "00000000272", "Procedente"),
        ])
        with self.assertRaises(ErroValidacao) as ctx:
            self._simular()
        self.assertIn("mais de um mês", ctx.exception.erros[0])

    def test_modelo_sem_aba_resumo_gera_aviso(self):
        wb = load_workbook(self.rel)
        del wb["Reclamações"]
        wb.save(self.rel)
        wb.close()
        criar_reclamacoes(self.rec, [
            ("CLIENTE A", datetime(2026, 10, 2), 101, "Pessoa 1", "00000000191", "Procedente"),
        ])
        out = self._simular()
        self.assertEqual(out["updates_reclamacoes"], [])
        self.assertTrue(any("aba mensal 'Reclamações'" in aviso for aviso in out["avisos"]))


class TestTelefonia(_Base):
    def test_calcula_indicadores_do_mes(self):
        criar_telefonia(self.tel, [
            (datetime(2026, 10, 1), "Agente 1", "Atendida", "00:00:10", "00:02:00"),
            (datetime(2026, 10, 2), "Agente 1", "Atendida", "00:01:30", "00:04:00"),
            (datetime(2026, 10, 3), "Agente 2", "Abandonada", "00:00:50", None),
            (datetime(2026, 10, 4), "Agente 2", "Não tabulado", "00:00:05", "00:01:00"),
            (None, "Agente 2", "Atendida", "00:00:05", "00:01:00"),
        ])
        valores, updates, avisos = ba._telefonia(self.tel, self.rel, SELECAO)
        atendimento = valores["ATENDIMENTO"]
        self.assertEqual(atendimento["recebidas"], 3)
        self.assertEqual(atendimento["atendidas"], 2)
        self.assertEqual(atendimento["abandonadas"], 1)
        self.assertAlmostEqual(atendimento["abandono"], 1 / 3)
        self.assertEqual(atendimento["ate60"], 1)
        self.assertAlmostEqual(atendimento["tme"] * 86400, 50)
        self.assertAlmostEqual(atendimento["tma"] * 86400, 180)
        self.assertAlmostEqual(atendimento["tmo"] * 86400, 230)

        por_coord = {coord: valor for aba, coord, valor in updates
                     if aba == "Indicadores Mensais"}
        # Outubro = coluna K; Chamadas Recebidas na linha 3.
        self.assertEqual(por_coord["K3"], 3)
        self.assertEqual(por_coord["K4"], 2)
        self.assertEqual(por_coord["K5"], 1)
        self.assertEqual(por_coord["K12"], 3)  # Atendimentos totais
        self.assertTrue(any("Conversação (1)" in aviso for aviso in avisos), avisos)

    def test_mais_de_um_mes_e_recusado(self):
        criar_telefonia(self.tel, [
            (datetime(2026, 10, 1), "Agente 1", "Atendida", "00:00:10", "00:02:00"),
            (datetime(2026, 11, 1), "Agente 1", "Atendida", "00:00:10", "00:02:00"),
        ])
        with self.assertRaises(ErroValidacao):
            ba._telefonia(self.tel, self.rel, SELECAO)

    def test_sem_chamadas_elegiveis(self):
        criar_telefonia(self.tel, [
            (datetime(2026, 10, 1), "Agente 1", "Não tabulado", "00:00:10", "00:02:00"),
        ])
        valores, updates, avisos = ba._telefonia(self.tel, self.rel, SELECAO)
        self.assertEqual((valores, updates), ({}, []))
        self.assertIn("não há chamadas elegíveis", avisos[0])

    def _simular_clientes(self, clientes, selecao=SELECAO, meses=None):
        wb = Workbook()
        ws = wb.active
        ws.append(("Data", "Cliente", "Agente", "Status", "Fila", "Conversação"))
        for i, cliente in enumerate(clientes):
            ws.append((datetime(2026, meses[i] if meses else 10, 1), cliente, "Agente 1",
                       "Atendida", "00:00:10", "00:02:00"))
        wb.save(self.tel)
        wb.close()
        return ba._telefonia(self.tel, self.rel, selecao)

    def test_filtra_chamadas_de_outros_clientes(self):
        # A chamada do outro cliente, de outro mês, também não bloqueia a base.
        valores, updates, avisos = self._simular_clientes(
            ["Cliente A", " CLIENTE  A ", "CLIENTE B", None], meses=[10, 10, 11, 10])
        self.assertEqual(valores["ATENDIMENTO"]["recebidas"], 2)
        self.assertIn(("Indicadores Mensais", "K3", 2), [tuple(u) for u in updates])
        self.assertIn("1 chamada(s) de outro(s) cliente(s)", avisos[0])
        self.assertIn("CLIENTE B", avisos[0])
        self.assertIn("1 chamada(s) sem Cliente", avisos[1])

    def test_base_so_de_outro_cliente_nao_atualiza_indicadores(self):
        valores, updates, avisos = self._simular_clientes(["CLIENTE B", None])
        self.assertEqual((valores, updates), ({}, []))
        self.assertIn("nenhuma chamada é do cliente", avisos[0])

    def test_chamadas_sem_cliente_entram_quando_nao_ha_outro_cliente(self):
        for clientes in (["CLIENTE A", None], [None, None]):
            valores, _updates, avisos = self._simular_clientes(clientes)
            self.assertEqual(valores["ATENDIMENTO"]["recebidas"], 2)
            self.assertFalse(any("Cliente" in aviso for aviso in avisos), avisos)

    def test_nomes_aceitos_do_cliente_na_telefonia(self):
        casos = (
            ("MOK", "", "MOK DO BRASIL LTDA", True),
            ("CARDIF", "NEON", "CARDIF SEGUROS", True),
            ("CARDIF", "NEON", "Cardif - Fatura Protegida Neon", True),
            ("CARDIF", "BRB", "Cardif - Fatura Protegida Neon", False),
            ("E+SAUDE", "77MED", "E+ Saúde", True),
            ("E+SAUDE", "77MED", "77MED", True),
            ("E+SAUDE", "BENEMED", "Benemed", True),
            ("E+SAUDE", "77MED", "Benemed", False),
            ("E+SAUDE", "77MED", "CARDIF", False),
        )
        for cliente, grupo, nome, esperado in casos:
            with self.subTest(cliente=cliente, grupo=grupo, nome=nome):
                self.assertEqual(
                    ba._cliente_telefonia_ok(criar_selecao(cliente, grupo), nome), esperado)

    def test_conversao_de_duracoes_e_abandono(self):
        self.assertEqual(ba._segundos("01:02:03"), 3723)
        self.assertEqual(ba._segundos("02:30"), 150)
        self.assertEqual(ba._segundos("12,5"), 12.5)
        self.assertEqual(ba._segundos(0.5), 43200)
        self.assertIsNone(ba._segundos("abc"))
        self.assertTrue(ba._indicador_abandono("Sim"))
        self.assertFalse(ba._indicador_abandono("atendida"))
        self.assertTrue(ba._indicador_abandono("Chamada abandonada pelo cliente"))
        self.assertIsNone(ba._indicador_abandono("talvez"))


def _celulas_da_aba(caminho, nome_aba):
    """Devolve as linhas (número, [coordenadas]) na ordem do XML da aba."""
    with ZipFile(caminho) as z:
        workbook = z.read("xl/workbook.xml").decode()
        rels = z.read("xl/_rels/workbook.xml.rels").decode()
        rid = re.search(rf'name="{re.escape(nome_aba)}"[^>]*r:id="(rId\d+)"', workbook).group(1)
        alvo = re.search(rf'Id="{rid}"[^>]*Target="/?(?:xl/)?([^"]+)"', rels)
        if alvo is None:
            alvo = re.search(rf'Target="/?(?:xl/)?([^"]+)"[^>]*Id="{rid}"', rels)
        xml = z.read("xl/" + alvo.group(1)).decode()
    linhas = []
    for numero, conteudo in re.findall(r'<row[^>]*r="(\d+)"[^>]*>(.*?)</row>', xml, re.S):
        linhas.append((int(numero), re.findall(r'<c[^>]*r="([A-Z]+\d+)"', conteudo)))
    return linhas


class TestAplicarBasesAdicionais(_Base):
    def setUp(self):
        super().setUp()
        self.saida = self.dir / "saida.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "Indicadores Mensais"
        ws["A2"] = "rótulo"
        ws["C2"] = "fim"
        ws["A4"] = "linha 4"
        ws["A6"] = "linha 6"
        wb.save(self.saida)
        wb.close()
        self.resultado = SimpleNamespace(
            frequencia={"total_geral_por_mes": {10: 40}}, atendimentos=[], online=[], avisos=[])

    def test_celula_inexistente_e_criada_na_ordem_da_linha_e_da_coluna(self):
        adicional = {"updates_telefonia": [
            ("Indicadores Mensais", "B2", 7),
            ("Indicadores Mensais", "B5", 9),
            ("Indicadores Mensais", "A1", "topo"),
        ]}
        ba.aplicar_bases_adicionais(self.saida, adicional, self.resultado)

        linhas = _celulas_da_aba(self.saida, "Indicadores Mensais")
        self.assertEqual([numero for numero, _ in linhas], [1, 2, 4, 5, 6])
        self.assertEqual(dict(linhas)[2], ["A2", "B2", "C2"])
        wb = load_workbook(self.saida)
        try:
            ws = wb["Indicadores Mensais"]
            self.assertEqual((ws["A1"].value, ws["B2"].value, ws["B5"].value), ("topo", 7, 9))
            self.assertEqual(ws["C2"].value, "fim")
        finally:
            wb.close()

    def test_aba_e_lida_uma_unica_vez_para_varias_celulas(self):
        import gravacao
        updates = [("Indicadores Mensais", f"{letra}{linha}", linha)
                   for linha in range(1, 11) for letra in "BDE"]
        with mock.patch.object(gravacao, "_xml_serializar",
                               wraps=gravacao._xml_serializar) as serializar:
            ba.aplicar_bases_adicionais(
                self.saida, {"updates_telefonia": updates}, self.resultado)
        self.assertEqual(serializar.call_count, 1)
        self.assertEqual([n for n, _ in _celulas_da_aba(self.saida, "Indicadores Mensais")],
                         list(range(1, 11)))

    def test_marcador_usa_total_da_frequencia_ou_contagem_de_registros(self):
        adicional = {"updates_reclamacoes": [
            ("Indicadores Mensais", "B4", (ba._MARCADOR_TOTAL_FREQUENCIA, 10)),
            ("Indicadores Mensais", "B6", (ba._MARCADOR_TOTAL_FREQUENCIA, 11)),
        ]}
        self.resultado.atendimentos = [
            SimpleNamespace(campos={"data": datetime(2026, 11, dia)}) for dia in (1, 2)]
        self.resultado.online = [SimpleNamespace(campos={"data": datetime(2026, 10, 1)})]
        ba.aplicar_bases_adicionais(self.saida, adicional, self.resultado)
        wb = load_workbook(self.saida)
        try:
            ws = wb["Indicadores Mensais"]
            self.assertEqual(ws["B4"].value, 40)
            self.assertEqual(ws["B6"].value, 2)
        finally:
            wb.close()

    def test_aba_inexistente_nao_publica_alteracao(self):
        antes = self.saida.read_bytes()
        with self.assertRaisesRegex(ValueError, "não foi localizada"):
            ba.aplicar_bases_adicionais(
                self.saida, {"updates_telefonia": [("Outra", "A1", 1)]}, self.resultado)
        self.assertEqual(self.saida.read_bytes(), antes)

    def test_base_alterada_apos_simulacao_e_bloqueada(self):
        criar_reclamacoes(self.rec, [
            ("CLIENTE A", datetime(2026, 10, 2), 101, "Pessoa 1", "00000000191", "Procedente"),
        ])
        out = ba.simular_bases_adicionais(self.rel, self.rec, None, SELECAO)
        out["paths"] = (self.rec, None, None)
        criar_reclamacoes(self.rec, [
            ("CLIENTE A", datetime(2026, 10, 3), 999, "Pessoa 9", "00000000191", "Procedente"),
        ])
        with self.assertRaises(ErroValidacao):
            ba.aplicar_bases_adicionais(self.saida, out, self.resultado)

    def test_grava_reclamacoes_na_base_e_no_resumo(self):
        criar_reclamacoes(self.rec, [
            ("CLIENTE A", datetime(2026, 10, 2), 101, "Pessoa 1", "00000000191", "Procedente"),
            ("CLIENTE A", datetime(2026, 10, 4), 102, "Pessoa 2", "00000000272", "Improcedente"),
        ])
        out = ba.simular_bases_adicionais(self.rel, self.rec, None, SELECAO)
        out["paths"] = (self.rec, None, None)
        shutil.copyfile(self.rel, self.saida)

        ba.aplicar_bases_adicionais(self.saida, out, self.resultado)

        wb = load_workbook(self.saida)
        try:
            base = wb["Base Reclamações"]
            self.assertEqual(base["A2"].value, datetime(2026, 10, 2))
            self.assertEqual(base["B3"].value, 102)
            self.assertEqual(base["F2"].value, "Procedente")
            resumo = wb["Reclamações"]
            self.assertEqual(resumo["K2"].value, 40)
            self.assertEqual(resumo["K3"].value, 2)
            self.assertEqual(resumo["K6"].value, "=K3/K2")
        finally:
            wb.close()


if __name__ == "__main__":
    unittest.main()
