"""Testes do Relatório Resumido com planilhas sintéticas."""
import hashlib
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

import relatorio_resumido as rr

CABECALHO_BASE = (
    "Protocolo", "Data Criação", "Canal Contato", "Cliente", "Cliente Contrato",
    "Plano", "Nome", "CPF", "Tipo Solicitação", "Status",
)


def _hash(caminho):
    return hashlib.sha256(Path(caminho).read_bytes()).hexdigest()


def _linha(protocolo, dia, cliente, tipo="Dúvidas", status="Finalizado", mes=10):
    return (protocolo, datetime(2026, mes, dia), "Telefone", cliente, "CONTRATO X",
            "PLANO Y", "Pessoa Teste", "00000000191", tipo, status)


def criar_base_abas(caminho, *, sem_aba=None, status_real=None, mes_extra=False):
    """Base homologada: uma aba por origem e, opcionalmente, STATUS REAL."""
    wb = Workbook()
    wb.remove(wb.active)
    abas = {
        "ACIONAMENTO": [_linha(1, 1, "CLIENTE A"), _linha(2, 2, "CLIENTE B")],
        "CONTATO ATIVO E COBRANÇA": [_linha(3, 3, "CLIENTE A", "Contato Ativo")],
        "AGENDAMENTO": [_linha(4, 4, "CLIENTE A", "Consulta", "Pendente"),
                        _linha(5, 5, "CLIENTE B", "Exame", "Pendente")],
        "TELESSAÚDE": [_linha(6, 6, "CLIENTE A", "Consulta Telesaúde")],
    }
    if mes_extra:
        abas["ACIONAMENTO"].append(_linha(7, 7, "CLIENTE A", mes=11))
    for nome, linhas in abas.items():
        if nome == sem_aba:
            continue
        ws = wb.create_sheet(nome)
        ws.append(CABECALHO_BASE)
        for linha in linhas:
            ws.append(linha)
    if status_real is not None:
        ws = wb.create_sheet("AGENDAMENTO STATUS REAL")
        ws.append(CABECALHO_BASE)
        for linha in status_real:
            ws.append(linha)
    wb.save(caminho)
    wb.close()


COLUNAS_DATA = {"Data", "Data Criação", "Data Finalização", "Data Envio Ao Cliente",
                "Data - (Confirmada)", "Data Adesão"}


def criar_modelo(caminho, *, sem_aba=None, cabecalho_incompleto=None,
                 formato_data="DD/MM/YYYY"):
    """Modelo canônico com uma linha antiga em cada aba (deve ser substituída)."""
    wb = Workbook()
    wb.remove(wb.active)
    for destino, colunas in rr.DESTINOS.items():
        if destino == sem_aba:
            continue
        ws = wb.create_sheet(destino)
        cabecalhos = list(colunas)
        if destino == cabecalho_incompleto:
            cabecalhos = cabecalhos[:-1]
        ws.append(cabecalhos)
        ws.append(["HISTÓRICO ANTIGO"] * len(cabecalhos))
        for coluna, cabecalho in enumerate(cabecalhos, 1):
            if cabecalho in COLUNAS_DATA and formato_data:
                ws.cell(2, coluna).number_format = formato_data
    wb.save(caminho)
    wb.close()


class _Base(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self._tmp.name)
        self.base = self.dir / "base.xlsx"
        self.modelo = self.dir / "modelo.xlsx"
        self.saida = self.dir / "saida.xlsx"

    def tearDown(self):
        self._tmp.cleanup()


class TestValidarArquivos(_Base):
    def test_arquivos_validos(self):
        criar_base_abas(self.base)
        criar_modelo(self.modelo)
        info = rr.validar_arquivos_resumido(self.base, self.modelo)
        self.assertEqual(info["linhas"], 6)
        self.assertEqual(info["clientes"], 2)
        self.assertEqual(info["competencia"], (2026, 10))
        self.assertEqual(len(info["abas_origem"]), 4)

    def test_aba_de_destino_faltando_no_modelo(self):
        criar_base_abas(self.base)
        criar_modelo(self.modelo, sem_aba="AGENDAMENTO")
        with self.assertRaisesRegex(ValueError, "Ausentes: AGENDAMENTO"):
            rr.validar_arquivos_resumido(self.base, self.modelo)

    def test_cabecalho_faltando_no_modelo(self):
        criar_base_abas(self.base)
        criar_modelo(self.modelo, cabecalho_incompleto="TELESSAÚDE")
        with self.assertRaisesRegex(ValueError, "não reconhecidos nas abas: TELESSAÚDE"):
            rr.validar_arquivos_resumido(self.base, self.modelo)

    def test_aba_de_origem_faltando_na_base(self):
        criar_base_abas(self.base, sem_aba="TELESSAÚDE")
        criar_modelo(self.modelo)
        with self.assertRaisesRegex(ValueError, "abas de origem ausentes: telessaude"):
            rr.validar_arquivos_resumido(self.base, self.modelo)

    def test_base_com_duas_competencias_e_recusada(self):
        criar_base_abas(self.base, mes_extra=True)
        criar_modelo(self.modelo)
        with self.assertRaisesRegex(ValueError, "mais de uma competência"):
            rr.validar_arquivos_resumido(self.base, self.modelo)

    def test_base_e_modelo_iguais_sao_recusados(self):
        criar_base_abas(self.base)
        with self.assertRaisesRegex(ValueError, "arquivos diferentes"):
            rr.validar_arquivos_resumido(self.base, self.base)

    def test_arquivo_inexistente(self):
        criar_modelo(self.modelo)
        with self.assertRaisesRegex(ValueError, "Base consolidada não encontrada"):
            rr.validar_arquivos_resumido(self.dir / "nao-existe.xlsx", self.modelo)


class TestClassificacao(unittest.TestCase):
    def _destino(self, **registro):
        return rr._destino_origem(registro)

    def test_aliases_de_origem(self):
        casos = {
            "Atendimentos": "ATENDIMENTO",
            "Detalhes Atendimentos": "ATENDIMENTO",
            "CONTATOS ATIVOS": "CONTATO ATIVO",
            "Agendamentos": "AGENDAMENTO",
            "Teleconsultas": "TELESSAÚDE",
            "Telessaúde": "TELESSAÚDE",
        }
        for origem, esperado in casos.items():
            with self.subTest(origem=origem):
                self.assertEqual(self._destino(origem=origem), esperado)

    def test_fallback_por_tipo_de_solicitacao(self):
        casos = {
            "Contato Ativo": "CONTATO ATIVO",
            "Consulta Telesaúde": "TELESSAÚDE",
            "Consulta Telemedicina": "TELESSAÚDE",
            "Exame": "AGENDAMENTO",
            "Orçamento de Consulta": "AGENDAMENTO",
        }
        for tipo, esperado in casos.items():
            with self.subTest(tipo=tipo):
                self.assertEqual(self._destino(tipo_solicitacao=tipo), esperado)

    def test_sem_origem_segura_vira_pendencia(self):
        resultado = rr.simular_registros([
            {"tipo_solicitacao": "Dúvidas", "cliente": "CLIENTE A"},
            {"origem": "Atendimento", "cliente": None},
            {"origem": "Atendimento", "cliente": "CLIENTE A", "data": "01/10/2026"},
        ])
        self.assertEqual(resultado.total_lido, 3)
        self.assertEqual(resultado.total_saida, 1)
        self.assertEqual([p.linha for p in resultado.pendencias], [2, 3])
        self.assertIn("não identificada", resultado.pendencias[0].mensagem)
        self.assertEqual(resultado.pendencias[1].destino, "ATENDIMENTO")

    def test_linha_de_telessaude_usa_colunas_proprias(self):
        resultado = rr.simular_registros([{
            "origem": "Telessaúde", "cliente": "CLIENTE A", "nome": "Pessoa",
            "cpf": "00000000191", "tipo_solicitacao": "Consulta Telesaúde",
        }])
        linha = resultado.linhas["TELESSAÚDE"][0]
        self.assertEqual(set(linha), set(rr.TELESSAUDE_COLUNAS))
        self.assertEqual(linha["Paciente"], "Pessoa")
        self.assertEqual(linha["CPF Paciente"], "00000000191")

    def test_linha_de_agendamento_tem_colunas_extras(self):
        resultado = rr.simular_registros([{
            "origem": "Agendamento", "cliente": "CLIENTE A", "prestador": "Clínica",
        }])
        linha = resultado.linhas["AGENDAMENTO"][0]
        self.assertTrue(set(rr.AGENDAMENTO_COLUNAS) <= set(linha))
        self.assertEqual(linha["Prestador - (Confirmado)"], "Clínica")

    def test_filtro_de_clientes_vazio_nao_autoriza_todos(self):
        registros = [{"cliente": "CLIENTE A"}, {"cliente": "Cliente B"}]
        self.assertEqual(rr.filtrar_por_clientes(registros, None), [])
        self.assertEqual(rr.filtrar_por_clientes(registros, []), [])
        self.assertEqual(rr.filtrar_por_clientes(registros, ["  "]), [])
        self.assertEqual(rr.filtrar_por_clientes(registros, ["cliente b"]),
                         [{"cliente": "Cliente B"}])

    def test_mapa_de_colunas_e_campos_obrigatorios(self):
        mapa = rr.construir_mapa_colunas(["Data Criação", "Nome Cliente", "Programa", "Plano"])
        self.assertEqual(mapa["data"], 0)
        self.assertEqual(mapa["cliente"], 1)
        self.assertEqual(mapa["contrato"], 2)
        self.assertEqual(rr.validar_mapa(mapa), ["Campo obrigatório ausente na base: status."])

    def test_chave_de_protocolo_normaliza_numeros(self):
        self.assertEqual(rr._chave_protocolo(123.0), "123")
        self.assertEqual(rr._chave_protocolo(" 00123 "), "123")
        self.assertEqual(rr._chave_protocolo("ABC-1"), "abc-1")
        self.assertEqual(rr._chave_protocolo(None), "")


class TestLeituraBase(_Base):
    def test_status_real_atualiza_agendamento_e_acrescenta_exclusivos(self):
        criar_base_abas(self.base, status_real=[
            _linha(4, 4, "CLIENTE A", "Consulta", "Confirmado"),
            _linha(99, 9, "CLIENTE A", "Exame", "Realizado"),
        ])
        registros, abas = rr._ler_registros_base(self.base)
        self.assertIn("AGENDAMENTO STATUS REAL", abas)
        agendamentos = {rr._chave_protocolo(r["protocolo"]): r for r in registros
                        if r["origem"] == "AGENDAMENTO"}
        self.assertEqual(set(agendamentos), {"4", "5", "99"})
        self.assertEqual(agendamentos["4"]["status"], "Confirmado")
        self.assertEqual(agendamentos["5"]["status"], "Pendente")
        self.assertEqual(agendamentos["99"]["status"], "Realizado")

    def test_base_em_aba_unica_usa_coluna_origem(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "Consolidado"
        ws.append(("Origem", *CABECALHO_BASE))
        ws.append(("Atendimentos", *_linha(1, 1, "CLIENTE A")))
        ws.append(("Teleconsultas", *_linha(2, 2, "CLIENTE A")))
        wb.save(self.base)
        wb.close()
        registros, abas = rr._ler_registros_base(self.base)
        self.assertEqual(abas, ("Consolidado",))
        resultado = rr.simular_registros(registros)
        self.assertEqual(len(resultado.linhas["ATENDIMENTO"]), 1)
        self.assertEqual(len(resultado.linhas["TELESSAÚDE"]), 1)
        self.assertEqual(rr.extrair_clientes(self.base), {"cliente a": "CLIENTE A"})


class TestGravar(_Base):
    def test_grava_somente_clientes_selecionados_e_preserva_entradas(self):
        criar_base_abas(self.base)
        criar_modelo(self.modelo)
        antes = (_hash(self.base), _hash(self.modelo))

        resultado = rr.gravar_relatorio_resumido(
            self.base, self.modelo, self.saida, ["cliente a"])

        self.assertEqual((_hash(self.base), _hash(self.modelo)), antes)
        self.assertEqual(resultado.competencia, (2026, 10))
        self.assertEqual({k: len(v) for k, v in resultado.linhas.items()},
                         {"ATENDIMENTO": 1, "CONTATO ATIVO": 1,
                          "AGENDAMENTO": 1, "TELESSAÚDE": 1})
        wb = load_workbook(self.saida)
        try:
            for destino in rr.DESTINOS:
                ws = wb[destino]
                valores = [row for row in ws.iter_rows(min_row=2, values_only=True)
                           if any(v is not None for v in row)]
                self.assertEqual(len(valores), 1, destino)
                self.assertNotIn("HISTÓRICO ANTIGO", valores[0])
                self.assertIn("CLIENTE A", valores[0])
            ws = wb["ATENDIMENTO"]
            self.assertEqual(ws["A2"].value, datetime(2026, 10, 1))
            self.assertTrue(ws["A2"].is_date)
            self.assertEqual(ws.auto_filter.ref, "A1:N2")
            self.assertEqual(wb["AGENDAMENTO"]["S2"].value, "Pendente")
        finally:
            wb.close()

    def test_data_sai_como_data_em_qualquer_formato_do_modelo(self):
        criar_base_abas(self.base)
        for indice, formato in enumerate((None, "@", "0.00", "hh:mm", "DD/MM/YYYY")):
            with self.subTest(formato=formato):
                saida = self.dir / f"saida{indice}.xlsx"
                criar_modelo(self.modelo, formato_data=formato)
                rr.gravar_relatorio_resumido(self.base, self.modelo, saida, ["CLIENTE A"])
                wb = load_workbook(saida)
                try:
                    for destino, dia in (("ATENDIMENTO", 1), ("CONTATO ATIVO", 3),
                                         ("AGENDAMENTO", 4), ("TELESSAÚDE", 6)):
                        celula = wb[destino]["A2"]
                        self.assertEqual(celula.value, datetime(2026, 10, dia))
                        self.assertIn("yy", celula.number_format.lower())
                    self.assertFalse(wb["ATENDIMENTO"]["G2"].is_date)  # CPF
                finally:
                    wb.close()

    def test_data_em_texto_ou_serial_na_base_sai_como_data(self):
        for indice, valor in enumerate(("01/10/2026", "2026-10-01", 46296)):
            with self.subTest(valor=valor):
                criar_base_abas(self.base)
                wb = load_workbook(self.base)
                wb["ACIONAMENTO"]["B2"].value = valor
                wb["ACIONAMENTO"]["B2"].number_format = "General"
                wb.save(self.base)
                wb.close()
                criar_modelo(self.modelo, formato_data=None)
                saida = self.dir / f"saida{indice}.xlsx"
                rr.gravar_relatorio_resumido(self.base, self.modelo, saida, ["CLIENTE A"])
                wb = load_workbook(saida)
                try:
                    self.assertEqual(wb["ATENDIMENTO"]["A2"].value, datetime(2026, 10, 1))
                finally:
                    wb.close()

    def test_texto_que_nao_e_data_e_preservado(self):
        for valor in ("A confirmar", "10", "10/10/2026 ou 11/10/2026", "", None, True, 5):
            self.assertIsNone(rr._para_data(valor), valor)

    def test_sem_cliente_selecionado_nao_grava(self):
        criar_base_abas(self.base)
        criar_modelo(self.modelo)
        with self.assertRaisesRegex(ValueError, "Nenhum cliente selecionado"):
            rr.gravar_relatorio_resumido(self.base, self.modelo, self.saida, [])
        self.assertFalse(self.saida.exists())

    def test_cliente_inexistente_nao_grava(self):
        criar_base_abas(self.base)
        criar_modelo(self.modelo)
        with self.assertRaisesRegex(ValueError, "não corresponde a nenhum Cliente"):
            rr.gravar_relatorio_resumido(self.base, self.modelo, self.saida, ["CLIENTE Z"])
        self.assertFalse(self.saida.exists())

    def test_saida_igual_a_entrada_ou_nao_xlsx_e_recusada(self):
        criar_base_abas(self.base)
        criar_modelo(self.modelo)
        with self.assertRaisesRegex(ValueError, "nova cópia"):
            rr.gravar_relatorio_resumido(self.base, self.modelo, self.modelo, ["CLIENTE A"])
        with self.assertRaisesRegex(ValueError, r"\.xlsx"):
            rr.gravar_relatorio_resumido(
                self.base, self.modelo, self.dir / "saida.xlsm", ["CLIENTE A"])


if __name__ == "__main__":
    unittest.main()
