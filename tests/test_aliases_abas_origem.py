import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from mapeamento import chave_aba_origem  # noqa: E402
from validacao import _mapear_origem  # noqa: E402


class TestAliasesAbasOrigem(unittest.TestCase):
    def test_teleconsultas_alimenta_telessaude(self):
        self.assertEqual(chave_aba_origem("TELECONSULTAS"), "telessaude")

    def test_contato_ativo_alimenta_contato_ativo_e_cobranca(self):
        self.assertEqual(chave_aba_origem("CONTATO ATIVO"), "contato ativo e cobranca")

    def test_aliases_canonicos_continuam_validos(self):
        self.assertEqual(chave_aba_origem("TELESSAÚDE"), "telessaude")
        self.assertEqual(
            chave_aba_origem("CONTATO ATIVO E COBRANÇA"),
            "contato ativo e cobranca",
        )

    def test_aliases_das_abas_de_outubro_e_novembro(self):
        casos = {
            "Atendimento": "acionamentos",
            "ACIONAMENTO": "acionamentos",
            "Tele Saúde": "telessaude",
        }
        for nome, esperado in casos.items():
            with self.subTest(nome=nome):
                self.assertEqual(chave_aba_origem(nome), esperado)


    def test_abas_com_status_real_nao_sao_aliases_de_agendamentos(self):
        self.assertIsNone(chave_aba_origem("AGENDAMENTO COM STATUS REAL"))
        self.assertIsNone(chave_aba_origem("Agendamento Status Real"))

    def test_cabecalhos_da_aba_tele_saude_de_novembro(self):
        cabecalhos = [
            "Data do atendimento", "Canal Contato", "Plano", "Nome do usuário",
            "CPF", "Tipo Usuário", "Cidade", "UF", "Tipo Solicitação",
            "Especialidade", "Observação", "Cliente", "Contrato",
        ]
        linha, campos, faltantes = _mapear_origem([(1, cabecalhos)], "telessaude")
        self.assertEqual(linha, 1)
        self.assertEqual(faltantes, [])
        self.assertIn("data", campos)
        self.assertIn("nome", campos)
        self.assertIn("status", campos)

    def test_cabecalhos_de_valores_confirmados_no_agendamento(self):
        cabecalhos = [
            "Data Criação", "Canal Contato", "Plano", "Nome", "CPF",
            "Tipo Usuário", "Cidade", "Uf", "Tipo Solicitação",
            "Submotivo Solicitação", "Especialidade", "Data Envio Ao Cliente",
            "Sla Retorno", "Valor Particular - (Confirmado)",
            "Valor Redemais - (Confirmado)", "Cliente", "Cliente Contrato",
        ]
        linha, campos, faltantes = _mapear_origem(
            [(1, cabecalhos)], "agendamentos"
        )
        self.assertEqual(linha, 1)
        self.assertEqual(faltantes, [])
        self.assertIn("valor_particular", campos)
        self.assertIn("valor_rede_mais", campos)


if __name__ == "__main__":
    unittest.main()
