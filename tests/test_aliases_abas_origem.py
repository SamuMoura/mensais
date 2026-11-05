import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from mapeamento import campo_gravacao, chave_aba_origem  # noqa: E402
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

    def test_cpf_titular_mapas_atendimentos_e_online(self):
        self.assertEqual(campo_gravacao("ATENDIMENTOS", "CPF Titular"), "cpf_titular")
        self.assertEqual(campo_gravacao("ONLINE", "CPF Titular"), "cpf_titular")


if __name__ == "__main__":
    unittest.main()
