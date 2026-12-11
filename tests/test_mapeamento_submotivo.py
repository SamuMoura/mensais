import unittest

import mapeamento


class TestSubmotivo(unittest.TestCase):
    def test_sub_motivo_da_solicitacao_mapeia_submotivo_da_base(self):
        for destino in ("ATENDIMENTOS", "AGENDAMENTO", "CONTATOS_ATIVOS"):
            with self.subTest(destino=destino):
                self.assertEqual(mapeamento.campo_gravacao(
                    destino, "Sub Motivo da Solicitação"), "submotivo")
                self.assertEqual(mapeamento.campo_gravacao(
                    destino, "Sub-Motivo da Solicitação"), "submotivo")


if __name__ == "__main__":
    unittest.main()
