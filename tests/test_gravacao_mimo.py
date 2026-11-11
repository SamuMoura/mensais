import os
import sys
import unittest
from types import SimpleNamespace

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from filtro import criar_selecao  # noqa: E402
from gravacao import _valor_gravacao  # noqa: E402


class TestAgendamentoMimo(unittest.TestCase):
    def setUp(self):
        self.registro = SimpleNamespace(
            campos={
                "especialidade": "Cardiologia",
                "comentarios": "Comentário do protocolo",
            },
            aba_origem="AGENDAMENTOS",
            linha_origem=5,
        )
        self.info = SimpleNamespace(colunas={})

    def _valor(self, cliente):
        resultado = SimpleNamespace(selecao=criar_selecao(cliente), avisos=[])
        return _valor_gravacao(
            "AGENDAMENTO", "Comentários", self.registro, self.info, 5, resultado
        )

    def test_mimo_grava_especialidade_na_coluna_comentarios(self):
        self.assertEqual(self._valor("MIMO"), "Cardiologia")

    def test_outros_clientes_preservam_comentario_do_protocolo(self):
        self.assertEqual(self._valor("Outro Cliente"), "Comentário do protocolo")


if __name__ == "__main__":
    unittest.main()
