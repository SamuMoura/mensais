import os
import sys
import unittest
from datetime import datetime
from types import SimpleNamespace

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import regras  # noqa: E402
from frequencia import _categoria_linha, _contagens  # noqa: E402
from processamento import _motivo_frequencia_conhecido  # noqa: E402


class TestElogioNaFrequencia(unittest.TestCase):
    def test_campanha_mensal_e_motivo_conhecido_na_simulacao(self):
        self.assertTrue(_motivo_frequencia_conhecido("CAMPANHA MENSAL"))

    def test_ao_acionamento_e_contabilizado_em_duvidas_e_informacoes(self):
        self.assertTrue(_motivo_frequencia_conhecido("Elogio"))
        decisao = regras.classificar({"motivo": "Elogio"})
        self.assertEqual(decisao.destino, regras.ATENDIMENTOS)

        linha = SimpleNamespace(
            aba_origem="ACIONAMENTOS",
            cliente_chave="cliente teste",
            contrato_chave="plano teste",
            campos={
                "motivo": "Elogio",
                "especialidade": None,
                "data": datetime(2026, 10, 15),
                "programa": "Plano Teste",
            },
        )
        resultado = SimpleNamespace(atendimentos=[linha], online=[])
        contagens, _combos, ano, meses, _meses_combo, _checkup_mulher = _contagens(resultado)

        self.assertEqual(ano, 2026)
        self.assertEqual(meses, {10})
        self.assertEqual(
            contagens["padrao"][10]["duvidas e informacoes"],
            1,
        )
        self.assertEqual(
            _categoria_linha("Dúvidas e Informações"),
            "duvidas e informacoes",
        )


if __name__ == "__main__":
    unittest.main()
