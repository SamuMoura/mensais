from datetime import datetime
import unittest

import bases_adicionais
import bases_nps


class TestDatasIsoEmTexto(unittest.TestCase):
    """Regressão (achado T3.2): texto ISO não pode trocar dia e mês."""

    def test_bases_nps_le_iso_como_ano_mes_dia(self):
        self.assertEqual(bases_nps._parse_data("2026-10-01")[0], datetime(2026, 10, 1))
        self.assertEqual(bases_nps._parse_data("2026-10-01 08:30:00")[0],
                         datetime(2026, 10, 1, 8, 30))

    def test_bases_nps_mantem_dia_primeiro_no_formato_brasileiro(self):
        self.assertEqual(bases_nps._parse_data("01/10/2026")[0], datetime(2026, 10, 1))

    def test_bases_adicionais_le_iso_como_ano_mes_dia(self):
        self.assertEqual(bases_adicionais._parse_data("2026-10-01"), datetime(2026, 10, 1))
        self.assertEqual(bases_adicionais._parse_data("2026-10-01T08:30:00"),
                         datetime(2026, 10, 1, 8, 30))

    def test_bases_adicionais_mantem_dia_primeiro_no_formato_brasileiro(self):
        self.assertEqual(bases_adicionais._parse_data("01/10/2026"), datetime(2026, 10, 1))


if __name__ == "__main__":
    unittest.main()
