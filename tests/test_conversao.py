import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import conversao


class TestConversao(unittest.TestCase):
    def test_formato_nao_xlsb_nao_e_convertido(self):
        caminho = Path("/tmp/modelo.xlsx")
        self.assertEqual(conversao.converter_xlsb_para_xlsx(caminho, "/tmp"), caminho.resolve())

    def test_converte_xlsb_para_copia_xlsx(self):
        with tempfile.TemporaryDirectory() as origem_dir, tempfile.TemporaryDirectory() as destino_dir:
            origem = Path(origem_dir) / "modelo.xlsb"
            origem.write_bytes(b"xlsb-ficticio")
            esperado = Path(destino_dir) / "modelo.xlsx"

            def executar(*args, **kwargs):
                esperado.write_bytes(b"xlsx-temporario")
                return type("Processo", (), {"returncode": 0, "stdout": "", "stderr": ""})()

            with patch("conversao.shutil.which", return_value="/usr/bin/libreoffice"), \
                 patch("conversao.subprocess.run", side_effect=executar):
                resultado = conversao.converter_xlsb_para_xlsx(origem, destino_dir)

            self.assertTrue(resultado.samefile(esperado))
            self.assertEqual(origem.read_bytes(), b"xlsb-ficticio")
            self.assertEqual(esperado.read_bytes(), b"xlsx-temporario")

    def test_sem_libreoffice_informa_alternativa(self):
        with tempfile.TemporaryDirectory() as origem_dir, tempfile.TemporaryDirectory() as destino_dir:
            origem = Path(origem_dir) / "modelo.xlsb"
            origem.write_bytes(b"xlsb-ficticio")
            with patch("conversao.shutil.which", return_value=None):
                with self.assertRaises(conversao.ConversaoFormatoError) as contexto:
                    conversao.converter_xlsb_para_xlsx(origem, destino_dir)
            self.assertIn("LibreOffice", str(contexto.exception))


if __name__ == "__main__":
    unittest.main()
