import os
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
            with patch("conversao.shutil.which", return_value=None), \
                 patch.dict(os.environ, {"ProgramFiles": "", "ProgramFiles(x86)": ""}):
                with self.assertRaises(conversao.ConversaoFormatoError) as contexto:
                    conversao.converter_xlsb_para_xlsx(origem, destino_dir)
            self.assertIn("LibreOffice", str(contexto.exception))

    def test_localiza_libreoffice_no_program_files_fora_do_path(self):
        with tempfile.TemporaryDirectory() as program_files:
            esperado = Path(program_files) / "LibreOffice" / "program" / "soffice.exe"

            def is_file(caminho):
                return caminho == esperado

            with patch("conversao.shutil.which", return_value=None), \
                 patch.dict(os.environ, {"ProgramFiles": program_files,
                                         "ProgramFiles(x86)": ""}), \
                 patch("conversao.Path.is_file", autospec=True, side_effect=is_file):
                self.assertEqual(conversao.executavel_libreoffice(), str(esperado))

    def test_program_files_x86_tambem_e_procurado(self):
        with tempfile.TemporaryDirectory() as x64, tempfile.TemporaryDirectory() as x86:
            esperado = Path(x86) / "LibreOffice" / "program" / "soffice.exe"
            with patch("conversao.shutil.which", return_value=None), \
                 patch.dict(os.environ, {"ProgramFiles": x64, "ProgramFiles(x86)": x86}), \
                 patch("conversao.Path.is_file", autospec=True,
                       side_effect=lambda caminho: caminho == esperado):
                self.assertEqual(conversao.executavel_libreoffice(), str(esperado))

    def test_path_tem_prioridade_sobre_program_files(self):
        with patch("conversao.shutil.which", return_value="/usr/bin/soffice"):
            self.assertEqual(conversao.executavel_libreoffice(), "/usr/bin/soffice")

    def test_comando_usa_perfil_temporario_isolado(self):
        with tempfile.TemporaryDirectory() as origem_dir, tempfile.TemporaryDirectory() as destino_dir:
            origem = Path(origem_dir) / "modelo.xlsb"
            origem.write_bytes(b"xlsb-ficticio")
            esperado = Path(destino_dir) / "modelo.xlsx"
            comandos = []

            def executar(comando, **kwargs):
                comandos.append(comando)
                esperado.write_bytes(b"xlsx-temporario")
                return type("Processo", (), {"returncode": 0, "stdout": "", "stderr": ""})()

            with patch("conversao.shutil.which", return_value="/usr/bin/libreoffice"), \
                 patch("conversao.subprocess.run", side_effect=executar):
                conversao.converter_xlsb_para_xlsx(origem, destino_dir)

        self.assertEqual(len(comandos), 1)
        perfil = [arg for arg in comandos[0] if arg.startswith("-env:UserInstallation=")]
        self.assertEqual(len(perfil), 1)
        self.assertTrue(perfil[0].startswith("-env:UserInstallation=file:///"))
        self.assertTrue(perfil[0].endswith("/lo_profile"))
        self.assertNotIn(destino_dir, perfil[0])

    def test_disponibilidade_depende_so_do_libreoffice(self):
        with patch("conversao.shutil.which", return_value=None), \
             patch.dict(os.environ, {"ProgramFiles": "", "ProgramFiles(x86)": ""}):
            self.assertFalse(conversao.conversao_xlsb_disponivel())
        with patch("conversao.shutil.which", return_value="/usr/bin/soffice"):
            self.assertTrue(conversao.conversao_xlsb_disponivel())


if __name__ == "__main__":
    unittest.main()
