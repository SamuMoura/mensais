import os
import sys
import tempfile
import unittest
from datetime import datetime
from types import SimpleNamespace
from unittest import mock
from zipfile import ZipFile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import Workbook, load_workbook

import processamento
import validacao as modulo_validacao
from filtro import criar_selecao
from gravacao import _planejar_indicadores_volume, gravar
from processamento import ErroValidacao, simular
from tests.test_processamento import criar_origem, criar_relatorio
from validacao import validar

SELECAO_TESTE = criar_selecao("CLIENTE A")


class TestGravacao(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.rel = os.path.join(self.tmp.name, "rel.xlsx")
        self.ori = os.path.join(self.tmp.name, "acion.xlsx")
        self.out = os.path.join(self.tmp.name, "saida.xlsx")
        criar_relatorio(self.rel, linhas_existentes=2)
        criar_origem(self.ori)

    def tearDown(self):
        self.tmp.cleanup()

    def test_grava_em_copia_preserva_entradas_e_expande_tabelas(self):
        def bytes_do_arquivo(caminho):
            with open(caminho, "rb") as arquivo:
                return arquivo.read()

        before = {p: (os.path.getsize(p), bytes_do_arquivo(p)) for p in (self.rel, self.ori)}
        resultado = gravar(self.rel, self.ori, self.out, selecao=SELECAO_TESTE)
        self.assertEqual(len(resultado.atendimentos), 3)
        self.assertEqual(len(resultado.online), 1)
        self.assertEqual({p: (os.path.getsize(p), bytes_do_arquivo(p)) for p in (self.rel, self.ori)}, before)

        wb = load_workbook(self.out, data_only=False)
        ws = wb["Detalhes Atendimentos"]
        self.assertEqual(ws["B7"].value, datetime(2026, 9, 30))
        self.assertEqual(ws["J7"].value, "DÚVIDAS E INFORMAÇÕES")
        self.assertEqual(ws["K7"].value, "Informações sobre App")
        self.assertEqual(ws["F9"].value, 98765432100)
        self.assertEqual(ws.tables["Tabela11"].ref, "B4:K9")

        online = wb["Detalhes Consultas Online"]
        self.assertEqual(online["C5"].value, "Psicologia")
        self.assertEqual(online["F5"].value, "Dependente")
        self.assertEqual(online["H5"].value, "Não compareceu")
        self.assertEqual(online.tables["Tabela46"].ref, "B4:H5")
        wb.close()

    def test_preserva_conteudo_de_componentes_nao_editados_do_pacote(self):
        gravar(self.rel, self.ori, self.out, selecao=SELECAO_TESTE)
        with ZipFile(self.rel) as antes, ZipFile(self.out) as depois:
            self.assertEqual(set(antes.namelist()), set(depois.namelist()))
            alterados = {
                nome for nome in antes.namelist()
                if antes.read(nome) != depois.read(nome)
            }
            self.assertTrue(alterados)
            self.assertTrue(all(
                nome.startswith("xl/worksheets/") or nome.startswith("xl/tables/")
                or nome in {"xl/styles.xml", "xl/workbook.xml"}
                for nome in alterados
            ), alterados)

    def test_aceita_coluna_tipo_usuario_no_destino_online(self):
        wb = load_workbook(self.rel)
        ws = wb["Detalhes Consultas Online"]
        ws["F4"] = "Tipo Usuário"
        wb.save(self.rel)
        wb.close()
        self.assertTrue(validar(self.rel, self.ori).ok, validar(self.rel, self.ori).erros)
        gravar(self.rel, self.ori, self.out, selecao=SELECAO_TESTE)
        wb = load_workbook(self.out, data_only=True)
        self.assertEqual(wb["Detalhes Consultas Online"]["F5"].value, "Dependente")
        wb.close()

    def test_nao_sobrescreve_destino_sem_autorizacao(self):
        with open(self.out, "wb") as f:
            f.write(b"nao sobrescrever")
        with self.assertRaises(FileExistsError):
            gravar(self.rel, self.ori, self.out)
        with open(self.out, "rb") as f:
            self.assertEqual(f.read(), b"nao sobrescrever")

    def _alterar_origem(self, *, manter_metadados=False):
        """Troca um byte da origem, mantendo o tamanho."""
        stat = os.stat(self.ori)
        with open(self.ori, "r+b") as f:
            f.seek(-1, os.SEEK_END)
            ultimo = f.read(1)
            f.seek(-1, os.SEEK_END)
            f.write(bytes([ultimo[0] ^ 1]))
        ns = stat.st_mtime_ns if manter_metadados else stat.st_mtime_ns + 10**9
        os.utime(self.ori, ns=(stat.st_atime_ns, ns))

    def test_detecta_entrada_alterada_durante_a_simulacao(self):
        ler = processamento.ler_registros

        def ler_e_alterar(*args, **kwargs):
            yield from ler(*args, **kwargs)
            self._alterar_origem()

        with mock.patch.object(processamento, "ler_registros", ler_e_alterar):
            with self.assertRaisesRegex(ErroValidacao, "alterado durante a simulação"):
                simular(self.rel, self.ori, self.out, selecao=SELECAO_TESTE)

    def test_hash_final_detecta_alteracao_com_metadados_iguais(self):
        resultado = simular(self.rel, self.ori, self.out, selecao=SELECAO_TESTE)
        self._alterar_origem(manter_metadados=True)
        with self.assertRaisesRegex(ErroValidacao, "alterado durante a gravação"):
            gravar(self.rel, self.ori, self.out, selecao=SELECAO_TESTE,
                   resultado_previo=resultado)
        self.assertFalse(os.path.exists(self.out))

    def test_hash_das_entradas_so_na_validacao_e_antes_de_publicar(self):
        with mock.patch.object(modulo_validacao, "_assinatura_arquivo",
                               wraps=modulo_validacao._assinatura_arquivo) as assinar:
            gravar(self.rel, self.ori, self.out, selecao=SELECAO_TESTE)
        # 2 arquivos x (antes e depois da validação + publicação)
        self.assertEqual(assinar.call_count, 6)

    def test_bloqueia_saida_igual_ao_relatorio(self):
        with self.assertRaises(ErroValidacao):
            gravar(self.rel, self.ori, self.rel)

    def test_indicador_crm_independente_da_frequencia_com_aviso_de_divergencia(self):
        caminho = os.path.join(self.tmp.name, "indicadores.xlsx")
        wb = Workbook()
        ws = wb.active
        ws.title = "Indicadores Mensais"
        meses = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
                 "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]
        ws.append(["Indicador", *meses])
        ws.append(["Atendimentos totais", *([None] * 12)])
        ws.append(["Atendimentos registrados (CRM)", *([None] * 12)])
        wb.save(caminho)
        wb.close()

        resultado = SimpleNamespace(
            atendimentos=[SimpleNamespace(campos={"data": datetime(2026, 10, 1)})
                          for _ in range(3)],
            online=[], avisos=[])
        updates = _planejar_indicadores_volume(
            caminho, resultado, {"total_geral_por_mes": {10: 4}})

        self.assertIn(("Indicadores Mensais", "K2", 3), updates)
        self.assertIn(("Indicadores Mensais", "K3", 3), updates)
        self.assertEqual(len(resultado.avisos), 1)
        self.assertIn("CRM) = 3", resultado.avisos[0].mensagem)
        self.assertIn("Frequência = 4", resultado.avisos[0].mensagem)


if __name__ == "__main__":
    unittest.main()
