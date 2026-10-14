import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from regras import ATENDIMENTOS, ONLINE, PENDENCIA, calcular_comentario, classificar  # noqa: E402


def reg(motivo, especialidade=None, submotivo=None):
    return {"motivo": motivo, "especialidade": especialidade, "submotivo": submotivo}


class TestComentario(unittest.TestCase):
    def test_motivos_que_usam_especialidade(self):
        for motivo in ("CONSULTA", "EXAME", "ORÇAMENTO DE CONSULTA",
                       "ORÇAMENTO DE EXAME", "CONSULTA TELESAÚDE"):
            with self.subTest(motivo=motivo):
                self.assertEqual(calcular_comentario(reg(motivo, "ORTOPEDIA", "outro")), "ORTOPEDIA")

    def test_comparacao_ignora_caixa_e_acento(self):
        self.assertEqual(calcular_comentario(reg("orcamento de consulta", "X", "Y")), "X")
        self.assertEqual(calcular_comentario(reg("Consulta Telesaude ", "X", "Y")), "X")

    def test_demais_motivos_usam_submotivo(self):
        self.assertEqual(calcular_comentario(reg("DÚVIDAS E INFORMAÇÕES", "ORTO", "Info App")), "Info App")

    def test_submotivo_vazio_nao_usa_outro_campo(self):
        self.assertIsNone(calcular_comentario(reg("DÚVIDAS E INFORMAÇÕES", "ORTO", None)))
        self.assertIsNone(calcular_comentario(reg("DÚVIDAS E INFORMAÇÕES", "ORTO", "   ")))


class TestDirecionamento(unittest.TestCase):
    def test_triagem_vai_para_atendimentos(self):
        for esp in ("Triagem", "TRIAGEM", " triagem "):
            with self.subTest(esp=esp):
                d = classificar(reg("CONSULTA TELESAÚDE", esp))
                self.assertEqual(d.destino, ATENDIMENTOS)

    def test_outras_especialidades_vao_para_online(self):
        for esp in ("Psicologia", "CLINICO GERAL", "Clínico Geral"):
            with self.subTest(esp=esp):
                d = classificar(reg("CONSULTA TELESAÚDE", esp))
                self.assertEqual(d.destino, ONLINE)
                self.assertEqual(d.avisos, [])

    def test_especialidade_nova_vai_para_online_com_aviso(self):
        d = classificar(reg("CONSULTA TELESAÚDE", "Nutrição"))
        self.assertEqual(d.destino, ONLINE)
        self.assertEqual(len(d.avisos), 1)

    def test_especialidade_vazia_e_pendencia(self):
        for esp in (None, "", "  "):
            self.assertEqual(classificar(reg("CONSULTA TELESAÚDE", esp)).destino, PENDENCIA)

    def test_grafia_suspeita_de_triagem_e_pendencia(self):
        for esp in ("Triagm", "Triagen", "Trriagem"):
            with self.subTest(esp=esp):
                self.assertEqual(classificar(reg("CONSULTA TELESAÚDE", esp)).destino, PENDENCIA)

    def test_motivo_com_grafia_diferente_de_telessaude_e_pendencia(self):
        self.assertEqual(classificar(reg("CONSULTA TELESSAÚDE", "Psicologia")).destino, PENDENCIA)

    def test_motivo_vazio_e_pendencia(self):
        self.assertEqual(classificar(reg(None)).destino, PENDENCIA)

    def test_registro_unico_destino(self):
        d = classificar(reg("CONSULTA", "CLINICO GERAL"))
        self.assertEqual(d.destino, ATENDIMENTOS)

    def test_especialidade_vazia_em_consulta_gera_aviso(self):
        d = classificar(reg("CONSULTA", None))
        self.assertEqual(d.destino, ATENDIMENTOS)
        self.assertTrue(d.avisos)


if __name__ == "__main__":
    unittest.main()
