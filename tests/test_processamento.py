import os
import sys
import tempfile
import unittest
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import Workbook  # noqa: E402
from openpyxl.worksheet.table import Table  # noqa: E402

from filtro import criar_selecao  # noqa: E402
from processamento import ErroValidacao, converter_cpf, converter_data, simular  # noqa: E402
from validacao import validar  # noqa: E402

COLS_ATEND = ["Data", "Canal de Contato", "Programa", "Nome", "CPF",
              "Tipo Usuário", "Cidade", "UF", "Motivo do contato", "Comentários"]
COLS_ONLINE = ["Data da consulta", "Especialidade", "Nome", "CPF",
               "Benemed", "Programa", "Observação"]
COLS_AGENDAMENTO = ["Data", "Canal de Contato", "Programa", "Nome", "CPF", "Cidade", "UF",
                    "Motivo do contato", "Especialidades", "Data de Resposta",
                    "Tempo de Resposta (Dias Úteis)", "Valor Particular", "Valor E+", "(%) Redução"]
CAB_ORIGEM = ["Data Criação", "Canal Contato", "Plano", "Nome", "CPF", "Tipo Usuário",
              "Cidade", "Uf", "Tipo Solicitação", "Submotivo Solicitação ", "Especialidade",
              "Sla Retorno", "Valor Particular", "Valor Rede Mais", "Cliente", "Cliente Contrato"]
CAB_TELE = ["Data", "CANAL CONTATO", "PLANO", "NOME", "CPF", "TIPO USUÁRIO", "CIDADE", "UF",
            "TIPO SOLICITAÇÃO", "ESPECIALIDADE", "STATUS", "CLIENTE", "CONTRATO"]
SELECAO_TESTE = criar_selecao("CLIENTE A")


def _tabela(ws, nome, colunas, linhas_dados=0):
    for i, c in enumerate(colunas):
        ws.cell(4, 2 + i, c)
    fim = 4 + max(linhas_dados, 1)
    ws.add_table(Table(displayName=nome, ref=f"B4:{ws.cell(4, 1 + len(colunas)).column_letter}{fim}"))


def criar_relatorio(caminho, linhas_existentes=2, sem_aba_online=False):
    wb = Workbook()
    ws = wb.active
    ws.title = "Detalhes Atendimentos"
    ws["C2"] = "ATENDIMENTOS DETALHADOS"
    for r in range(linhas_existentes):
        for c in range(len(COLS_ATEND)):
            ws.cell(5 + r, 2 + c, f"x{r}{c}")
    _tabela(ws, "Tabela11", COLS_ATEND, linhas_existentes)
    if not sem_aba_online:
        wo = wb.create_sheet("Detalhes Consultas Online")
        _tabela(wo, "Tabela46", COLS_ONLINE)
    wg = wb.create_sheet("Detalhes Agendamento")
    _tabela(wg, "TabelaAg", COLS_AGENDAMENTO)
    wb.save(caminho)


def criar_origem(caminho, tele_cab=CAB_TELE):
    wb = Workbook()
    ws = wb.active
    ws.title = "ACIONAMENTOS"
    ws.append(CAB_ORIGEM)
    ws.append([datetime(2026, 9, 30), "TELEFONE", "PLANO A", "ANA", "123.456.789-01", "Titular",
               "CASCAVEL", "PR", "DÚVIDAS E INFORMAÇÕES", "Informações sobre App", "ignorar",
               None, None, None, "CLIENTE A", "PLANO A"])
    wa = wb.create_sheet("AGENDAMENTOS")
    wa.append(["Data Criação", "Data Envio Ao Cliente"] + CAB_ORIGEM[1:])
    wa.append([datetime(2026, 9, 30), None, "APP / PORTAL", "PLANO A", "BIA", 12345678901, "Titular",
               "CASCAVEL", "PR", "ORÇAMENTO DE CONSULTA", None, "ORTOPEDIA", None, None, None,
               "CLIENTE A", "PLANO A"])
    wt = wb.create_sheet("TELESSAÚDE")
    wt.append(tele_cab)
    base = [datetime(2026, 9, 30, 10, 44, 6), "APP / PORTAL", "PLANO A", "CAIO", "98765432100",
            "Dependente", "SANTA CECILIA", "SC", "CONSULTA TELESAÚDE"]
    wt.append(base + ["TRIAGEM", "Concluído", "CLIENTE A", "PLANO A"])
    wt.append(base + ["Psicologia", "Não compareceu", "CLIENTE A", "PLANO A"])
    wt.append(base + [None, "Concluído", "CLIENTE A", "PLANO A"])        # pendência: sem especialidade
    wt.append(base + ["Triagm", "Concluído", "CLIENTE A", "PLANO A"])    # pendência: grafia suspeita
    wt.append([None] * len(tele_cab))             # linha vazia: ignorada
    wb.save(caminho)


class Base(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.rel = os.path.join(self.tmp.name, "rel.xlsx")
        self.ori = os.path.join(self.tmp.name, "acion.xlsx")

    def tearDown(self):
        self.tmp.cleanup()


class TestConversoes(unittest.TestCase):
    def test_cpf(self):
        self.assertEqual(converter_cpf("123.456.789-01"), (12345678901, None))
        self.assertEqual(converter_cpf("00123456789"), (123456789, None))   # zero à esquerda: formato do Excel
        self.assertEqual(converter_cpf(12345678901.0), (12345678901, None))
        self.assertEqual(converter_cpf(None), (None, None))
        valor, aviso = converter_cpf("xxx.xxx.xx944")
        self.assertEqual(valor, "xxx.xxx.xx944")
        self.assertIsNotNone(aviso)
        self.assertIsNotNone(converter_cpf("123456789012345")[1])

    def test_data(self):
        self.assertEqual(converter_data("30/09/2026"), (datetime(2026, 9, 30), None))
        self.assertEqual(converter_data("30/09/2026 10:44"), (datetime(2026, 9, 30, 10, 44), None))
        self.assertIsNotNone(converter_data("amanhã")[1])


class TestValidacao(Base):
    def test_arquivos_validos(self):
        criar_relatorio(self.rel, linhas_existentes=3)
        criar_origem(self.ori)
        v = validar(self.rel, self.ori)
        self.assertTrue(v.ok, v.erros)
        self.assertEqual(v.destinos["ATENDIMENTOS"].primeira_linha_livre, 8)   # 5,6,7 ocupadas
        self.assertEqual(v.destinos["ATENDIMENTOS"].linha_cabecalho, 4)
        self.assertEqual(v.destinos["ONLINE"].primeira_linha_livre, 5)
        self.assertEqual(set(v.origens), {"acionamentos", "agendamentos", "telessaude"})

    def test_xlsb_recebe_orientacao(self):
        falso = os.path.join(self.tmp.name, "rel.xlsb")
        open(falso, "wb").close()
        criar_origem(self.ori)
        v = validar(falso, self.ori)
        self.assertFalse(v.ok)
        self.assertIn("xlsx", v.erros[0])

    def test_arquivo_inexistente_e_nao_selecionado(self):
        v = validar("", os.path.join(self.tmp.name, "nao_existe.xlsx"))
        self.assertEqual(len(v.erros), 2)

    def test_aba_de_destino_ausente(self):
        criar_relatorio(self.rel, sem_aba_online=True)
        criar_origem(self.ori)
        v = validar(self.rel, self.ori)
        self.assertTrue(any("Detalhes Consultas Online" in e for e in v.erros))

    def test_coluna_obrigatoria_ausente_na_origem(self):
        criar_relatorio(self.rel)
        criar_origem(self.ori, tele_cab=[c for c in CAB_TELE if c != "STATUS"])
        v = validar(self.rel, self.ori)
        self.assertTrue(any("TELESSAÚDE" in e and "status" in e for e in v.erros), v.erros)

    def test_saida_nao_pode_ser_o_original(self):
        criar_relatorio(self.rel)
        criar_origem(self.ori)
        v = validar(self.rel, self.ori, self.rel)
        self.assertTrue(any("intacto" in e for e in v.erros))

    def test_cabecalho_com_espacos_e_caixa_diferentes(self):
        # 'Submotivo Solicitação ' (com espaço no fim) já está em CAB_ORIGEM
        criar_relatorio(self.rel)
        criar_origem(self.ori)
        self.assertTrue(validar(self.rel, self.ori).ok)


class TestSimulacao(Base):
    def test_fluxo_completo(self):
        criar_relatorio(self.rel, linhas_existentes=2)
        criar_origem(self.ori)
        r = simular(self.rel, self.ori, selecao=SELECAO_TESTE)

        self.assertEqual(r.lidos_por_aba, {"ACIONAMENTOS": 1, "AGENDAMENTOS": 1, "TELESSAÚDE": 4})
        self.assertEqual(len(r.atendimentos), 3)   # acionamento + agendamento + triagem
        self.assertEqual(len(r.online), 1)         # psicologia
        self.assertEqual(len(r.pendencias), 2)     # vazia + grafia suspeita
        self.assertEqual(r.linha_livre,
                         {"ATENDIMENTOS": 7, "ONLINE": 5, "AGENDAMENTO": 5})

        a1, a2, a3 = r.atendimentos
        self.assertEqual(a1.valores[8:], ["DÚVIDAS E INFORMAÇÕES", "Informações sobre App"])
        self.assertEqual(a1.valores[4], 12345678901)               # CPF numérico
        self.assertEqual(a2.valores[8:], ["ORÇAMENTO DE CONSULTA", "ORTOPEDIA"])
        self.assertEqual(a3.valores[8:], ["CONSULTA TELESAÚDE", "TRIAGEM"])

        o = r.online[0].valores
        self.assertEqual(o, [datetime(2026, 9, 30, 10, 44, 6), "Psicologia", "CAIO", 98765432100,
                             "Dependente", "PLANO A", "Não compareceu"])

    def test_nenhum_registro_em_duas_abas(self):
        criar_relatorio(self.rel)
        criar_origem(self.ori)
        r = simular(self.rel, self.ori, selecao=SELECAO_TESTE)
        total = len(r.atendimentos) + len(r.online) + len(r.pendencias)
        self.assertEqual(total, r.total_lidos)

    def test_simulacao_nao_altera_arquivos(self):
        criar_relatorio(self.rel)
        criar_origem(self.ori)
        antes = [(p, os.path.getmtime(p), os.path.getsize(p)) for p in (self.rel, self.ori)]
        simular(self.rel, self.ori, selecao=SELECAO_TESTE)
        depois = [(p, os.path.getmtime(p), os.path.getsize(p)) for p in (self.rel, self.ori)]
        self.assertEqual(antes, depois)

    def test_erro_de_validacao_interrompe_antes_de_processar(self):
        criar_relatorio(self.rel, sem_aba_online=True)
        criar_origem(self.ori)
        with self.assertRaises(ErroValidacao):
            simular(self.rel, self.ori)


if __name__ == "__main__":
    unittest.main()
