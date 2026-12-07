import os
import sys
import unittest
from io import BytesIO
from types import SimpleNamespace
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from frequencia import (  # noqa: E402
    _atualizar_aba,
    _categoria,
    _categoria_linha,
    _categorias_sem_linha,
    _contagens,
    _quantidade_categoria,
)


class TestOrcamentoSemLinhaPropria(unittest.TestCase):
    def _xml_modelo_sem_orcamentos(self):
        return '''<?xml version="1.0" encoding="UTF-8"?>
        <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <dimension ref="A1:D5"/><sheetData>
            <row r="1"><c r="A1" t="inlineStr"><is><t>Janeiro</t></is></c>
              <c r="C1" t="inlineStr"><is><t>Fevereiro</t></is></c></row>
            <row r="2"><c r="A2" t="inlineStr"><is><t>Solicitação</t></is></c>
              <c r="B2" t="inlineStr"><is><t>Quantidade</t></is></c>
              <c r="D2" t="inlineStr"><is><t>Quantidade</t></is></c></row>
            <row r="3"><c r="A3" t="inlineStr"><is><t>Demais agendamentos</t></is></c>
              <c r="B3" s="4"><v>0</v></c><c r="D3" s="4"><v>0</v></c></row>
            <row r="4"><c r="A4" t="inlineStr"><is><t>Check-Up</t></is></c>
              <c r="B4" s="4"><v>0</v></c><c r="D4" s="4"><v>0</v></c></row>
            <row r="5"><c r="A5" t="inlineStr"><is><t>Total Geral</t></is></c>
              <c r="B5"><f>SUM(B3:B4)</f></c><c r="D5"><f>SUM(D3:D4)</f></c></row>
          </sheetData></worksheet>'''.encode("utf-8")

    def test_insere_linha_orcamentos_abaixo_de_demais_e_grava_separado(self):
        pacote = BytesIO()
        with ZipFile(pacote, "w", ZIP_DEFLATED) as z:
            z.writestr("xl/worksheets/sheet1.xml", self._xml_modelo_sem_orcamentos())
        pacote.seek(0)
        with ZipFile(pacote) as z:
            updated, _path, sem_linha, totais, cats = _atualizar_aba(
                z,
                "xl/worksheets/sheet1.xml",
                {1: {"__demais__": 7, "__orcamento__": 4},
                 2: {"__demais__": 3, "__orcamento__": 2}},
                {1, 2},
            )
        ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
        root = ET.fromstring(updated)
        linhas = root.findall(f".//{ns}row")
        self.assertEqual([int(row.get("r")) for row in linhas], [1, 2, 3, 4, 5, 6])
        inserida = linhas[3]
        texto = "".join(el.text or "" for el in inserida.iter(f"{ns}t"))
        self.assertEqual(texto, "Orçamentos")
        self.assertIn("__orcamento__", cats)
        self.assertEqual(totais, {1: 11, 2: 5})
        self.assertEqual(sem_linha, {})
        formulas = [f.text for f in root.findall(f".//{ns}f")]
        self.assertIn("SUM(B3:B5)", formulas)
        self.assertEqual(root.find(f"{ns}dimension").get("ref"), "A1:D6")

    def test_campanha_mensal_tem_categoria_propria(self):
        linha = SimpleNamespace(
            campos={"motivo": "CAMPANHA MENSAL", "especialidade": ""},
            cliente_chave="cliente", aba_origem="ACIONAMENTOS")
        self.assertEqual(_categoria(linha), "__campanha_mensal__")
        self.assertEqual(_categoria_linha("Campanha Mensal"), "__campanha_mensal__")

    def test_insere_linha_campanha_mensal_quando_ha_volume(self):
        pacote = BytesIO()
        with ZipFile(pacote, "w", ZIP_DEFLATED) as z:
            z.writestr("xl/worksheets/sheet1.xml", self._xml_modelo_sem_orcamentos())
        pacote.seek(0)
        with ZipFile(pacote) as z:
            updated, _path, sem_linha, totais, cats = _atualizar_aba(
                z, "xl/worksheets/sheet1.xml",
                {1: {"__demais__": 7, "__campanha_mensal__": 4}}, {1})
        ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
        root = ET.fromstring(updated)
        linhas = root.findall(f".//{ns}row")
        rotulos = ["".join(el.text or "" for el in row.iter(f"{ns}t")) for row in linhas]
        self.assertIn("Campanha Mensal", rotulos)
        self.assertIn("__campanha_mensal__", cats)
        self.assertEqual(totais, {1: 11})
        self.assertEqual(sem_linha, {})

    def test_insere_orcamentos_expande_formulas_compartilhadas_e_ajusta_referencias(self):
        ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
        raiz = ET.fromstring(self._xml_modelo_sem_orcamentos())
        row3 = raiz.find(f".//{ns}row[@r='3']")
        row4 = raiz.find(f".//{ns}row[@r='4']")
        master = ET.SubElement(row3, f"{ns}c", {"r": "E3"})
        ET.SubElement(master, f"{ns}f", {
            "t": "shared", "ref": "E3:E4", "si": "9",
        }).text = "D3/D$5"
        follower = ET.SubElement(row4, f"{ns}c", {"r": "E4"})
        ET.SubElement(follower, f"{ns}f", {"t": "shared", "si": "9"})

        pacote = BytesIO()
        with ZipFile(pacote, "w", ZIP_DEFLATED) as z:
            z.writestr("xl/worksheets/sheet1.xml", ET.tostring(raiz))
        pacote.seek(0)
        with ZipFile(pacote) as z:
            updated, *_ = _atualizar_aba(
                z, "xl/worksheets/sheet1.xml",
                {1: {"__demais__": 7, "__orcamento__": 4}}, {1},
            )

        result = ET.fromstring(updated)
        formulas = {
            cell.get("r"): cell.find(f"{ns}f")
            for cell in result.findall(f".//{ns}c")
            if cell.find(f"{ns}f") is not None
        }
        self.assertEqual(formulas["E3"].text, "D3/D$6")
        self.assertEqual(formulas["E4"].text, "D4/D$6")
        self.assertEqual(formulas["E5"].text, "D5/D$6")
        self.assertTrue(all(f.get("t") != "shared" for f in formulas.values()))

    def test_sem_volume_de_orcamentos_mantem_template_sem_insercao(self):
        pacote = BytesIO()
        with ZipFile(pacote, "w", ZIP_DEFLATED) as z:
            z.writestr("xl/worksheets/sheet1.xml", self._xml_modelo_sem_orcamentos())
        pacote.seek(0)
        with ZipFile(pacote) as z:
            updated, _path, _sem_linha, _totais, cats = _atualizar_aba(
                z, "xl/worksheets/sheet1.xml", {1: {"__demais__": 7}}, {1})
        ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
        root = ET.fromstring(updated)
        self.assertEqual(len(root.findall(f".//{ns}row")), 5)
        self.assertNotIn("__orcamento__", cats)

    def test_helpers_nao_agregam_orcamento_apos_modelo_receber_linha(self):
        por_categoria = {"__demais__": (10, object()), "__orcamento__": (11, object())}
        contagens_mes = {"__demais__": 7, "__orcamento__": 4}
        contagens = {10: contagens_mes}
        self.assertEqual(_quantidade_categoria(contagens_mes, "__demais__", por_categoria), 7)
        self.assertEqual(_quantidade_categoria(contagens_mes, "__orcamento__", por_categoria), 4)
        self.assertNotIn("__orcamento__", _categorias_sem_linha(contagens, por_categoria))

    def test_categorias_sem_linha_propria_agregam_em_duvidas_sem_agregar_orcamento(self):
        por_categoria = {
            "duvidas e informacoes": (10, object()),
            "__demais__": (11, object()),
            "__orcamento__": (12, object()),
        }
        contagens_mes = {
            "duvidas e informacoes": 20,
            "inclusao/exclusao de dependentes": 5,
            "subsidio em medicamentos": 2,
            "__orcamento__": 31,
        }
        self.assertEqual(
            _quantidade_categoria(contagens_mes, "duvidas e informacoes", por_categoria), 27)
        self.assertEqual(
            _quantidade_categoria(contagens_mes, "__orcamento__", por_categoria), 31)
        self.assertEqual(
            _categorias_sem_linha({10: contagens_mes}, por_categoria), {})

    def test_motivo_sem_regra_preserva_rotulo_para_avisar_usuario(self):
        linha = SimpleNamespace(
            campos={"motivo": "Validação de cadastro", "especialidade": ""},
            cliente_chave="plugin", aba_origem="ACIONAMENTOS")
        categoria = _categoria(linha)
        self.assertEqual(categoria, "__fallback_sem_regra__:validacao de cadastro")

    def test_grava_fallback_em_duvidas_mantem_orcamento_separado_e_expoe_aviso(self):
        xml = '''<?xml version="1.0" encoding="UTF-8"?>
        <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <dimension ref="A1:D6"/><sheetData>
            <row r="1"><c r="A1" t="inlineStr"><is><t>Janeiro</t></is></c>
              <c r="C1" t="inlineStr"><is><t>Fevereiro</t></is></c></row>
            <row r="2"><c r="A2" t="inlineStr"><is><t>Solicitação</t></is></c>
              <c r="B2" t="inlineStr"><is><t>Quantidade</t></is></c>
              <c r="D2" t="inlineStr"><is><t>Quantidade</t></is></c></row>
            <row r="3"><c r="A3" t="inlineStr"><is><t>Dúvidas e Informações</t></is></c>
              <c r="B3"><v>0</v></c><c r="D3"><v>0</v></c></row>
            <row r="4"><c r="A4" t="inlineStr"><is><t>Demais agendamentos</t></is></c>
              <c r="B4"><v>0</v></c><c r="D4"><v>0</v></c></row>
            <row r="5"><c r="A5" t="inlineStr"><is><t>Check-Up</t></is></c>
              <c r="B5"><v>0</v></c><c r="D5"><v>0</v></c></row>
            <row r="6"><c r="A6" t="inlineStr"><is><t>Total Geral</t></is></c>
              <c r="B6"><f>SUM(B3:B5)</f></c><c r="D6"><f>SUM(D3:D5)</f></c></row>
          </sheetData></worksheet>'''.encode("utf-8")
        pacote = BytesIO()
        caminho = "xl/worksheets/sheet1.xml"
        with ZipFile(pacote, "w", ZIP_DEFLATED) as z:
            z.writestr(caminho, xml)
        pacote.seek(0)
        contagens = {1: {
            "duvidas e informacoes": 3,
            "inclusao/exclusao de dependentes": 2,
            "__fallback_sem_regra__:validacao de cadastro": 1,
            "__demais__": 7,
            "__orcamento__": 4,
        }}
        with ZipFile(pacote) as z:
            atualizado, _, sem_linha, totais, categorias = _atualizar_aba(
                z, caminho, contagens, {1})
        ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
        root = ET.fromstring(atualizado)
        valores = {c.get("r"): c.find(f"{ns}v").text
                   for c in root.findall(f".//{ns}c")
                   if c.find(f"{ns}v") is not None}
        self.assertEqual(valores["B3"], "6")
        self.assertEqual(valores["B4"], "7")
        self.assertEqual(valores["B5"], "4")
        self.assertEqual(totais, {1: 17})
        self.assertEqual(
            sem_linha, {"__fallback_aviso__:validacao de cadastro": 1})
        self.assertIn("__orcamento__", categorias)


class TestCheckUpTopmed(unittest.TestCase):
    def test_planos_mulher_contam_como_checkup_na_tabela_geral(self):
        for plano in (
            "COMBO CHECK-UP MULHER FAMILIAR - CHECK-UP",
            "COMBO CHECK-UP MULHER INDIVIDUAL - CHECK-UP\t",
        ):
            linha = SimpleNamespace(
                campos={"motivo": "Check-Up", "programa": plano},
                cliente_chave="topmed",
                aba_origem="AGENDAMENTOS",
            )
            self.assertEqual(_categoria(linha), "check-up")

    def test_demais_planos_topmed_e_outros_clientes_ficam_checkup(self):
        linha_topmed = SimpleNamespace(
            campos={"motivo": "Check-Up", "programa": "OUTRO PLANO"},
            cliente_chave="topmed", aba_origem="AGENDAMENTOS")
        linha_outro = SimpleNamespace(
            campos={"motivo": "Check-Up", "programa": "COMBO CHECK-UP MULHER FAMILIAR - CHECK-UP"},
            cliente_chave="outro cliente", aba_origem="AGENDAMENTOS")
        self.assertEqual(_categoria(linha_topmed), "check-up")
        self.assertEqual(_categoria(linha_outro), "check-up")
        self.assertEqual(_categoria_linha("Check-Up Mulher"), "check-up mulher")

    def test_recorte_especifico_nao_altera_a_tabela_geral(self):
        plano_mulher = "COMBO CHECK-UP MULHER INDIVIDUAL - CHECK-UP"
        registros = []
        for i in range(15):
            registros.append(SimpleNamespace(
                campos={"data": "10/10/2026", "motivo": "Dúvidas e Informações",
                        "especialidade": "", "programa": plano_mulher if i < 5 else "OUTRO"},
                cliente_chave="topmed", contrato_chave="topmed", aba_origem="ACIONAMENTOS"))
        for plano in (plano_mulher, plano_mulher, "PLANO NORMAL"):
            registros.append(SimpleNamespace(
                campos={"data": "10/10/2026", "motivo": "Check-Up",
                        "especialidade": "", "programa": plano},
                cliente_chave="topmed", contrato_chave="topmed", aba_origem="AGENDAMENTOS"))
        resultado = SimpleNamespace(atendimentos=registros, online=[])
        geral, _combo, _ano, _meses, _meses_combo, recorte = _contagens(resultado)
        self.assertEqual(geral["padrao"][10]["duvidas e informacoes"], 15)
        self.assertEqual(geral["padrao"][10]["check-up"], 3)
        self.assertNotIn("check-up mulher", geral["padrao"][10])
        self.assertEqual(recorte["padrao"][10]["duvidas e informacoes"], 5)
        self.assertEqual(recorte["padrao"][10]["check-up mulher"], 2)
        self.assertEqual(sum(geral["padrao"][10].values()), 18)

    def test_plano_sem_sufixo_final_entra_no_recorte_topmed(self):
        plano = "COMBO CHECK-UP MULHER INDIVIDUAL"
        registros = [
            SimpleNamespace(
                campos={"data": "10/10/2026", "motivo": "CHECK-UP",
                        "especialidade": "", "programa": plano},
                cliente_chave="topmed", contrato_chave="saude24h",
                aba_origem="ACIONAMENTO")
            for _ in range(3)
        ]
        registros.append(SimpleNamespace(
            campos={"data": "10/10/2026", "motivo": "DÚVIDAS E INFORMAÇÕES",
                    "especialidade": "", "programa": plano},
            cliente_chave="topmed", contrato_chave="saude24h",
            aba_origem="ACIONAMENTO"))

        geral, _combo, _ano, _meses, _meses_combo, recorte = _contagens(
            SimpleNamespace(atendimentos=registros, online=[]))

        self.assertEqual(geral["padrao"][10]["check-up"], 3)
        self.assertEqual(geral["padrao"][10]["duvidas e informacoes"], 1)
        self.assertEqual(recorte["padrao"][10]["check-up mulher"], 3)
        self.assertEqual(recorte["padrao"][10]["duvidas e informacoes"], 1)

    def test_grava_subconjunto_em_secao_separada_sem_inflar_total_geral(self):
        xml = '''<?xml version="1.0" encoding="UTF-8"?>
        <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <dimension ref="A1:I12"/><sheetData>
            <row r="1"><c r="C1" t="inlineStr"><is><t>GERAL</t></is></c>
              <c r="D1" t="inlineStr"><is><t>Janeiro</t></is></c>
              <c r="G1" t="inlineStr"><is><t>Outubro</t></is></c></row>
            <row r="2"><c r="C2" t="inlineStr"><is><t>Solicitação</t></is></c>
              <c r="D2" t="inlineStr"><is><t>Quantidade</t></is></c>
              <c r="G2" t="inlineStr"><is><t>Quantidade</t></is></c></row>
            <row r="3"><c r="C3" t="inlineStr"><is><t>Dúvidas e Informações</t></is></c><c r="G3"><v>0</v></c></row>
            <row r="4"><c r="C4" t="inlineStr"><is><t>Check-Up</t></is></c><c r="G4"><v>0</v></c></row>
            <row r="5"><c r="C5" t="inlineStr"><is><t>Total Geral</t></is></c><c r="G5"><f>SUM(G3:G4)</f></c></row>
            <row r="8"><c r="C8" t="inlineStr"><is><t>CHECK-UP MULHER</t></is></c>
              <c r="D8" t="inlineStr"><is><t>Janeiro</t></is></c>
              <c r="G8" t="inlineStr"><is><t>Outubro</t></is></c></row>
            <row r="9"><c r="C9" t="inlineStr"><is><t>Solicitação</t></is></c>
              <c r="D9" t="inlineStr"><is><t>Quantidade</t></is></c>
              <c r="G9" t="inlineStr"><is><t>Quantidade</t></is></c></row>
            <row r="10"><c r="C10" t="inlineStr"><is><t>Check-Up Mulher</t></is></c><c r="G10"><v>0</v></c></row>
            <row r="11"><c r="C11" t="inlineStr"><is><t>Dúvidas e Informações</t></is></c><c r="G11"><v>0</v></c></row>
            <row r="12"><c r="C12" t="inlineStr"><is><t>Total Geral</t></is></c><c r="G12"><f>SUM(G10:G11)</f></c></row>
          </sheetData></worksheet>'''.encode("utf-8")
        pacote = BytesIO()
        caminho = "xl/worksheets/sheet1.xml"
        with ZipFile(pacote, "w", ZIP_DEFLATED) as z:
            z.writestr(caminho, xml)
        pacote.seek(0)
        geral = {10: {"duvidas e informacoes": 15, "check-up": 3}}
        recorte = {10: {"duvidas e informacoes": 5,
                        "check-up mulher": 2}}
        with ZipFile(pacote) as z:
            atualizado, _, _, totais_gerais, _ = _atualizar_aba(
                z, caminho, geral, {10})
            atualizado, _, _, totais_recorte, _ = _atualizar_aba(
                z, caminho, recorte, {10}, secao="CHECK-UP MULHER",
                original_xml=atualizado)
        ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
        root = ET.fromstring(atualizado)
        valores = {cell.get("r"): cell.find(f"{ns}v").text
                   for cell in root.findall(f".//{ns}c")
                   if cell.find(f"{ns}v") is not None}
        self.assertEqual(valores["G3"], "15")
        self.assertEqual(valores["G4"], "3")
        self.assertEqual(valores["G10"], "2")
        self.assertEqual(valores["G11"], "5")
        self.assertEqual(totais_gerais, {10: 18})
        self.assertEqual(totais_recorte, {10: 7})

    def test_topmed_secao_com_titulo_em_c33_e_linhas_35_a_37(self):
        xml = '''<?xml version="1.0" encoding="UTF-8"?>
        <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <dimension ref="C4:H37"/><sheetData>
            <row r="4"><c r="C4" t="inlineStr"><is><t>GERAL</t></is></c>
              <c r="D4" t="inlineStr"><is><t>Janeiro</t></is></c>
              <c r="G4" t="inlineStr"><is><t>Outubro</t></is></c></row>
            <row r="5"><c r="C5" t="inlineStr"><is><t>Solicitação</t></is></c>
              <c r="E5" t="inlineStr"><is><t>Quantidade</t></is></c>
              <c r="H5" t="inlineStr"><is><t>Quantidade2</t></is></c></row>
            <row r="6"><c r="C6" t="inlineStr"><is><t>Check-Up</t></is></c><c r="H6"><v>0</v></c></row>
            <row r="7"><c r="C7" t="inlineStr"><is><t>Total Geral</t></is></c><c r="H7"><f>SUM(H6:H6)</f></c></row>
            <row r="33"><c r="C33" t="inlineStr"><is><t>CHECK-UP MULHER</t></is></c></row>
            <row r="34"><c r="C34" t="inlineStr"><is><t>Solicitação</t></is></c>
              <c r="D34" t="inlineStr"><is><t>Janeiro</t></is></c>
              <c r="E34" t="inlineStr"><is><t>Quantidade</t></is></c>
              <c r="G34" t="inlineStr"><is><t>Outubro</t></is></c>
              <c r="H34" t="inlineStr"><is><t>Quantidade</t></is></c></row>
            <row r="35"><c r="C35" t="inlineStr"><is><t>Check-Up Mulher</t></is></c><c r="H35"><v>0</v></c></row>
            <row r="36"><c r="C36" t="inlineStr"><is><t>Dúvidas e Informações</t></is></c><c r="H36"><v>0</v></c></row>
            <row r="37"><c r="C37" t="inlineStr"><is><t>Total Geral</t></is></c><c r="H37"><f>SUM(H35:H36)</f></c></row>
          </sheetData></worksheet>'''.encode("utf-8")
        pacote = BytesIO()
        caminho = "xl/worksheets/sheet1.xml"
        with ZipFile(pacote, "w", ZIP_DEFLATED) as z:
            z.writestr(caminho, xml)
        pacote.seek(0)
        recorte = {10: {"check-up mulher": 2, "duvidas e informacoes": 5}}
        with ZipFile(pacote) as z:
            atualizado, _, _, totais, categorias = _atualizar_aba(
                z, caminho, recorte, {10}, secao="CHECK-UP MULHER")
        ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
        root = ET.fromstring(atualizado)
        valores = {cell.get("r"): cell.find(f"{ns}v").text
                   for cell in root.findall(f".//{ns}c")
                   if cell.find(f"{ns}v") is not None}
        self.assertEqual(valores["H35"], "2")
        self.assertEqual(valores["H36"], "5")
        self.assertEqual(totais, {10: 7})
        self.assertEqual(categorias, {"check-up mulher", "duvidas e informacoes"})


if __name__ == "__main__":
    unittest.main()
