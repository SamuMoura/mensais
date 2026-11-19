import mapeamento


def test_sub_motivo_da_solicitacao_mapeia_submotivo_da_base():
    for destino in ("ATENDIMENTOS", "AGENDAMENTO", "CONTATOS_ATIVOS"):
        assert mapeamento.campo_gravacao(
            destino, "Sub Motivo da Solicitação") == "submotivo"
        assert mapeamento.campo_gravacao(
            destino, "Sub-Motivo da Solicitação") == "submotivo"
