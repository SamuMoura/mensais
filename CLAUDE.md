# CLAUDE.md — Automação do Relatório de Qualidade (RMS)

Contexto para agentes que trabalham neste repositório. O `README.md` é para o usuário final; detalhes técnicos ficam aqui.

## O que é

App desktop Windows (Tkinter + PyInstaller) que lê a base **ACIONAMENTOS** (e bases opcionais: Telefonia, Reclamações, NPS/CSAT, Análises Sinistros Pet) e grava os registros de **um cliente** numa **nova cópia `.xlsx`** do relatório de qualidade daquele cliente. Versão atual: `versao.py` (v1.1.0).

## Invariantes — nunca quebrar

1. **Entradas nunca são alteradas.** Toda gravação gera cópia nova; checagem SHA-256 (`validacao.entradas_inalteradas`) antes e depois.
2. **Sem saída parcial.** Monta tudo num arquivo temporário na pasta de destino e só publica com `os.replace` depois de validar ZIP + XML + `openpyxl.load_workbook`.
3. **Cliente (e grupo, quando exigido) é obrigatório.** Nunca misturar registros de clientes diferentes (`filtro.validar_selecao`, `filtro.verificar_resultado`).
4. **Gravação OOXML preservadora.** `gravacao.py` edita só o XML das abas/tabelas de destino. **Não** trocar por `openpyxl.save()` — isso remove formas, extensões e regras dos modelos reais.
5. **Cancelamento vira pendência** (exceção: FortBrasil, ver `processamento.py`/`frequencia.py`).
6. Git e versão: siga a seção **"Git, versão e release"** abaixo. Merge na `main`, tag e release só com autorização do Samuel.
7. Não colocar nomes, CPFs, protocolos ou comentários de bases reais em código, testes, commits ou docs. Testes usam dados sintéticos.

## Comandos

```bash
pip install -r requirements.txt -r requirements-dev.txt   # coverage e ruff
python -m unittest discover -s tests -v        # suíte oficial (CI)
python -m coverage run -m unittest discover -s tests && python -m coverage report --omit "tests/*"
ruff check --exclude venv .                    # lint (ainda não configurado no CI)
```

Build: `.github/workflows/build-windows.yml` (Windows, Python 3.12, PyInstaller com `AutomacaoRelatorios.spec`). Tag `v*` gera release.
`interface.py` precisa de Tkinter; em Linux sem Tk, teste só os módulos de domínio.

## Regras de negócio essenciais

- Origens: `ACIONAMENTOS`, `AGENDAMENTOS`, `TELESSAÚDE`, `CONTATO ATIVO E COBRANÇA` (com aliases, ex.: TELECONSULTAS).
- AGENDAMENTOS alimenta Agendamento **e** Atendimentos.
- Telessaúde: só a coluna `Data`. Grafia canônica do motivo: `CONSULTA TELESAÚDE` (um "s"); grafias parecidas viram pendência. Especialidade `Triagem` → Atendimentos; demais → Consultas Online.
- Contatos Ativos: só quando `Tipo Solicitação` normalizado é exatamente `contato ativo`.
- Comentários = Especialidade (motivos com especialidade) ou Submotivo (demais).
- Valores PNE (Agendamento, mensal e Resumido): a regra depende das colunas do **modelo**, por par. Com coluna PNE, 1:1; sem ela, o PNE prevalece se preenchido e zero conta como preenchido (`mapeamento.valor_com_pne`). Variações de cabeçalho: `mapeamento.normalizar_cabecalho`.
- CPF gravado como número; data como data.
- Regras específicas por cliente (TopMed Check-Up Mulher, Cardif BRB/NEON/MAGALU, Benemed, MOK, MIMO, FortBrasil) estão espalhadas por `frequencia.py`, `bases_nps.py`, `bases_adicionais.py`, `processamento.py`. Procure com `grep -n -i "<cliente>"` antes de mudar.
- NPS/CSAT: o bloco do cliente usa a contagem da aba de pesquisas; o **bloco geral** (rótulo `RMS GERAL`/`GERAL` no cabeçalho, ou tabela única sem rótulo decidida pela razão P+N+D do mês anterior ÷ total geral) recebe o quadro `Rede Mais Saúde` da aba **Consolidado** (`bases_nps._ler_quadros_nps`). No geral, Realizadas e a coluna Anual não são tocados. Santander soma os próprios quadros. Abas de detalhe geral (`Base NPS ... GERAL`) não são gravadas. **CSAT/Satisfação é manual** até a fase do CSAT.

## Git, versão e release

Repositório: https://github.com/SamuMoura/mensais (branch principal: `main`).

**Pode fazer sem perguntar**
- Commits nas branches de trabalho: um por tarefa, em pt-BR, começando pelo ID da tarefa (ex.: `T1.4: localizar LibreOffice no Program Files`). Testes verdes antes de cada commit.
- `git push` da branch de trabalho e abrir Pull Request para a `main` (`gh pr create`). O CI roda os testes e o build no PR.
- Atualizar a versão (regras abaixo) dentro da branch.

**Precisa de autorização do Samuel (pare e pergunte)**
- Merge na `main` (cada push na `main` gera build).
- Criar tag `v*` (publica um release no GitHub).
- Force-push, reescrever histórico, apagar branch remota.

**Versão:** uma atualização SemVer por PR, em commit separado. Procedimento completo na skill `versao` (`.claude/skills/versao/SKILL.md`).

## Convenções

- Código, mensagens e commits em português (pt-BR).
- Comparação de texto sempre via `texto.normalizar` (sem acento, minúsculas, espaços colapsados).
- GUI: trabalho pesado roda em thread via `App._executar` (`interface.py`); a thread nunca toca em widgets. `gravacao.py` tem um modo "em fluxo" para abas ≥ 20 MB.
- Mensagens ao usuário são explicativas e dizem o que fazer.
- Todo bug corrigido ganha teste de regressão com planilha sintética criada no próprio teste (ver `tests/test_gravacao.py`).
- Mudança de comportamento visível → atualizar `README.md`.

## Pontos frágeis conhecidos

- Funções muito longas: `gravacao._atualizar_planilha_em_fluxo`, `gravacao.gravar`, `bases_adicionais._mensais_telefone_aba`, `bases_nps.simular_nps`, `bases_nps.escrever_nps_xml`. Só refatorar com testes cobrindo antes.
- Cobertura (após a Fase 2): `relatorio_resumido.py` ~93%, `relatorio_lebes_pet.py` ~86%, `bases_adicionais.py` ~81%; total ~74%. Testes novos devem herdar de `unittest.TestCase`: o CI não roda funções no estilo pytest.
- Testes sintéticos não substituem a conferência visual final no Excel com modelos reais.
