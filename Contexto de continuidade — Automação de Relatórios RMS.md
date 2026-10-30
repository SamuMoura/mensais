# Contexto de continuidade — Automação de Relatórios RMS

**Data de referência:** 29/10/2026  
**Idioma de trabalho:** Português (Brasil)  
**Versão do aplicativo:** v1.0.1 (mantida; não foi criada nova versão)

## Objetivo do projeto

Evoluir a Automação de Relatórios RMS para processar bases de Acionamentos, Reclamações, Telefonia e NPS/CSAT, preservando os modelos Excel e as regras específicas de cada cliente. Também foi criada a modalidade **Relatório Resumido**, independente do Relatório Mensal na navegação lateral.

## Estado atual

A implementação de NPS/CSAT e a geração do Relatório Resumido estão conectadas no código-fonte. A base consolidada e o modelo XLSX canônico do Resumido foram recebidos e validados estruturalmente. Os arquivos reais foram analisados por contagens agregadas; **nenhum relatório de cliente real foi gerado nesta execução**, porque a seleção de clientes deve ser feita pelo usuário. A próxima etapa principal é a homologação visual no Excel de uma cópia que o usuário gerar.

A suíte foi atualizada para **71 testes aprovados**. Também passou a compilação Python dos módulos e testes; o ZIP-fonte foi verificado com `unzip -t`.

## Arquivos principais

Código-fonte:

- Diretório do projeto: `/home/ubuntu/work/mensais-main-update/mensais-main`
- NPS/CSAT, cálculo, elegibilidade e gravação OOXML: `bases_nps.py`
- Bases adicionais e orquestração da gravação: `bases_adicionais.py`
- Relatório Resumido — leitura, classificação, filtro, simulação e gravação: `relatorio_resumido.py`
- Interface Tkinter, navegação lateral e ações: `interface.py`
- README atualizado: `README.md`
- Testes: `tests/test_bases_nps.py` e `tests/test_relatorio_resumido.py` (além da suíte existente)

Base e modelo recebidos para o Relatório Resumido:

- Base consolidada: `/home/ubuntu/work/resumido-input/resumido/Base_Consolidada-Origem.xlsx`
- Modelo canônico: `/home/ubuntu/work/resumido-input/resumido/Relatório Resumido Setembro 2026 - Canônico.xlsx`
- O ZIP original recebido foi `/home/ubuntu/upload/resumido.zip`.

Entregáveis atualizados:

- Pacote-fonte: `/home/ubuntu/work/AutomacaoRelatorios-v1.0.1-NPS-Resumo.zip`
- Regras em Markdown: `/home/ubuntu/work/Levantamento_e_Regras_Pendencias_NPS_CSAT_RMS_2026-10-28.md`
- Regras em Word: `/home/ubuntu/work/Levantamento_e_Regras_Pendencias_NPS_CSAT_RMS_2026-10-28.docx`
- Regras em PDF: `/home/ubuntu/work/Levantamento_e_Regras_Pendencias_NPS_CSAT_RMS_2026-10-28.pdf`
- Status do projeto: `/home/ubuntu/work/STATUS_NPS_RESUMIDO_RMS_2026-10-28.md`

O pacote-fonte contém o código e os testes atualizados, mas não inclui os arquivos Excel fornecidos pelo usuário.

## Relatório Resumido — regras e validação

Decisões confirmadas pelo usuário:

1. A saída contém somente os cabeçalhos e os dados da competência atual; não carrega linhas históricas de outros meses.
2. O seletor de cliente fica em tela independente na barra lateral e admite seleção múltipla, lista rolável e ações **Selecionar todos/Limpar**.
3. Se nenhum cliente estiver selecionado, **não gerar para nenhum**. Não interpretar seleção vazia como “todos”.
4. Cada cliente escolhido inclui todos os seus contratos/planos. Não unir clientes por similaridade.
5. A validação de arquivos deve informar se base e modelo estão funcionais antes de habilitar a geração.

Validação agregada dos arquivos canônicos:

- Competência única: **09/2026**.
- Base: **19.700 registros** e **71 clientes distintos**.
- Classificação agregada: `ATENDIMENTO` 3.716; `CONTATO ATIVO` 477; `AGENDAMENTO` 2.669; `TELESSAÚDE` 12.838; total 19.700; nenhuma pendência de mapeamento nessa validação.
- Abas de origem reconhecidas: `ACIONAMENTO`, `CONTATO ATIVO E COBRANÇA`, `AGENDAMENTO`, `TELESSAÚDE` e `AGENDAMENTO STATUS REAL`.
- `AGENDAMENTO STATUS REAL` é suplemento: correlacionar por **Protocolo**, atualizar status dos protocolos já presentes sem duplicá-los e acrescentar somente protocolos exclusivos.
- A geração produz uma nova cópia, preserva cabeçalhos/estilos do modelo e remove as linhas históricas.

O fluxo da tela valida base/modelo, carrega clientes, habilita geração apenas com arquivos validados e pelo menos um cliente marcado, abre diálogo para escolher o destino e grava em segundo plano. Se a seleção estiver vazia, o botão permanece desabilitado e a função de gravação também rejeita a seleção vazia.

## NPS/CSAT — regras implementadas

- Competência baseada em **Data da Pesquisa**; processamento NPS é opcional.
- NPS em pontos de **-100 a 100**; notas `-` são excluídas do detalhe e dos cálculos.
- Blocos `Geral`/`RMS Geral` ficam manuais. Bloco explicitamente rotulado para o cliente pode ser elegível; fallback de similaridade usa limite inclusivo de 5%. Santander é exceção. Cardif continua sem importação.
- `Qtde. de tentativa de pesquisas` usa o Total Geral mensal da Frequência. Para 77MED, usa a soma de Orientação Saúde (Triagem) + Teleconsultas. Santander e MOK priorizam `% Frequencia Serviço`.
- `Solicitação` recebe `Teleconsulta` quando a coluna existir. CPF e Comentário(s) são gravados conforme autorizados; Nome permanece em branco. Em Marisa, `Programa` recebe `Plano`.
- Notas individuais de atendimento/credenciado são copiadas quando disponíveis. Satisfação Telemedicina é a média individual arredondada para cima.
- Médias do resumo para Atendimento/Credenciado são convertidas a pontos por `média × 20`. Fórmulas anuais existentes são preservadas. Fórmulas mensais de Satisfação Geral têm proteção para ausência de notas.
- Benemed repõe fórmulas mensais em `Indicadores Mensais`.

### Instrução MOK confirmada em 29/10

O texto integral reenviado pelo usuário foi:

> “MOK: É possível preencher o restante dos dados ‘SLAs Mensal 2026’ conservando as fórmulas já utilizadas nas outras colunas. ‘% de aderência das respostas’ replique as fórmulas das outras colunas. ‘Satisfação Geral’, deve ser uma média dos índices de satisfação. Não foram preenchidos os dados de ‘Qtde. de pesquisas realizadas’ e ‘% de aderência das respostas’.”

Comportamento implementado:

- `Qtde. de pesquisas realizadas` recebe o Total Geral do mês em `% Frequencia Serviço`.
- `Qtde. de pesquisas respondidas` é preenchida com as respostas válidas disponíveis.
- `% de aderência das respostas` recebe fórmula mensal equivalente às demais colunas (respondidas ÷ realizadas).
- `Satisfação Geral` é a média dos índices de satisfação do mês.
- Na aba `SLAs Mensal 2026`, NPS e Satisfação Geral são vinculados ao resumo NPS/CSAT.
- As atualizações do resumo MOK também ocorrem quando não há registros elegíveis para a Base NPS detalhada; isso é importante porque a amostra real disponível não tinha registros MOK.

## Testes e comandos

No diretório do projeto:

```bash
python -m py_compile *.py tests/*.py
python -m unittest discover -s tests -v
```

Resultado em 29/10/2026: **71 testes passaram**. Há teste sintético que grava o Relatório Resumido selecionado e confirma ausência de histórico, cabeçalhos/estilos preservados e atualização de status por Protocolo. Há teste MOK sem detalhe que confirma Total Geral, respostas iguais a zero, fórmula de aderência, Satisfação Geral e vínculos com `SLAs Mensal 2026`.

O ZIP entregue foi verificado com:

```bash
unzip -t /home/ubuntu/work/AutomacaoRelatorios-v1.0.1-NPS-Resumo.zip
```

## Próximos passos recomendados

1. Aguardar/receber do usuário a seleção dos clientes do Relatório Resumido — não escolher clientes arbitrariamente.
2. Orientar o usuário a abrir **Relatório Resumido**, selecionar a base consolidada e o modelo, carregar a lista de clientes, marcar os desejados, validar e gerar uma cópia nova.
3. Após receber a cópia gerada (ou relatório de homologação), conferir visualmente no Excel estilos, cabeçalhos, contagens e recálculo das fórmulas; a validação visual do Excel não foi realizada nesta execução.
4. Se qualquer código mudar, reexecutar compilação e os 71 testes antes de reconstruir o pacote; não atualizar o número da versão sem solicitação/autorização do usuário.
5. Manter as planilhas reais anexadas fora de pacotes de distribuição e não reproduzir CPF, nomes, protocolos ou comentários em mensagens/documentação.

## Observações de controle

- Não foi criado commit, tag ou publicação Git nesta etapa.
- A versão oficial permanece **v1.0.1**.
- O arquivo real do Relatório Resumido ainda não foi gerado, pois a escolha de clientes pertence ao usuário.
- As contagens acima são agregadas e servem à validação; não são uma amostra nem exposição de linhas individuais.
