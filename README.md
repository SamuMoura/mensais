# Automação do Relatório de Qualidade — Entrega 2

Aplicação local para validar e importar dados de `ACIONAMENTOS.xlsx` nas abas
`Detalhes Atendimentos`, `Detalhes Consultas Online`, `Detalhes Agendamento` e `Contatos Ativos` do Relatório de Qualidade.
A importação é **acrescentada** abaixo dos dados existentes e gera uma nova cópia
`.xlsx`; os arquivos de entrada permanecem intactos.

## Requisitos

- Python 3.10+ (com Tkinter para a interface gráfica; o instalador oficial do Windows inclui Tkinter)
- `pip install -r requirements.txt`

## Como usar — interface gráfica

```bash
python main.py
```

1. Selecione o Relatório de Qualidade (`.xlsx`; converta o `.xlsb` no Excel com **Salvar como**).
2. Selecione o arquivo de origem ACIONAMENTOS (`.xlsx` ou `.xlsm`).
3. Escolha o caminho da nova cópia `.xlsx`.
4. Use **Validar arquivos**, depois **Simular importação**.
5. Revise as abas de pré-visualização e clique em **Gravar nova cópia**.

A gravação só fica habilitada depois de uma simulação válida. Se a saída já existir,
a aplicação solicita confirmação antes de substituí-la. Os arquivos de entrada não
são sobrescritos.

## Linha de comando

Simular sem gravar:

```bash
python main.py --simular RELATORIO.xlsx ACIONAMENTOS.xlsx
```

Gravar uma nova cópia:

```bash
python main.py --gravar RELATORIO.xlsx ACIONAMENTOS.xlsx SAIDA.xlsx
```

A CLI não sobrescreve uma saída existente, a menos que seja explicitamente usada
esta opção:

```bash
python main.py --gravar RELATORIO.xlsx ACIONAMENTOS.xlsx SAIDA.xlsx --sobrescrever
```

## Testes

```bash
python -m unittest discover -s tests -v
```

## Módulos

| Arquivo | Responsabilidade |
|---|---|
| `main.py` | Ponto de entrada (interface, simulação ou gravação CLI) |
| `interface.py` | Seleção de arquivos, pré-visualização, confirmação e gravação |
| `validacao.py` | Abas e cabeçalhos obrigatórios; próxima linha livre dos destinos |
| `mapeamento.py` | Abas/colunas de origem e destino e aliases de cabeçalho |
| `regras.py` | Comentários (4.1), classificação da telessaúde e pendências |
| `processamento.py` | Leitura, conversão (CPF numérico, datas), classificação e resumo |
| `gravacao.py` | Criação atômica da cópia XLSX, inclusão de linhas e expansão de tabelas |
| `texto.py` | Normalização de texto (sem acento/caixa/espaços) |

## Decisões e compatibilidade

- Cabeçalhos localizados por nome normalizado, sem depender da posição, caixa ou acentos.
- Origens lidas: `ACIONAMENTOS`, `AGENDAMENTOS`, `TELESSAÚDE` e `CONTATO ATIVO E COBRANÇA`.
- Na aba Online, o valor de Tipo Usuário (Titular/Dependente) ocupa o campo lógico `Benemed`; o projeto aceita tanto esse cabeçalho como `Tipo Usuário` no relatório.
- `Observação` recebe o texto de `Status` exatamente como aparece na origem.
- CPF numérico é gravado como número; CPF mascarado continua texto com aviso. Datas são armazenadas como datas Excel.
- Motivo vazio, telessaúde sem especialidade, grafia suspeita de “Triagem” ou grafia divergente do motivo de telessaúde ficam como pendências, sem gravação.
- Especialidades já presentes no relatório são tratadas como conhecidas. Uma especialidade nova segue para Consultas Online e gera aviso.
- Registros da origem `AGENDAMENTOS` continuam incluídos em `Detalhes Atendimentos` e também são copiados para `Detalhes Agendamento`.
- A origem `CONTATO ATIVO E COBRANÇA` é importada para `Contatos Ativos` somente quando `Tipo Solicitação`, após normalização, for igual a `CONTATO ATIVO`. O mapeamento usa `Data Criação` → `Data`, `Protocolo` → `Protocolo`, `Canal Contato` → `Canal de Contato`, `Plano` → `Programa`, `Tipo Solicitação` → `Motivo do contato` e `Comentário` → `Comentários`, além de Nome, CPF, Cidade e UF.
- Em `Detalhes Agendamento`, `Data de Resposta` recebe `Data Envio Ao Cliente`, o SLA textual é convertido para dias úteis, `Valor E+` recebe `Valor Rede Mais` e a redução é calculada com a fórmula da tabela.
- A gravação altera somente o XML das quatro abas de destino, as referências das tabelas afetadas e, quando necessário, o estilo de data. Os outros componentes do pacote XLSX (imagens, abas, relações e extensões que o openpyxl não suporta) são preservados sem regravar a pasta inteira.
- O serializador preserva as declarações de namespace referidas por `mc:Ignorable`; removê-las fazia o Excel reparar/remover as duas abas editadas.
- Nas linhas vazias pré-formatadas, os estilos são herdados da última linha de dados por coluna para evitar que valores numéricos e textos sejam exibidos com formatos de hora.
- Para preservar a estrutura do relatório, o arquivo de entrada deve ser `.xlsx`; o `.xlsb` precisa ser convertido antes.

## Validação com os dados enviados

A simulação com os dados originais leu **1.822 registros**: 183 de ACIONAMENTOS,
446 de AGENDAMENTOS, 1.102 de TELESSAÚDE e 91 de CONTATO ATIVO E COBRANÇA.
Classificou 1.368 para Detalhes Atendimentos, 363 para
Detalhes Consultas Online e copiou os 446 registros de AGENDAMENTOS para
Detalhes Agendamento (além de incluí-los em Detalhes Atendimentos) e os 91
contatos filtrados para Contatos Ativos, sem pendências. As especialidades que ainda não
constam no relatório de referência (Nutrição e Alergia e Imunologia) seguem para
Consultas Online com avisos de revisão.
