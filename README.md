# Automação do Relatório de Qualidade — Entrega 3 (seleção de cliente)

Aplicação local para validar e importar dados de `ACIONAMENTOS.xlsx` nas abas
`Detalhes Atendimentos`, `Detalhes Consultas Online`, `Detalhes Agendamento` e `Contatos Ativos` do Relatório de Qualidade.
O arquivo ACIONAMENTOS (bruto) contém vários clientes; **cada relatório é gerado para um único
cliente** (ou grupo de contratos), sem misturar dados de clientes diferentes.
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
2. Selecione o arquivo de origem ACIONAMENTOS (`.xlsx` ou `.xlsm`). A lista de clientes é carregada
   automaticamente (também há o botão **Carregar clientes**).
3. Escolha o **Cliente** na lista (digite parte do nome para filtrar). Para a **E+SAUDE**, escolha também
   o **grupo de contratos** (PLUGIN, 77MED, BENEMED ou BOAVI); nos demais clientes todos os contratos
   do cliente entram juntos.
4. Escolha o caminho da nova cópia `.xlsx` (o nome sugerido inclui o cliente).
5. Use **Validar arquivos**, depois **Simular importação**.
6. Revise o Resumo (inclui quantos registros de outros clientes foram ignorados), as abas de
   pré-visualização e as pendências; clique em **Gravar nova cópia** e confirme o cliente exibido.

A gravação só fica habilitada depois de uma simulação válida do cliente selecionado; trocar o cliente,
o grupo ou qualquer arquivo exige simular novamente. Se a saída já existir,
a aplicação solicita confirmação antes de substituí-la. Os arquivos de entrada não
são sobrescritos.

## Linha de comando

O cliente é **sempre obrigatório** em `--simular` e `--gravar`.

Listar os clientes (e grupos da E+SAUDE) do arquivo:

```bash
python main.py --listar-clientes ACIONAMENTOS.xlsx
```

Simular sem gravar:

```bash
python main.py --simular RELATORIO.xlsx ACIONAMENTOS.xlsx --cliente "CARDIF"
python main.py --simular RELATORIO.xlsx ACIONAMENTOS.xlsx --cliente "E+SAUDE" --grupo PLUGIN
```

Gravar uma nova cópia:

```bash
python main.py --gravar RELATORIO.xlsx ACIONAMENTOS.xlsx SAIDA.xlsx --cliente "CARDIF"
```

A CLI não sobrescreve uma saída existente, a menos que seja explicitamente usada
esta opção:

```bash
python main.py --gravar RELATORIO.xlsx ACIONAMENTOS.xlsx SAIDA.xlsx --cliente "CARDIF" --sobrescrever
```

## Testes

```bash
python -m unittest discover -s tests -v
```

## Módulos

| Arquivo | Responsabilidade |
|---|---|
| `main.py` | Ponto de entrada (interface, simulação ou gravação CLI) |
| `interface.py` | Seleção de arquivos e de cliente, pré-visualização, confirmação e gravação |
| `filtro.py` | Seleção de cliente/grupo, catálogo de clientes e trava contra mistura de clientes |
| `leitura.py` | Leitura (somente leitura) dos registros do ACIONAMENTOS |
| `validacao.py` | Abas e cabeçalhos obrigatórios; próxima linha livre dos destinos |
| `mapeamento.py` | Abas/colunas de origem e destino, aliases de cabeçalho, grupos de contratos e clientes sem relatório |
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

## Seleção de cliente e grupos

- Um relatório é de **um cliente**, com todos os contratos dele reunidos. A comparação usa o nome
  normalizado (sem acento, caixa, espaços ou tabulações; ex.: `\t+ SORRISOS` = `+ SORRISOS`).
- **E+SAUDE** é a exceção: o relatório é por grupo de contratos, definidos em
  `GRUPOS_POR_CLIENTE` (`mapeamento.py`):
  `PLUGIN` (contratos que contêm "PLUGIN"), `77MED` (iniciam com "77MED" + `UBS DIGITAL SÃO CAETANO DO SUL`),
  `BENEMED` e `BOAVI`. Os demais contratos da E+ (ex.: `INSTITUCIONAL 77SEG`, `FORT SERV…`, `E+SAUDE`)
  **não têm relatório** e são ignorados.
- **CASOS 99** não gera relatório próprio (`CLIENTES_SEM_RELATORIO`) e não aparece na lista. No futuro
  seus registros poderão ser incorporados ao cliente correspondente (ex.: ENEL X 99 → ENEL X).
- O filtro é aplicado na leitura, antes de qualquer regra. Depois, uma verificação independente
  (`filtro.verificar_resultado`) garante que nenhuma linha destinada ao relatório é de outro cliente.
- **Alerta de relatório trocado:** se o relatório já tem histórico e nenhum dos `Programa` (= Plano) do
  cliente selecionado existe nele, a simulação e a confirmação de gravação exibem um alerta.
- `Tipo Solicitação` igual a `CANCELAMENTO` (igualdade exata, normalizada) vai para as **pendências** e
  não é gravado, em qualquer aba de origem.
- A aba `AGENDAMENTO STATUS REAL` é ignorada. As colunas `Cliente`/`Cliente Contrato` (`CLIENTE`/`CONTRATO`
  na telessaúde) passaram a ser obrigatórias em todas as abas de origem.
- Dados reais ficam fora do git (`dados/` no `.gitignore`).

## Validação com os dados enviados

Com o arquivo **bruto** (19.697 registros, 71 clientes), a seleção `E+SAUDE › BENEMED` leu 183 de
ACIONAMENTO, 446 de AGENDAMENTO, 1.102 de TELESSAÚDE e 79 de CONTATO ATIVO E COBRANÇA, exatamente os totais
do ACIONAMENTOS de exemplo. Gravando a partir do bruto, as abas Detalhes Atendimentos (5.543 linhas),
Consultas Online (1.152) e Agendamento (1.581) ficaram idênticas à saída gerada a partir do exemplo, exceto
Nome/CPF (dados censurados no bruto). Em Contatos Ativos há 12 linhas a menos: eram contatos de outros
contratos da E+ (PLUGIN, 77MED, UBS DIGITAL) que o exemplo trazia misturados no Benemed.
Os totais lidos por cliente coincidem com o catálogo para ENEL X, CARDIF, MEDICFÁCIL e para os grupos
PLUGIN, 77MED e BOAVI da E+SAUDE.
