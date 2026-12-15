# Automação do Relatório de Qualidade

**Versão v1.0.11**

Aplicativo para Windows que importa os registros da base **ACIONAMENTOS** para o relatório de qualidade de um cliente, sempre em uma **nova cópia `.xlsx`**. Os arquivos originais nunca são alterados.

## Instalação

1. Baixe e extraia o arquivo `AutomacaoRelatorios-windows.zip`.
2. Abra `AutomacaoRelatorios.exe`. Não é preciso instalar Python.

## Antes de começar

Tenha em mãos:

- o **relatório-modelo** do cliente (`.xlsx`, `.xlsm` ou `.xlsb`);
- o arquivo **ACIONAMENTOS** (`.xlsx`, `.xlsm` ou `.xlsb`).

> Se o modelo for `.xlsb`, o **LibreOffice** precisa estar instalado para gravar. Sem ele, salve o modelo como `.xlsx` no Excel antes de usar o aplicativo.

## Passo a passo — relatório mensal

1. Selecione o **relatório-modelo** e o arquivo **ACIONAMENTOS**.
2. Clique em **Carregar clientes** e escolha o **cliente**. Para E+ Saúde e Cardif, escolha também o **grupo de contratos**.
3. Clique em **Validar arquivos** e depois em **Simular importação**. Revise o resumo, as prévias e as pendências.
4. Informe o caminho de saída (`.xlsx`) e clique em **Gravar nova cópia**. Confirme a gravação; se o arquivo já existir, será pedida uma segunda confirmação para substituí-lo.

Se precisar de um `.xlsb` final, abra a cópia gerada no Excel e salve nesse formato.

## Assistência Pet

1. Abra **Assistência Pet** e selecione o relatório de qualidade, a base **ACIONAMENTOS** e a exportação **Análises Sinistros**. **Telefonia** e **Reclamações** são opcionais.
2. Carregue os clientes e selecione o cliente e o grupo, quando solicitado.
3. Clique em **Validar** e em **Simular processamento** para conferir os totais mensais e Pet.
4. Informe **Salvar resultado como** e clique em **Gravar nova cópia XLSX**. A cópia traz o relatório mensal e a aba **Reembolsos Pet**.

Pontos de atenção:

- Se a competência Pet escolhida já tiver registros, a gravação é bloqueada para evitar duplicidade.
- O programa provisório é gravado como **PET <CLIENTE>**, usando o nome do cliente selecionado (por exemplo, **PET LEBES**), com um aviso de revisão na célula **B3**. **Confira e corrija o plano de cada registro no sistema** antes de finalizar.
- Esta tela não lê a base de **NPS/CSAT**: preencha o NPS/CSAT do relatório manualmente.
- A base **Tele Consulta Pet** não é importada por esta tela.

## Regras que você deve conhecer

- Escolher **cliente** (e **grupo**, quando houver) é obrigatório, para que dados de clientes diferentes não se misturem.
- Registros de **cancelamento** não são gravados: aparecem como **pendências** para tratamento manual.
  Exceção: para **FortBrasil**, registros de cancelamento são gravados normalmente.
- **Contatos Ativos** recebem apenas registros cujo tipo de solicitação é exatamente *Contato Ativo*.
- Em **TopMed**, os planos *Combo Check-Up Mulher* (Familiar e Individual) entram no recorte Check-Up Mulher, com ou sem o sufixo `- CHECK-UP`.
- Em **TELESSAÚDE**, é usada somente a coluna **Data**.
- Em **Agendamento**, os valores **PNE** da base (`Valor Particular - PNE` e `Valor RMS - PNE`) seguem o modelo do relatório. Se o modelo tem essas colunas, cada valor vai para a sua. Se não tem, o valor PNE é gravado na coluna normal quando estiver preenchido, inclusive com zero.
- Em **Telefonia**, se a base tiver a coluna **Cliente**, só entram as chamadas do cliente selecionado. Chamadas de outros clientes ficam de fora, com aviso. Se nenhuma for do cliente, os indicadores não são atualizados. Sem essa coluna (ou com ela vazia), todas as chamadas são consideradas.
- Em **NPS/CSAT** (base opcional do relatório mensal):
  - O **bloco do cliente** recebe Promotores, Neutros e Detratores contados na aba de pesquisas da base.
  - O **bloco geral** (tabela com **RMS GERAL** no cabeçalho) recebe os números do quadro **Rede Mais Saúde** da aba **Consolidado** do arquivo de NPS. Respondidas, NPS e % de aderência viram fórmulas. **Realizadas** e a coluna **Anual** não são alteradas: preencha Realizadas quando o número chegar.
  - Uma tabela única **sem rótulo** (cabeçalho vazio ou `Coluna1`) é reconhecida pelo tamanho dos números do mês anterior: perto do total geral é o bloco geral; bem menor é o bloco do cliente. Se não der para decidir, o bloco fica manual e um aviso explica o que fazer (por exemplo, escrever **RMS GERAL** ou o nome do cliente no cabeçalho).
  - No **Santander**, a tabela recebe a soma dos quadros do Santander da aba **Consolidado**.
  - Se o mês do quadro for diferente do mês da base, o bloco não é alterado e aparece um aviso.
  - **CSAT/Satisfação** continua manual, inclusive a coluna Satisfação com Telemedicina do detalhe.
- No **Relatório Resumido**, as datas são sempre gravadas como data, mesmo que o modelo esteja em formato Geral ou Texto.

## Dicas e solução de problemas

- Se alterar um arquivo de entrada ou o cliente, valide/simule novamente.
- Erros de validação, simulação e gravação aparecem no painel de resultado da própria tela.
- Uma falha nunca deixa uma cópia parcial: o arquivo de saída só é criado se tudo for concluído.
- Antes de enviar o relatório ao cliente, faça a **conferência visual final no Excel** (aparência e objetos específicos de cada modelo).

## Suporte

Em caso de dúvida ou erro, informe a versão do aplicativo (v1.0.11), o cliente selecionado e a mensagem exibida no painel de resultado. Não envie nomes, CPFs ou protocolos reais.
