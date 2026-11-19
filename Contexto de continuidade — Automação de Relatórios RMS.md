# Contexto de continuidade — Automação de Relatórios RMS

**Data de referência:** 19/11/2026  
**Idioma:** Português (Brasil)  
**Versão do projeto:** v1.0.5

## Objetivo

Dar continuidade à Automação de Relatórios RMS: processamento de bases de Acionamentos, Telefonia, Reclamações e NPS/CSAT; regras específicas de clientes; Relatório Resumido; e tela exclusiva para Assistência Pet da Lojas Lebes.

## Estado atual

A tela **Assistência Pet** é um fluxo mensal integrado em `interface.py`: recebe relatório de qualidade, ACIONAMENTOS obrigatório, Telefonia e Reclamações opcionais e a base Análises Sinistros Pet. Exige seleção explícita de cliente/grupo. As competências de **Dt Pagto** são carregadas logo após a seleção da base, sem depender da validação geral. Simula resultados agregados mensais e Pet e grava as duas etapas em uma única cópia `.xlsx`, com destino editável por **Salvar resultado como**. NPS/CSAT geral permanece manual. O campo Pet `Programa` recebe provisoriamente `PET LEBES`; um aviso de revisão é escrito em B3 quando a célula está livre. O agente deve conferir e corrigir o plano de cada registro no sistema.

O fluxo preserva os arquivos de entrada, bloqueia gravação quando já existem registros na competência Pet e monta a cópia completa em área temporária antes de publicá-la, evitando saídas parciais. Saídas existentes exigem confirmação. Erros de carregar clientes, validar, simular e gravar são tratados na própria tela Pet e aparecem no painel de resultado, sem remeter a uma aba Resumo que não existe nela. A tela não importa a base **Tele Consulta Pet**. A janela/EXE usam `RMS-logo.png` e `RMS-logo.ico`; a navegação Pet usa glifo genérico de cachorro, não a marca de um cliente.

Foi corrigido um problema no gravador OOXML: quando uma planilha convertida de XLSB contém linhas preformatadas esparsas, linhas novas faltantes agora são inseridas em ordem dentro de `sheetData`. Sem essa correção, leitores de planilha poderiam ignorar parte dos registros Pet.

Também foi corrigida a herança de estilos em novas linhas. Antes, o gravador copiava estilo somente das células não vazias da última linha: categorias sem valor nessa linha caíam no estilo padrão do workbook, que no modelo Lebes era de hora. Agora, o estilo por coluna é herdado inclusive de células vazias da última linha de dados; estilos errados de linhas pré-formatadas fora da área ocupada não entram no destino. Valores numéricos continuam armazenados como números e exibidos com a máscara monetária.

## Regras importantes já implementadas

- **Benemed:** mapeamento dos 24 planos para Base Reclamações; indicadores de volume corrigidos. Em Base Reclamações, podem ser incluídos os clientes BENEMED e E+SAUDE com os planos definidos pelo usuário.
- **MOK:** replicação de fórmulas mensais para SLAs de telefonia; “Satisfação com Telemedicina” usa a média entre satisfação com atendimento e com rede credenciada quando a linha existir.
- **Cardif:** roteamento de pesquisas NPS pelos planos BRB, NEON e MAGALU.
- **TopMed:** Check-Up Mulher aparece na tabela geral como Check-Up e também no recorte específico Check-Up Mulher; o plano é reconhecido com ou sem o sufixo final `- CHECK-UP`.
- **TopMed — reconhecimento da tabela:** o título do recorte Check-Up Mulher pode estar isolado em C33; a busca continua até o cabeçalho seguinte e aceita meses na própria linha de cabeçalho. Testes cobrem Check-Up Mulher na linha 35, Dúvidas e Informações na 36 e Total Geral na 37.
- **MIMO:** na aba Agendamento, `Comentários` recebe a especialidade.
- **Submotivo:** o destino `Sub Motivo da Solicitação` mapeia para `Submotivo Solicitação` na origem, nos destinos mensais aplicáveis.
- **Frequência:** “Elogio” entra em “Dúvidas e Informações”; quando não há linha Orçamentos, criar uma abaixo de Demais Agendamentos.
- **CSAT/NPS Geral:** permanecem manuais. Regras específicas de pesquisas elegíveis de cliente continuam no módulo `bases_nps.py`.
- **Aliases:** incluem abas como TELECONSULTAS e CONTATO ATIVO; CPF Titular tem mapeamento nas abas aplicáveis.

## Arquivos principais

- `interface.py`: interface Tkinter, navegação e fluxos Mensal, Resumido e Mensal Lebes Pet.
- `relatorio_lebes_pet.py`: validação, simulação, prevenção de duplicidade e gravação integrada mensal+Pet.
- `gravacao.py`: gravação OOXML preservadora e inserção ordenada de linhas ausentes.
- `bases_nps.py`, `bases_adicionais.py`, `frequencia.py`, `mapeamento.py`: regras e mapeamentos relacionados.
- `AutomacaoRelatorios.spec`, `RMS-logo.png/.ico`, `LojasLebes-Pet.png`: recursos do executável e da navegação.
- `tests/`: regressões dos fluxos, regras e escrita de planilhas.

## Verificações realizadas nesta atualização

- `python -m compileall -q .`: aprovado.
- `python -m pytest -q`: **62 passed, 17 subtests passed**.
- `python -m unittest discover -s tests -v`: **59 testes**, OK (17 subtestes contabilizados à parte pelo pytest).
- Corrigido o teste `tests/test_conversao.py`: compara a identidade do arquivo com `Path.samefile`, em vez de comparar a grafia do caminho, que pode variar no Windows entre alias 8.3 (`RUNNER~1`) e nome longo (`runneradmin`). O teste está em `tests/` para ser incluído por `unittest discover -s tests`, como no workflow.
- Homologação de gravação com o modelo XLSB e a base reais da Lebes em pasta temporária: 56 registros de 10/2026 foram gravados e reabertos; Programa e aviso de B3 conferidos; hashes dos arquivos de entrada permaneceram iguais.
- As planilhas reais não foram incluídas no pacote-fonte.
- Reprodução TopMed com os arquivos enviados: o app v1.0.3 exigia literalmente `- CHECK-UP`, mas a coluna Plano da base ACIONAMENTO contém `COMBO CHECK-UP MULHER INDIVIDUAL` sem o sufixo (3 registros CHECK-UP e 1 Dúvidas e Informações). A regra foi corrigida; a simulação agora forma o recorte `check-up mulher=3`, `dúvidas e informações=1`. Gravação em cópia temporária confirmou as células AE35=3 e AE36=1; os arquivos de entrada ficaram intactos.
- Reprodução da gravação Pet com a base e modelo enviados: o relatório de saída anterior tinha 46 células monetárias novas interpretadas como `datetime` pelo formato-hora do estilo padrão. Com a correção, 56 sinistros foram gravados temporariamente; as 56 células de valor não vazias permaneceram numéricas e com formato `R$`, nenhuma foi interpretada como data/hora, e os hashes dos arquivos de entrada permaneceram iguais.

## Limitações e próximos passos

- A interface compila, mas não foi possível instanciá-la visualmente neste sandbox porque o módulo Tkinter não está instalado. A compilação Windows do GitHub Actions deve ser executada no ambiente Windows do repositório; depois, revisar a tela e o ícone no Windows.
- A cópia real Pet de homologação foi temporária e não foi mantida no projeto. A conferência visual final do XLSX deve ser feita no Excel/LibreOffice pelo usuário ou operador.
- Não foi gerado relatório de cliente Mensal/Resumido arbitrariamente. A seleção de clientes permanece decisão do usuário.
- Próxima etapa de release: enviar as alterações ao repositório e criar a tag `v1.0.5` para acionar o workflow de build/release; nenhuma publicação ou tag foi criada nesta sessão.

## Controle

Não foi criado commit, tag ou release Git nesta etapa. Não alterar a versão oficial sem autorização do usuário. Não registrar nomes, CPFs, protocolos ou comentários de bases reais em mensagens ou arquivos de documentação.
