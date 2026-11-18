# Contexto de continuidade — Automação de Relatórios RMS

**Data de referência:** 18/11/2026  
**Idioma:** Português (Brasil)  
**Versão do aplicativo:** v1.0.1 (mantida; não houve autorização para alterar a versão)

## Objetivo

Dar continuidade à Automação de Relatórios RMS: processamento de bases de Acionamentos, Telefonia, Reclamações e NPS/CSAT; regras específicas de clientes; Relatório Resumido; e tela exclusiva para Assistência Pet da Lojas Lebes.

## Estado atual

A tela **Assistência Pet** agora é um fluxo mensal integrado em `interface.py`: recebe relatório de qualidade, ACIONAMENTOS obrigatório, Telefonia e Reclamações opcionais e a base Análises Sinistros Pet. Exige seleção explícita de cliente/grupo, permite escolher a competência pela **Dt Pagto**, simula resultados agregados mensais e Pet e grava as duas etapas em uma única cópia `.xlsx`. NPS/CSAT geral permanece manual. O campo Pet `Programa` recebe provisoriamente `PET LEBES`; um aviso de revisão é escrito em B3 quando a célula está livre. O agente deve conferir e corrigir o plano de cada registro no sistema.

O fluxo preserva os arquivos de entrada, bloqueia gravação quando já existem registros na competência Pet e monta a cópia completa em área temporária antes de publicá-la, evitando saídas parciais. Saídas existentes exigem confirmação. A tela não importa a base **Tele Consulta Pet**. Corrigida a identidade visual: a janela/EXE usam `RMS-logo.png` e `RMS-logo.ico`; a logo Lebes vinho (`LojasLebes-Pet.png`) substitui o glifo no item Assistência Pet da navegação.

Foi corrigido um problema no gravador OOXML: quando uma planilha convertida de XLSB contém linhas preformatadas esparsas, linhas novas faltantes agora são inseridas em ordem dentro de `sheetData`. Sem essa correção, leitores de planilha poderiam ignorar parte dos registros Pet.

## Regras importantes já implementadas

- **Benemed:** mapeamento dos 24 planos para Base Reclamações; indicadores de volume corrigidos. Em Base Reclamações, podem ser incluídos os clientes BENEMED e E+SAUDE com os planos definidos pelo usuário.
- **MOK:** replicação de fórmulas mensais para SLAs de telefonia; “Satisfação com Telemedicina” usa a média entre satisfação com atendimento e com rede credenciada quando a linha existir.
- **Cardif:** roteamento de pesquisas NPS pelos planos BRB, NEON e MAGALU.
- **TopMed:** Check-Up Mulher aparece na tabela geral como Check-Up e também no recorte específico Check-Up Mulher; não é uma duplicação artificial do total geral.
- **MIMO:** na aba Agendamento, `Comentários` recebe a especialidade.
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
- `python -m pytest -q`: **59 passed, 17 subtests passed**.
- `python -m unittest discover -s tests -v`: **54 testes**, OK (17 subtestes contabilizados à parte).
- Homologação de gravação com o modelo XLSB e a base reais da Lebes em pasta temporária: 56 registros de 10/2026 foram gravados e reabertos; Programa e aviso de B3 conferidos; hashes dos arquivos de entrada permaneceram iguais.
- As planilhas reais não foram incluídas no pacote-fonte.

## Limitações e próximos passos

- A interface compila, mas não foi possível instanciá-la visualmente neste sandbox porque o módulo Tkinter não está instalado. A compilação Windows do GitHub Actions deve ser executada no ambiente Windows do repositório; depois, revisar a tela e o ícone no Windows.
- A cópia real Pet de homologação foi temporária e não foi mantida no projeto. A conferência visual final do XLSX deve ser feita no Excel/LibreOffice pelo usuário ou operador.
- Não foi gerado relatório de cliente Mensal/Resumido arbitrariamente. A seleção de clientes permanece decisão do usuário.
- Próxima entrega: pacote-fonte ZIP atualizado, sem bases/planilhas reais, caches ou `.git`.

## Controle

Não foi criado commit, tag ou release Git nesta etapa. Não alterar a versão oficial sem autorização do usuário. Não registrar nomes, CPFs, protocolos ou comentários de bases reais em mensagens ou arquivos de documentação.
