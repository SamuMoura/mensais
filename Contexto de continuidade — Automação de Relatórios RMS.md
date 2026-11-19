# Contexto de continuidade — Automação de Relatórios RMS

**Data de referência:** 19/11/2026  
**Idioma:** Português (Brasil)  
**Versão do projeto:** v1.0.5

> Documento para desenvolvedor/agente. O `README.md` é voltado ao usuário final e **não** contém detalhes técnicos: tudo o que é de backend, build, testes e CLI está aqui.

## Objetivo

Dar continuidade à Automação de Relatórios RMS: processamento de bases de Acionamentos, Telefonia, Reclamações e NPS/CSAT; regras específicas de clientes; Relatório Resumido; e tela exclusiva para Assistência Pet da Lojas Lebes.

## Stack e requisitos

- Python 3.10+ (build oficial com Python 3.12); Tkinter para a interface (já incluso no Python oficial para Windows).
- `requirements.txt`: `openpyxl`, `pandas`, `python-calamine`, `numpy`.
- Leitura/simulação: pandas com engine **Calamine** (valores das planilhas). Aceita origem e relatório `.xlsx`, `.xlsm`, `.xlsb`.
- Validação XLSX: descoberta de tabelas e fórmulas por leitura incremental do XML, sem carregar a pasta inteira nem percorrer a cauda de formatação residual.
- Gravação: somente em `.xlsx`, alterando apenas os XMLs das abas/tabelas de destino, para preservar componentes não suportados por outras bibliotecas. Usa os cabeçalhos efetivamente encontrados; campos inexistentes no layout não são gravados.
- Os quatro modelos (incluindo MedicFacil e Supermercado Lopes, em `.xlsb`) preservam seus layouts e são reconhecidos por títulos de abas e cabeçalhos, sem ordem fixa de colunas.
- Não há gravação direta em `.xlsb` nem dependência de Excel COM/`pywin32`. Para modelo `.xlsb`, o LibreOffice converte apenas para uma cópia temporária `.xlsx` durante a gravação; o original é preservado. Sem LibreOffice, o usuário salva o modelo como `.xlsx` manualmente. A conversão da saída para XLSB fica por conta do usuário.
- Arquivos de entrada nunca são alterados; falhas não publicam cópia parcial.

## Execução e CLI

```bash
python main.py                      # interface gráfica
python main.py --listar-clientes ACIONAMENTOS.xlsb
python main.py --simular RELATORIO.xlsb ACIONAMENTOS.xlsx --cliente "MEDICFACIL"
python main.py --simular RELATORIO.xlsx ACIONAMENTOS.xlsx --cliente "E+SAUDE" --grupo 77MED
python main.py --gravar RELATORIO.xlsx ACIONAMENTOS.xlsx SAIDA.xlsx --cliente "CLIENTE"
```

`--cliente` é obrigatório em `--simular` e `--gravar`. `--gravar` aceita modelo `.xlsx`/`.xlsb` e saída `.xlsx`. Gravação exige confirmação explícita (segunda confirmação se o destino existir).

## Estado atual

A tela **Assistência Pet** é um fluxo mensal integrado em `interface.py`: recebe relatório de qualidade, ACIONAMENTOS obrigatório, Telefonia e Reclamações opcionais e a base Análises Sinistros Pet. Exige seleção explícita de cliente/grupo. As competências de **Dt Pagto** são carregadas logo após a seleção da base, sem depender da validação geral. Simula resultados agregados mensais e Pet e grava as duas etapas em uma única cópia `.xlsx`, com destino editável por **Salvar resultado como**. NPS/CSAT geral permanece manual. O campo Pet `Programa` recebe provisoriamente `PET LEBES`; um aviso de revisão é escrito em B3 quando a célula está livre. O agente deve conferir e corrigir o plano de cada registro no sistema.

O fluxo preserva os arquivos de entrada, bloqueia gravação quando já existem registros na competência Pet e monta a cópia completa em área temporária antes de publicá-la, evitando saídas parciais. Saídas existentes exigem confirmação. Erros de carregar clientes, validar, simular e gravar são tratados na própria tela Pet e aparecem no painel de resultado, sem remeter a uma aba Resumo que não existe nela. A tela não importa a base **Tele Consulta Pet**. A janela/EXE usam `RMS-logo.png` e `RMS-logo.ico`; a navegação Pet usa glifo genérico de cachorro, não a marca de um cliente.

Foi corrigido um problema no gravador OOXML: quando uma planilha convertida de XLSB contém linhas preformatadas esparsas, linhas novas faltantes agora são inseridas em ordem dentro de `sheetData`. Sem essa correção, leitores de planilha poderiam ignorar parte dos registros Pet.

Também foi corrigida a herança de estilos em novas linhas. Antes, o gravador copiava estilo somente das células não vazias da última linha: categorias sem valor nessa linha caíam no estilo padrão do workbook, que no modelo Lebes era de hora. Agora, o estilo por coluna é herdado inclusive de células vazias da última linha de dados; estilos errados de linhas pré-formatadas fora da área ocupada não entram no destino. Valores numéricos continuam armazenados como números e exibidos com a máscara monetária.

## Regras de negócio

**Origens e gerais**

- Origens: `ACIONAMENTOS`, `AGENDAMENTOS`, `TELESSAÚDE` e `CONTATO ATIVO E COBRANÇA`.
- `AGENDAMENTOS` pode alimentar Atendimentos e Agendamentos, conforme a classificação atual.
- TELESSAÚDE: usa-se somente `Data`; `DATA TRIAGEM` e `DATA CONSULTA` são ignoradas.
- Registros de cancelamento permanecem como pendências e não são gravados automaticamente.
- `CONTATO ATIVO E COBRANÇA` só alimenta Contatos Ativos quando `Tipo Solicitação` normalizada é exatamente `CONTATO ATIVO`.
- Cabeçalhos opcionais são localizados por nome; a ordem das colunas pode variar.
- Seleção de cliente/grupo, classificação, pendências, conversões de datas/CPFs e fórmula de redução são protegidas por testes.

**Por cliente / módulo**

- **Benemed:** mapeamento dos 24 planos para Base Reclamações; indicadores de volume corrigidos. Em Base Reclamações, podem ser incluídos os clientes BENEMED e E+SAUDE com os planos definidos pelo usuário.
- **MOK:** replicação de fórmulas mensais para SLAs de telefonia; “Satisfação com Telemedicina” usa a média entre satisfação com atendimento e com rede credenciada quando a linha existir.
- **Cardif:** roteamento de pesquisas NPS pelos planos BRB, NEON e MAGALU.
- **TopMed:** `COMBO CHECK-UP MULHER FAMILIAR` e `COMBO CHECK-UP MULHER INDIVIDUAL` aparecem na tabela geral como Check-Up e também no recorte Check-Up Mulher; o plano é reconhecido com ou sem o sufixo final `- CHECK-UP`.
- **TopMed — reconhecimento da tabela:** o título do recorte pode estar isolado em C33; a busca continua até o cabeçalho seguinte e aceita meses na própria linha de cabeçalho. Testes cobrem Check-Up Mulher na linha 35, Dúvidas e Informações na 36 e Total Geral na 37.
- **MIMO:** na aba Agendamento, `Comentários` recebe a especialidade.
- **Submotivo:** o destino `Sub Motivo da Solicitação` mapeia para `Submotivo Solicitação` na origem, nos destinos mensais aplicáveis.
- **Frequência:** “Elogio” entra em “Dúvidas e Informações”; quando não há linha Orçamentos, criar uma abaixo de Demais Agendamentos.
- **CSAT/NPS Geral:** permanecem manuais. Regras específicas de pesquisas elegíveis de cliente continuam no módulo `bases_nps.py`.
- **Aliases:** incluem abas como TELECONSULTAS e CONTATO ATIVO; CPF Titular tem mapeamento nas abas aplicáveis.

## Cache de validação e simulação

A interface mantém o resultado da validação para a simulação seguinte. A validação só é reaproveitada enquanto o conteúdo dos dois arquivos de entrada permanece idêntico (fingerprints SHA-256) e a simulação corresponde ao mesmo cliente/grupo. Alterar uma entrada invalida validação e simulação; alterar apenas o cliente invalida a simulação; alterar o caminho de saída não invalida nenhuma. Se arquivos ou seleção mudarem durante uma simulação assíncrona, o resultado é descartado.

## Arquivos e módulos principais

| Arquivo | Responsabilidade |
|---|---|
| `main.py` | Interface gráfica e CLI |
| `interface.py` | Seleção de arquivos/clientes, prévias, navegação, fluxos Mensal, Resumido e Mensal Lebes Pet, gravação segura |
| `planilhas.py` | Leitura Excel por pandas/Calamine e conversão de tipos |
| `leitura.py` | Leitura de registros de `ACIONAMENTOS` |
| `validacao.py` | Reconhecimento de abas/cabeçalhos e precondições de gravação |
| `mapeamento.py` | Aliases, campos de origem e mapeamentos por destino/layout |
| `filtro.py`, `regras.py` | Seleção segura de clientes e regras de classificação |
| `processamento.py` | Simulação, conversões, resumo, pendências e avisos |
| `gravacao.py` | Gravação OOXML preservadora de cópia `.xlsx`; inserção ordenada de linhas ausentes |
| `relatorio_lebes_pet.py` | Validação, simulação, prevenção de duplicidade e gravação integrada mensal+Pet |
| `bases_nps.py`, `bases_adicionais.py`, `frequencia.py` | Regras de NPS/CSAT, bases adicionais e frequência |
| `AutomacaoRelatorios.spec`, `RMS-logo.png/.ico`, `LojasLebes-Pet.png` | Recursos do executável e da navegação |
| `tests/` | Regressões dos fluxos, regras e escrita de planilhas |

## Testes

```bash
python -m unittest discover -s tests -v
python -m pytest -q
```

A suíte cobre fluxos mensal, resumido e Lebes Pet; carregamento de competência antes da validação geral; aliases de submotivo; recorte TopMed Check-Up Mulher (título em C, linhas 35–37, variante sem sufixo); campos opcionais; mapeamentos condicionais; fórmulas; expansão de tabelas; herança de estilo monetário em categorias vazias; gravação de linhas OOXML esparsas; composição mensal+Pet em uma cópia; conversão temporária XLSB com comparação de identidade de arquivo compatível com caminhos Windows 8.3/longos; formato de saída; e proteção dos arquivos de entrada. Testes sintéticos não substituem homologação final no Excel com cópias `.xlsx` convertidas, sobretudo para aparência e objetos específicos de cada arquivo real.

Cópias temporárias dos quatro modelos reais foram exercitadas com dados sintéticos e reabertas com LibreOffice/openpyxl; as duas origens `.xlsb` foram convertidas apenas em pasta temporária, sem alterar os arquivos do projeto.

## Build e release

- Workflow `.github/workflows/build-windows.yml`: verifica sintaxe e imports principais, compila executável Windows sem console com PyInstaller e publica `AutomacaoRelatorios-windows.zip` (contém `AutomacaoRelatorios.exe` e `README.md`).
- Disparo: push na `main`, Pull Request ou manual (**Actions → Build Windows → Run workflow**).
- Push de tag `v*` (ex.: `v1.0.5`) também cria GitHub Release com o ZIP anexado.
- Build local no Windows:

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python -m unittest discover -s tests -v
python -m PyInstaller --noconfirm --clean AutomacaoRelatorios.spec
```

Saída: `dist\AutomacaoRelatorios.exe`.

## Verificações realizadas na última atualização

- `python -m compileall -q .`: aprovado.
- `python -m pytest -q`: **62 passed, 17 subtests passed**.
- `python -m unittest discover -s tests -v`: **59 testes**, OK (17 subtestes contabilizados à parte pelo pytest).
- `tests/test_conversao.py` corrigido: compara identidade do arquivo com `Path.samefile` em vez da grafia do caminho (no Windows pode variar entre alias 8.3 `RUNNER~1` e nome longo `runneradmin`). Fica em `tests/` para ser incluído pelo `unittest discover -s tests` do workflow.
- Homologação de gravação com modelo XLSB e base reais da Lebes em pasta temporária: 56 registros de 10/2026 gravados e reabertos; Programa e aviso de B3 conferidos; hashes das entradas inalterados.
- Planilhas reais não estão no pacote-fonte.
- Reprodução TopMed: o app v1.0.3 exigia literalmente `- CHECK-UP`, mas a coluna Plano da base ACIONAMENTO traz `COMBO CHECK-UP MULHER INDIVIDUAL` sem o sufixo (3 registros CHECK-UP e 1 Dúvidas e Informações). Regra corrigida; a simulação forma `check-up mulher=3`, `dúvidas e informações=1`; gravação temporária confirmou AE35=3 e AE36=1; entradas intactas.
- Reprodução da gravação Pet: o relatório anterior tinha 46 células monetárias novas interpretadas como `datetime` pelo formato-hora do estilo padrão. Após a correção, 56 sinistros gravados temporariamente; as 56 células de valor não vazias permaneceram numéricas com formato `R$`, nenhuma como data/hora; hashes das entradas inalterados.

## Limitações e próximos passos

- A interface compila, mas não foi instanciada visualmente no sandbox porque o Tkinter não está instalado. Executar a compilação Windows do GitHub Actions e revisar tela e ícone no Windows.
- A cópia real Pet de homologação foi temporária e não foi mantida. A conferência visual final do XLSX deve ser feita no Excel/LibreOffice pelo usuário ou operador.
- Não foi gerado relatório de cliente Mensal/Resumido arbitrariamente; a seleção de clientes permanece decisão do usuário.
- Próxima etapa de release: enviar as alterações ao repositório e criar a tag `v1.0.5` para acionar o workflow de build/release; nenhuma publicação ou tag foi criada nesta sessão.

## Controle

Não foi criado commit, tag ou release Git nesta etapa. Não alterar a versão oficial sem autorização do usuário. Não registrar nomes, CPFs, protocolos ou comentários de bases reais em mensagens ou arquivos de documentação.
