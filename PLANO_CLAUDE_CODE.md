# Plano de execução para o Claude Code

Cada tarefa é independente, pequena e verificável. Execute **uma por vez**, na ordem.
Antes de começar: leia `CLAUDE.md` (principalmente "Git, versão e release").
Repositório: https://github.com/SamuMoura/mensais

**Fluxo de cada fase**
1. `git switch main && git pull`, depois `git switch -c fase-N-<nome>`.
2. Para cada tarefa: testes verdes antes → implementar → testes verdes depois → commit `TN.M: ...`.
3. No fim da fase: atualizar a versão se a fase pedir (ver "Versão" em cada fase) → commit `Versão X.Y.Z`.
4. `git push -u origin fase-N-<nome>` e `gh pr create --base main` com a lista de tarefas feitas e o resumo das mudanças.
5. Esperar o CI do PR ficar verde (`gh pr checks --watch`). Se falhar, corrigir na mesma branch.
6. **Parar e pedir autorização ao Samuel** para o merge. Depois do merge, perguntar se ele quer criar a tag/release.

**Regras para todas as tarefas**
- Suíte: `python -m unittest discover -s tests` (hoje: 69 testes OK). Nunca commitar com teste vermelho.
- Não mudar comportamento fora do escopo da tarefa. Se encontrar outro problema, anote no fim deste arquivo em "Achados" e siga.
- Commitar também as mudanças neste arquivo (caixas marcadas, Achados).

---

## Fase 1 — Correções pequenas e seguras

### T1.1 — `__all__` quebrado em `relatorio_resumido.py`
- **Problema:** `__all__` exporta `TELESSAÚDE_COLUNAS`, mas a constante se chama `TELESSAUDE_COLUNAS` (linha ~680). `from relatorio_resumido import *` gera `AttributeError`.
- **Fazer:** corrigir o nome no `__all__`.
- **Aceite:** `python -c "from relatorio_resumido import *"` roda sem erro.

### T1.2 — Chave duplicada no dicionário de aliases
- **Problema:** `relatorio_resumido.py` ~linha 260: `"telessaude"` aparece duas vezes no mesmo dict.
- **Fazer:** remover a duplicata.
- **Aceite:** `ruff check --select F601 relatorio_resumido.py` limpo.

### T1.3 — Limpeza de imports e variáveis mortas
- **Fazer:** `ruff check --select F401,F841,B033 --exclude venv .` e corrigir tudo. Em `bases_nps.py` (`linhas_nao_mes`), `bases_adicionais.py` (`abas_colunas`, `cab_row`, `coluna`), `frequencia.py` (`aba`) e `validacao.py` (`layout_gravavel`): **antes de apagar**, confirmar que a variável não deveria estar sendo usada (pode ser lógica esquecida). Se parecer lógica esquecida, não apagar; registrar em "Achados".
- **Aceite:** comando acima sem erros; testes verdes.

### T1.4 — Localizar o LibreOffice no Windows
- **Problema:** `conversao.executavel_libreoffice()` usa só `shutil.which`. No Windows o instalador padrão **não** coloca o `soffice.exe` no PATH, então a conversão de modelo `.xlsb` falha mesmo com LibreOffice instalado.
- **Fazer:** depois do `which`, procurar em `%ProgramFiles%\LibreOffice\program\soffice.exe` e `%ProgramFiles(x86)%\LibreOffice\program\soffice.exe`.
- **Também:** passar um perfil temporário isolado no comando (`-env:UserInstallation=file:///<dir_temp>/lo_profile`, usando `Path(...).as_uri()`), porque com o LibreOffice já aberto pelo usuário o `--convert-to` costuma terminar sem gerar o arquivo.
- **Aceite:** teste novo em `tests/test_conversao.py` com `shutil.which` mockado retornando `None` e `Path.is_file` mockado para o caminho do Program Files → função retorna esse caminho. Teste checando que o comando montado contém `-env:UserInstallation=`.

### T1.5 — Caminho do Excel COM inacessível
- **Problema:** em `converter_xlsb_para_xlsx`, o Excel COM só é tentado **depois** de exigir LibreOffice; sem LibreOffice, levanta erro mesmo com Excel instalado. Além disso `pywin32` não está no `requirements.txt` nem no `.spec`, então no `.exe` esse caminho nunca funciona.
- **Decisão do Samuel antes de executar** (perguntar se não estiver marcada):
  - [ ] **A — Ativar o Excel COM** (recomendado: em máquina corporativa costuma haver Excel e não LibreOffice): (a) tentar Excel COM antes de exigir LibreOffice; só levantar "LibreOffice não está instalado" se nenhum dos dois estiver disponível; (b) adicionar `pywin32>=306; sys_platform == "win32"` ao `requirements.txt`; (c) no `.spec`, adicionar `win32com`, `win32com.client`, `pythoncom`, `pywintypes` em `hiddenimports`; (d) atualizar README ("Excel ou LibreOffice").
  - [x] **B — Remover o Excel COM** (o antigo documento de contexto dizia que o projeto não depende de COM/pywin32): apagar `excel_com_disponivel` e `_converter_com_excel` e ajustar `conversao_xlsb_disponivel`.
- **Aceite (A):** teste com `executavel_libreoffice` → `None` e `_converter_com_excel` mockado → `True`: a função devolve o `.xlsx` esperado sem erro. **Aceite (B):** `grep -n win32 conversao.py` vazio; testes verdes.

### T1.6 — README × regra FortBrasil
- **Problema:** README diz que cancelamentos nunca são gravados; o código grava cancelamento para FortBrasil (`processamento.py` ~233, `frequencia.py` ~171).
- **Fazer:** acrescentar no README, em "Regras que você deve conhecer": "Exceção: para **FortBrasil**, registros de cancelamento são gravados normalmente." Não mudar o código.
- **Aceite:** README atualizado.

### Versão da Fase 1
- Há correções de bug visíveis (T1.4, T1.5) → **1.0.6**.
- Se na T1.5 foi escolhida a opção **A** (conversão pelo Excel passa a funcionar = função nova) → **1.1.0**.
- Também incluir os próprios `CLAUDE.md` e `PLANO_CLAUDE_CODE.md` no primeiro commit da fase (`Docs: contexto para agentes`).

---

## Fase 2 — Testes onde o risco é maior

Não refatorar nada nesta fase; só testes. Use planilhas sintéticas geradas com `openpyxl` dentro de `tempfile.TemporaryDirectory()` (padrão de `tests/test_gravacao.py` e `tests/test_lebes_pet.py`).

### T2.1 — `relatorio_resumido.py` (hoje 0% coberto)
- Criar `tests/test_relatorio_resumido.py` cobrindo: `validar_arquivos_resumido` (arquivo ok; aba faltando; cabeçalho faltando), classificação de destino por aliases (`ATENDIMENTO`, `CONTATO ATIVO`, `AGENDAMENTO`, `TELESSAÚDE` e fallback por tipo), e um `gravar_relatorio_resumido` ponta a ponta verificando valores gravados e que a entrada não mudou (hash antes/depois).
- **Aceite:** cobertura do módulo ≥ 60% (`coverage run -m unittest discover -s tests && coverage report`).

### T2.2 — `relatorio_lebes_pet.py` (~14%)
- Cobrir `_ler_fonte` (Dt Pagto inválida, CPF float → texto), bloqueio de duplicidade quando a competência já tem registros, aviso em B3 só quando a célula está livre, e gravação combinada mensal + Pet num único arquivo.
- **Aceite:** cobertura ≥ 60%.

### T2.3 — `bases_adicionais.py` (~30%)
- Cobrir `_reclamacoes` (coluna opcional ausente → aviso), `_telefonia` e `aplicar_bases_adicionais` (célula inexistente criada na ordem certa da linha e da coluna).
- **Aceite:** cobertura ≥ 55%.

### T2.4 — Coverage no CI
- Adicionar `coverage` como dependência de desenvolvimento (`requirements-dev.txt` com `coverage` e `ruff`), rodar a suíte via `coverage run` no workflow e publicar `coverage report` no log. Sem limite mínimo por enquanto.

### Versão da Fase 2
- Só testes e CI → **não muda a versão**. Exceção: se algum teste novo revelar um bug e você o corrigir, vale CORREÇÃO (+0.0.1). Nesse caso, registre o bug em "Achados" e faça a correção num commit próprio.

---

## Fase 3 — Desempenho e manutenção

### T3.1 — Reparse do XML por célula em `aplicar_bases_adicionais`
- **Problema:** em `bases_adicionais.py` (~linhas 882–925), para **cada** célula atualizada o XML inteiro da aba é parseado e reserializado. Com muitos indicadores numa aba grande, o custo cresce muito (nº de células × tamanho da aba).
- **Fazer:** agrupar `updates_todas` por aba; parsear cada aba uma vez, aplicar todas as células e serializar uma vez. Avaliar reutilizar `gravacao._aplicar_updates_xml`, que já faz algo parecido. Fazer só depois de T2.3.
- **Aceite:** testes de T2.3 continuam verdes; o arquivo gerado é idêntico (comparar o XML das abas) ao da versão anterior para o mesmo cenário sintético.

### T3.2 — Helpers duplicados
- `_q` existe em 4 módulos; `_caminho_relacionado` em 2; `_parse_data` em 2; `_data_excel` em 2. Criar `ooxml.py` (namespaces, `_q`, `xml_ler`, `xml_serializar`, `caminho_relacionado`) e `datas.py`. Mover sem mudar comportamento. Se as duas versões de `_parse_data`/`_data_excel` forem diferentes, **não unificar**: registrar a diferença em "Achados".
- **Aceite:** testes verdes; `grep -n "^def _q(" *.py` retorna só `ooxml.py`.

### T3.3 — Hash repetido das entradas
- `entradas_inalteradas` recalcula SHA-256 dos dois arquivos várias vezes por gravação (≈4×). Para bases grandes isso pesa. Manter a checagem final antes do `os.replace`; nas checagens intermediárias, comparar primeiro `(st_size, st_mtime_ns)` e só calcular hash se mudarem.
- **Aceite:** teste que altera o arquivo durante a simulação continua detectando a mudança.

### T3.4 — Regras por cliente centralizadas (opcional, maior)
- Criar `regras_clientes.py` com as particularidades hoje espalhadas (FortBrasil cancelamento, tokens de bloco NPS em `bases_nps._token_bloco`, TopMed Check-Up Mulher, Cardif BRB/NEON/MAGALU, MIMO). Os módulos consultam essa tabela. Fazer **um cliente por commit**.

### T3.5 — Dividir `interface.py` (2.378 linhas) (opcional, maior)
- Separar por tela: `ui/mensal.py`, `ui/resumido.py`, `ui/pet.py`, `ui/componentes.py` (Abas, AreaRolavel, estilos). `App._executar` fica num lugar comum. Sem mudar comportamento. O Samuel precisa testar o `.exe` gerado pelo CI do PR antes do merge: avise isso na descrição do PR.

### Versão da Fase 3
- T3.1 e T3.3 deixam a gravação mais rápida (efeito visível) → **CORREÇÃO** (+0.0.1).
- T3.2, T3.4 e T3.5 sozinhas não mudam a versão.

---

## Hotfix — Valores PNE da base de acionamentos (antes da Fase 4)

Fazer depois do merge da Fase 3 e antes de começar a Fase 4. Mesmo fluxo das fases, com a branch `hotfix-valores-pne`.

**Contexto:** a base de acionamentos pode trazer até quatro colunas de valor: `Valor particular`, `Valor RMS`, `Valor particular - PNE` e `Valor RMS - PNE`. Os modelos de relatório têm dois formatos:
- **Modelo com 2 colunas** (`Valor particular`, `Valor RMS`): hoje as colunas PNE da base são ignoradas.
- **Modelo com 4 colunas** (as quatro acima): hoje as colunas PNE do modelo ficam vazias.

### TH.1 — Localizar e documentar o comportamento atual
- **Fazer:** encontrar onde as colunas de valor da base de acionamentos são lidas e gravadas no relatório (`grep -rni "valor particular\|valor rms" --include=*.py .`). Ver também se `regras_clientes.py` (T3.4) ou algum alias trata essas colunas. Na descrição do PR, listar os módulos e relatórios envolvidos (mensal, resumido, Pet).
- **Não mudar código nesta tarefa.** Se a lógica estiver duplicada em mais de um módulo, as tarefas TH.2 e TH.3 valem para todos os módulos.
- **Aceite:** lista de arquivos e funções no PR.

### TH.2 — Modelo com 2 colunas: considerar o valor PNE
- **Regra**, aplicada separadamente ao par particular (`Valor particular` × `Valor particular - PNE`) e ao par RMS (`Valor RMS` × `Valor RMS - PNE`). A é a coluna normal da base e B é a coluna PNE:

  | Base: normal (A) | Base: PNE (B) | Grava no modelo |
  |---|---|---|
  | preenchido | preenchido | **B** (o PNE prevalece; não soma) |
  | preenchido | vazio | **A** |
  | vazio | preenchido | **B** |
  | vazio | vazio | vazio (igual a hoje) |

- **Vazio** é `None`, `""` ou texto só com espaços. **Zero:** ver a decisão abaixo.
- Localizar as colunas com a normalização de cabeçalho que o projeto já usa (acentos, caixa, espaços, hífen `-` ou `–`). Se a base não tiver as colunas PNE, o comportamento não muda e não há aviso.
- **Decisão do Samuel antes de executar** (perguntar se não estiver marcada):
  - [x] **Zero conta como preenchido** (A=100, B=0 → grava 0)
  - [ ] **Zero conta como vazio** (A=100, B=0 → grava 100)
- **Aceite:** testes sintéticos com as quatro linhas da tabela, para os dois pares; um teste com base sem colunas PNE (resultado igual ao de antes); um teste com cabeçalho PNE escrito com variação (`valor particular – pne`).

### TH.3 — Modelo com 4 colunas: preencher as colunas PNE
- **Problema:** o modelo tem `Valor particular - PNE` e `Valor RMS - PNE`, mas essas colunas não são preenchidas.
- **Fazer:** mapear cada coluna da base para a coluna de mesmo nome no modelo (1:1). Neste formato **não** se aplica a regra da TH.2: `Valor particular` recebe só o `Valor particular` da base, e o PNE vai para a coluna PNE.
- A escolha entre a TH.2 e a TH.3 depende das colunas que o **modelo** tem, não das colunas da base. Se a base não tiver as colunas PNE, as colunas PNE do modelo ficam vazias, sem erro.
- **Aceite:** teste com modelo de 4 colunas e base de 4 colunas (as quatro colunas gravadas); teste com modelo de 4 colunas e base de 2 colunas (PNE vazio, sem erro); a entrada não muda (hash antes e depois).

### Versão do hotfix
- Correção de comportamento → **CORREÇÃO** (+0.0.1), partindo da versão em `versao.py`.

---

## Fase 4 — Build e CI

### T4.1 — Lint no CI
- `pyproject.toml` com `[tool.ruff]` (`target-version = "py312"`, `exclude = ["venv"]`, `select = ["F", "E9", "B"]`, ignorar `B023` e `B905` por enquanto). Passo `ruff check .` no workflow antes dos testes.

### T4.2 — Permissões do workflow
- Hoje `permissions: contents: write` vale para todo evento, inclusive PR. Deixar `contents: read` no nível do workflow e `contents: write` só no passo/job de release em tag.

### T4.3 — UPX desligado
- No `.spec`, `upx=False`. Executáveis comprimidos com UPX disparam mais falso positivo de antivírus em máquinas corporativas.

### T4.4 — Recurso não usado
- `LojasLebes-Pet.png` está no `datas` do `.spec`, mas nenhum código o carrega. Confirmar com `grep -rn LojasLebes --include=*.py .`; se continuar sem uso, remover do `.spec`.

### Versão da Fase 4
- Mudanças de build e CI → **não muda a versão**. Mas T4.3 e T4.4 mudam o `.exe`: peça ao Samuel para abrir o executável do CI do PR antes do merge.

### T4.2 — atenção
- Mexe nas permissões do próprio workflow de release. Depois do merge, a primeira tag é o teste real: avise o Samuel para conferir se o release foi criado.

---

## Fase 5 — NPS geral a partir dos quadros do arquivo de NPS

Independente da Fase 4: pode ser feita antes ou depois dela. Branch `fase-5-nps-geral`, mesmo fluxo das outras fases. Todos os testes usam planilhas sintéticas (invariante 7: nada de nomes de empresas reais nos testes).

**Contexto (regra nova, decidida pelo Samuel em 15/12/2026)**
- Hoje o app lê só a aba de detalhe do arquivo de NPS (**Base**) e **nunca** grava blocos Geral/RMS Geral. Essa regra muda nesta fase.
- O arquivo de NPS tem uma aba **Consolidado** com quadros de resumo abaixo do "Total Geral". Cada quadro tem: uma linha com o mês (às vezes falta), uma linha com o título e as linhas `Promotores`, `Neutros`, `Detratores` e `NPS`, com as quantidades numa coluna e os percentuais na coluna seguinte. Exemplo real (novembro): H45 `Novembro`, H46 `Rede Mais Saúde`, H47:H50 com os rótulos, J47:J49 com as quantidades e K com os percentuais.
- O layout varia: rótulo `NPS  ` com espaços sobrando; títulos com espaço duplo (`Santander  - Presencial`); o NPS às vezes está na coluna das quantidades; o quadro `Santander  - Presencial` não tem a linha do mês e tem a quantidade de Neutros vazia (vale 0). **Localizar por título e rótulo, nunca por célula fixa.**
- Conferido no arquivo de novembro: o quadro `Rede Mais Saúde` é igual à contagem de **todas** as pesquisas válidas da Base (1197/68/105), e a soma dos quadros do Santander (232+2 / 17 / 20) é igual à contagem do Santander na Base.

**Decisões do Samuel (15/12/2026, antes de começar)**
- Não criar tags/releases para 1.0.10 e 1.0.11.
- Corrigir nesta fase as datas ISO em texto lidas com dia e mês trocados (achado T3.2), em `bases_nps._parse_data` e `bases_adicionais._parse_data` (tarefa T5.0).
- T5.3: quadro `Rede Mais Saúde` sem a linha do mês → avisar e gravar, assumindo a competência da Base.
- T5.4: quadro do Santander sem a linha do mês herda o mês dos outros quadros do Santander.

### T5.0 — Datas ISO em texto
- **Fazer:** em `bases_nps._parse_data` e `bases_adicionais._parse_data`, texto no formato `AAAA-MM-DD` (com ou sem hora) é lido como ano-mês-dia; os demais textos continuam com `dayfirst=True`.
- **Aceite:** teste de regressão: `"2026-10-01"` → 01/10/2026 nas duas funções; `"01/10/2026"` continua 01/10/2026.

### T5.1 — Ler os quadros da aba Consolidado
- **Fazer:** em `bases_nps.py`, criar `_ler_quadros_nps(caminho)`, que devolve uma lista de quadros `{titulo, mes, promotores, neutros, detratores, linha}`.
  - Aba: a que tiver `consolidado` no nome normalizado. Se não existir, a lista sai vazia e não há erro.
  - Um quadro começa numa célula cujo texto normalizado é `promotores`. O título é a célula de texto não vazia mais próxima acima, na mesma coluna, que não seja nome de mês. O mês é o nome de mês logo acima do título, se houver.
  - As linhas `neutros` e `detratores` vêm logo abaixo, na mesma coluna.
  - Coluna das quantidades: a primeira coluna à direita do rótulo `Promotores` que tenha um número. Neutros e Detratores usam **a mesma coluna**; célula vazia = 0. Não usar a coluna de percentuais.
  - O valor do NPS não é lido (ele será fórmula).
- **Aceite:** testes com uma Consolidado sintética que reproduz as variações acima (espaços sobrando, espaço duplo, quadro sem mês, Neutros vazio, percentuais ao lado): os quadros são lidos com as contagens certas. Arquivo sem Consolidado → lista vazia.

### T5.2 — Reconhecer o bloco geral no relatório
- **Como os modelos reais são** (conferido nos relatórios de novembro de Supermercado Lopes, Santander e FortBrasil):
  - Os blocos são Tabelas do Excel. O rótulo fica na **coluna B da própria linha dos meses**, que é o cabeçalho da tabela: `LOPES` (bloco do cliente), `RMS GERAL` (bloco geral) ou `Coluna1` (nome automático do Excel, ou seja, **sem rótulo**).
  - Hoje `_bloco_eh_geral` só olha as 3 linhas **acima** do cabeçalho. Por isso ele não reconhece o `RMS GERAL` do Lopes.
  - A linha "realizadas" aparece com nomes diferentes nos modelos: `Qtde. de tentativas de pesquisas`, `Qtde. de tentativa de pesquisas` e `Qtde. de pesquisas realizadas`. `_linhas_metricas` já reconhece os três.
- **Regra:**
  - **Rótulo** = texto da coluna B na linha dos meses (e, como hoje, até 3 linhas acima). Normalizado:
    - `geral`, `rms geral` ou `nps geral` → **bloco geral**;
    - vazio ou `coluna` + número (`Coluna1`, `Coluna2`…) → **sem rótulo**;
    - qualquer outro texto → **bloco do cliente**.
  - **Tabela única sem rótulo:** decidir pela ordem de grandeza.
    1. Se o cliente tiver quadros próprios na Consolidado (Santander, ver T5.4) → bloco do cliente.
    2. Senão, pegar P + N + D do último mês **anterior** à competência com essas três células numéricas e dividir pelo total do quadro `Rede Mais Saúde` da competência (razão r):
       - r entre 0,5 e 2 → bloco geral;
       - r abaixo de 0,2 → bloco do cliente (caso FortBrasil);
       - qualquer outro valor, ou nenhum mês anterior com números → bloco manual, com aviso explicando o motivo e o que fazer.
    - Usar P + N + D, e não a linha de respondidas, porque nos modelos essa linha mistura fórmulas e números.
    - Referências reais de novembro: FortBrasil, outubro = 4 contra 1370 (r ≈ 0,003 → cliente); Viva Você, outubro = 1427 contra 1370 (r ≈ 1,04 → geral).
- Relatórios com duas tabelas (ex.: `LOPES` + `RMS GERAL`) passam a ter **dois** blocos atualizados na mesma gravação: o geral (T5.3) e o do cliente (como hoje). A escolha atual do bloco do cliente (nome no bloco ou tolerância de 5% contra a Frequência) continua valendo para os blocos não gerais.
- Abas de detalhe geral (ex.: `Base NPS e CSAT GERAL`) continuam **sem** gravação: no modelo do Lopes, essa aba parou em 2025 e não faz parte desta regra.
- **Aceite:** testes sintéticos montados como Tabelas do Excel, com o rótulo no cabeçalho:
  - (a) `LOPES` + `RMS GERAL` → os dois blocos reconhecidos;
  - (b) `Coluna1` com o mês anterior na ordem do total geral → geral;
  - (c) `Coluna1` com o mês anterior pequeno → bloco do cliente;
  - (d) `Coluna1` sem mês anterior numérico → manual, com aviso;
  - (e) `Coluna1` com r = 0,35 → manual, com aviso.

### T5.3 — Gravar o bloco geral
- **Fazer:** no bloco geral, só na coluna do mês:
  - Promotores, Neutros e Detratores ← quadro `Rede Mais Saúde` (números);
  - Respondidas ← fórmula de soma de P, N e D (ex.: `SUM(M15:M17)`), igual à que os modelos já usam;
  - NPS ← a mesma fórmula dos blocos de cliente;
  - % de aderência ← fórmula com `IFERROR` (respondidas ÷ realizadas), para aparecer vazia enquanto Realizadas estiver vazio;
  - **Realizadas: não mexer** (esse valor só chega depois e é preenchido à mão);
  - **coluna Anual: não mexer.** Os modelos já têm fórmulas nela, e no geral o NPS anual é `AVERAGE`, diferente do que os blocos de cliente recebem.
- **Conflito:** só conta como "dado já existente" quando Promotores, Neutros ou Detratores do mês já estão preenchidos. Respondidas, NPS e aderência são fórmulas do próprio modelo e são reescritas sem pedir confirmação. Havendo conflito, usar a confirmação de substituição que já existe.
- **Conferências:**
  - Se a contagem de todas as pesquisas válidas da Base for diferente do quadro → gravar o quadro mesmo assim e avisar, mostrando os dois números.
  - Se o mês do quadro não bater com a competência da Base → avisar e **não** gravar o bloco geral. O arquivo é criado normalmente com o resto.
  - Se não houver quadro `Rede Mais Saúde` → avisar; o bloco geral fica manual.
- **Aceite:** teste ponta a ponta (simular + gravar) com relatório de duas tabelas e arquivo de NPS sintético: o bloco geral recebe o quadro, o bloco do cliente recebe a contagem da Base, Realizadas e Anual continuam iguais e a entrada não muda (hash). Testes para os três avisos e para a regra de conflito.

### T5.4 — Santander: soma dos quadros próprios
- **Regra:** o relatório do Santander tem uma única tabela. Ela recebe a **soma** de todos os quadros cujo título normalizado começa com `santander` (hoje: `Teleconsulta - Fone + APP` e `Presencial`). Respondidas = P + N + D; NPS em fórmula. Realizadas e aderência continuam como hoje para o Santander.
- Conferido no relatório real de novembro: a tabela única do Santander (cabeçalho `Coluna1`) está com 234/17/20, que é a soma dos quadros e também a contagem do Santander na Base.
- Se a soma for diferente da contagem do Santander na Base → gravar a soma e avisar. Se não houver nenhum quadro do Santander → manter o cálculo pela Base e avisar. Mês do quadro diferente da competência → mesma regra da T5.3 (avisa e não grava o bloco).
- **Aceite:** teste com dois quadros do Santander (um sem linha do mês e com Neutros vazio): a tabela recebe a soma. Testes para os dois avisos.

### T5.5 — Remover as regras de CSAT obsoletas
- **Decisão do Samuel:** as regras atuais de CSAT estão obsoletas. As regras novas virão numa fase própria.
- **Fazer:** remover de `bases_nps.py`:
  - o cálculo de `csat_telemedicina` (média arredondada para cima entre Atendimento e Credenciado). A coluna de Satisfação Telemedicina do detalhe fica em branco;
  - as médias de CSAT em `metricas` (`csat_atendimento`, `csat_credenciado` e as contagens `_validas`);
  - os avisos de "nenhuma nota ... válida; CSAT será exibido em branco".
- **Manter:** a cópia 1:1 das notas de Atendimento e Credenciado para o detalhe, as pendências de nota inválida e o aviso "CSAT permanece manual". Se algo além disso parecer regra de CSAT, registrar em "Achados" e não remover.
- Ajustar `tests/test_bases_nps_regressions.py` (`TestCSATManual`) e qualquer teste que dependa do que foi removido.
- **Aceite:** `grep -n "ceil" bases_nps.py` vazio; testes verdes.

### T5.6 — Documentação
- Tirar a regra "NPS geral é manual" e descrever a nova:
  - README (linha ~41);
  - `interface.py` (`TEXTO_AJUDA` e a mensagem de confirmação de substituição, ~linha 2294);
  - `CLAUDE.md` (regras de negócio);
  - docstring de `bases_nps.py`.
- Deixar claro que o CSAT/Satisfação continua manual até a fase do CSAT.

### Versão da Fase 5
- Função nova (o NPS geral passa a ser gravado) → **MENOR**, a partir de `versao.py` (1.0.11 → **1.1.0**).
- No PR, avisar o Samuel para conferir no Excel pelo menos quatro relatórios reais: Supermercado Lopes (duas tabelas), Viva Você (tabela única geral), Santander e FortBrasil (tabela única do cliente). Valores esperados para novembro: geral 1197/68/105; Santander 234/17/20.

---

## Fase 6 — Interface genérica (sem nomes de clientes) e menu enxuto

Branch `fase-6-interface-generica`, mesmo fluxo das outras fases. Pode ser feita antes ou depois da Fase 4.
**Atenção à sobreposição com a T4.4:** a T6.3 já remove os arquivos `LojasLebes-Pet.*`. Se a Fase 4 ainda não tiver sido feita, a T4.4 fica coberta por esta fase; registre isso em "Achados".

### T6.1 — Tirar o nome "Lojas Lebes" da tela Assistência Pet
- **Problema:** a tela Pet foi feita para um cliente só e mostra o nome dele em vários lugares, embora o fluxo já use o cliente selecionado (`_programa_pet(cliente_nome)`).
- **Fazer, em `interface.py`:**
  - título da página (~linha 601): `Relatório Mensal — Lojas Lebes | Assistência Pet` → `Relatório Mensal | Assistência Pet`;
  - descrição do arquivo (~618): `Modelo mensal da Lojas Lebes (.xlsb/.xlsx)` → `Modelo mensal do cliente (.xlsb/.xlsx)`;
  - título da janela de seleção (~749): `…relatório de qualidade da Lojas Lebes` → `…relatório de qualidade do cliente`;
  - mensagem de progresso (~1126): `Simulando o fluxo mensal Lebes Pet…` → `Simulando o fluxo mensal com Assistência Pet…`;
  - título da janela de salvar (~1223): `…relatório mensal Lojas Lebes` → `…relatório mensal com Assistência Pet`.
- **Bug junto (vale CORREÇÃO):** o texto da prévia (~1178) mostra `Programa provisório = {PROGRAMA_PADRAO}`, ou seja, sempre `PET LEBES`, mesmo com outro cliente selecionado. Deve mostrar o programa do cliente selecionado (`_programa_pet(<cliente selecionado>)`), que é o que de fato é gravado.
- **Em `relatorio_lebes_pet.py`:**
  - `PROGRAMA_PADRAO = "PET LEBES"` e o texto de `AVISO_PROGRAMA` citam o cliente. Trocar o padrão por algo neutro (ex.: `PET`) e deixar o aviso sem nome de cliente. O aviso que vai para B3 já é montado por `_aviso_programa(programa)`; confirmar que ele usa o programa do cliente selecionado;
  - `_programa_pet`: o fallback `cliente_nome or "LEBES"` vira o padrão neutro;
  - `_ler_fonte` (~linha 230) grava `"programa": PROGRAMA_PADRAO` antes de o programa real ser aplicado. Confirmar que esse valor sempre é substituído; se não for, registrar em "Achados".
- **README:** na seção Assistência Pet, trocar o exemplo `PET LEBES` por um exemplo genérico (`PET <CLIENTE>` já explica).
- **Aceite:** `grep -rn -i "lebes" --include=*.py . | grep -v "^./tests" | grep -v "relatorio_lebes_pet\|_lebes_pet"` vazio (só sobram nomes de módulo e função, tratados na T6.4); teste novo: com cliente sintético `CLIENTE EXEMPLO`, a prévia e a gravação usam `PET CLIENTE EXEMPLO` e o B3 não contém `LEBES`; testes atuais verdes (ajustar os que comparam com `PROGRAMA_PADRAO`).

### T6.2 — Ícone simples para Assistência Pet
- **Problema:** o item do menu usa o emoji 🐶 com a fonte `Segoe UI Emoji` (~linha 441 e 450). Ele sai colorido e destoa dos outros ícones, que são glifos brancos de um traço só.
- **Fazer:** trocar o emoji por um desenho de linha em `tk.Canvas`, branco, do mesmo tamanho visual dos outros ícones do menu (~20 px). Não usar imagem nova; o desenho é feito com primitivas do Canvas.
  - **Referência enviada pelo Samuel:** cara de cachorro de frente, só contorno, traço grosso e arredondado:
    - cabeça arredondada, um pouco mais larga embaixo, com bochechas;
    - duas orelhas caídas, ovais, uma de cada lado, saindo do topo e descendo até a metade da cabeça;
    - dois olhos redondos preenchidos;
    - focinho em forma de triângulo arredondado preenchido, no centro inferior;
    - boca em "w" (dois arcos) logo abaixo do focinho;
    - três pontinhos de cada lado do focinho.

    Em ~20 px, os pontinhos podem ser omitidos se virarem ruído.
  - O Canvas precisa trocar de fundo junto com o item ativo e o inativo: hoje `_navegar` faz `widget.configure(bg=fundo)` em `(item, icone_lbl, nome_lbl)`, e o Canvas aceita o mesmo `bg`. O clique no Canvas também precisa navegar (o bind atual percorre `item.winfo_children()`).
  - Criar uma função própria (ex.: `_icone_pet(pai, fundo)`), perto de `_desenhar_documento`/`_icone_circular`.
- **Aceite:** em Linux sem Tk, só `python -m compileall -q .`. **O Samuel confere no `.exe` do CI do PR** (avisar na descrição): ícone branco, nítido, alinhado com os outros, e fundo trocando quando a aba está ativa.

### T6.3 — Remover Histórico e Configurações do menu
- **Fazer:** tirar `("◷", "Histórico")` e `("⚙", "Configurações")` de `itens_menu` (~linha 442). Em `_navegar`, o `else` que mostra "ainda não está disponível nesta versão" fica sem uso: remover, ou manter só como proteção, sem mensagem para o usuário. Tirar também qualquer menção às duas áreas em `TEXTO_AJUDA` e no README, se houver.
- **Recursos sem uso:** apagar `LojasLebes-Pet.png` e `LojasLebes-Pet.ico` do repositório e a entrada do `.png` em `datas` no `AutomacaoRelatorios.spec`. Antes, confirmar com `grep -rn LojasLebes .` que nada mais os usa.
- **Aceite:** `grep -n "Histórico\|Configurações" interface.py` não acha itens de menu; `grep -rn LojasLebes .` vazio (fora o histórico deste plano); o Samuel confere no `.exe` que o menu ficou com Relatório Mensal, Relatório Resumido, Assistência Pet e Ajuda.

### T6.4 — Nomes internos sem o cliente (opcional, sem mudar comportamento)
- **Fazer:**
  - renomear `relatorio_lebes_pet.py` → `relatorio_pet.py` e as funções `*_lebes_pet` → `*_pet` (ex.: `simular_lebes_pet` → `simular_pet`);
  - renomear `tests/test_lebes_pet.py` → `tests/test_pet.py` e `TestLebesPet` → `TestPet`;
  - prefixos de pasta temporária: `lebes_pet_*` → `pet_*` e `rms_lebes_mensal_` → `rms_pet_mensal_`;
  - atualizar `interface.py`, `CLAUDE.md` (mapa dos módulos e cobertura) e `__all__`.
- Usar `git mv` para manter o histórico. Um commit só, sem nenhuma outra mudança junto.
- **Aceite:** `grep -rn -i lebes --include=*.py .` vazio; testes verdes; cobertura do módulo igual à de antes.

### T6.5 — Outras menções a clientes na interface (decisão do Samuel)
- O `TEXTO_AJUDA` (~linha 60) cita "Cardif é separado pelo Plano (BRB, NEON e MAGALU)", e a docstring de `_configurar_grupos` (~1807) cita E+ Saúde. São explicações de regra de negócio, não marca de cliente.
- **Decisão do Samuel antes de executar** (perguntar se não estiver marcada):
  - [ ] **Manter** (ajudam o usuário a entender quando o grupo é pedido)
  - [x] **Generalizar o texto de ajuda** (ex.: "Alguns clientes pedem também o grupo de contratos")
  **Decisão do Samuel (16/12/2026):** generalizar o texto de ajuda.
- As regras por cliente no README (FortBrasil, TopMed, Santander, E+ Saúde/Cardif) e no `main.py --help` **ficam**: são documentação das regras, não identidade visual.

### Versão da Fase 6
- Mudança visível na interface (menu e textos) + o bug da prévia → **MENOR**, a partir de `versao.py` (1.1.0 → **1.2.0**). A T6.4 sozinha não mudaria a versão.
- No PR, pedir ao Samuel para abrir o `.exe` do CI e conferir a tela Pet, o ícone e o menu antes do merge.

---

## Pendências para o Samuel verificar
(Claude Code: não executar nada desta lista sem pedido do Samuel. Quando ele decidir algo, marcar a caixa e registrar a decisão aqui.)

- [ ] **NPS, `linhas_nao_mes` (T1.3):** a conta de `ultima_linha_prevista` supõe que as linhas da competência ficam no fim do detalhe. Se elas puderem ficar no meio, a conta está errada. Confirmar a regra.
- [ ] **Resumido gravando direto no arquivo final (T2.1):** `gravar_relatorio_resumido` salva sem arquivo temporário nem `os.replace`; se a verificação falhar, um arquivo inválido fica no disco. Decidir se isso vira uma correção.
- [ ] **Telefonia, filtro por plano/contrato (T2.3):** o `grupo` só filtra para 77MED/UBS por Agente. Confirmar se outros clientes deveriam filtrar por plano.
- [ ] **Comentário contraditório em `validacao.validar_relatorio_leitura` (T1.3):** o comentário diz que não há conversão de modelo binário, mas o `.xlsb` é convertido numa cópia temporária. Só ajustar o texto.
- [ ] **Achados novos da Fase 3:** conferir se a T3.2 registrou diferenças entre as versões de `_parse_data`/`_data_excel`.
- [ ] **Testar o `.exe` do CI antes dos merges:** T3.5 (interface dividida), T4.3 (UPX) e T4.4 (recurso removido).
- [ ] **Primeira tag depois da T4.2:** conferir se o release foi criado.
- [x] **Tags 1.0.10 e 1.0.11:** decisão do Samuel (15/12/2026): não criar.
- [ ] **Conferência da Fase 5 no Excel (PR #6):** Supermercado Lopes, Santander e FortBrasil conferidos pelo Samuel (15/12/2026): certos. No FortBrasil, a tabela única foi tratada como do cliente e ficou zerada porque não houve pesquisa no mês (esperado). Falta conferir o Viva Você (tabela única geral).
- [ ] **Regras novas de CSAT/Satisfação:** o Samuel vai explicar (Satisfação com telemedicina pela coluna NPS, com atendimento pela coluna Atendimento e com credenciado pela coluna Credenciado). Abrir uma fase própria depois da Fase 5.
- [x] **Hotfix PNE:** marcar a decisão sobre o zero na TH.2. **Decisão do Samuel (14/12/2026):** zero conta como preenchido (A=100, B=0 grava 0).

---

## Achados
(Claude Code: registre aqui o que encontrar fora do escopo.)

- **T1.3 — `bases_nps.simular_nps`, `linhas_nao_mes`:** a lista é calculada desde o commit que criou o NPS e nunca foi usada. O cálculo de `ultima_linha_prevista` supõe que as linhas da competência estão no fim do detalhe; se estiverem no meio, `linhas_nao_mes` talvez devesse entrar na conta. Não apagado (marcado com `# noqa: F841`); confirmar a regra com o Samuel.
- **T1.3 — `validacao.validar_relatorio_leitura`:** o comentário "Não há conversão automática de um modelo binário durante a gravação" contradiz o aviso logo abaixo (o `.xlsb` é convertido numa cópia temporária). As atribuições `layout_gravavel = False` removidas ali eram sempre acompanhadas de `v.erros`, que já bloqueiam a gravação.
- **T1.3 — `frequencia._categoria`, `aba`:** sobra do fallback `if aba == "acionamentos"`, substituído de propósito em 87b1350 pelo prefixo de fallback sem regra. Removida.
- **Versão da Fase 1:** as tags `v1.0.6` e `v1.0.7` já existiam (README e `CLAUDE.md` ainda diziam 1.0.5). Por decisão do Samuel, a fase partiu de 1.0.7; com a opção B na T1.5, a versão ficou **1.0.8**. As próximas fases devem partir da versão em `versao.py`, não dos números deste plano.
- **T2.1 — `relatorio_resumido.gravar_relatorio_resumido`, formato de data:** depois de gravar o valor, a célula recebe o estilo copiado da linha 2 do modelo. Se essa linha estiver em formato Geral, as datas saem como serial (ex.: 46296). Com o modelo formatado como data, funciona. **Corrigido na 1.0.9:** datas sempre saem como data, inclusive as que vêm como texto ou serial na base.
- **T2.1 — `relatorio_resumido.gravar_relatorio_resumido`, invariantes 2 e 4:** grava com `openpyxl.save()` direto no caminho final, sem arquivo temporário nem `os.replace`. Se a verificação pós-gravação falhar, a saída inválida fica no disco. Não alterado (fora do escopo de testes).
- **T2.2 — testes que o CI não rodava:** `tests/test_lebes_pet.py` e `tests/test_mapeamento_submotivo.py` usavam o estilo pytest (funções soltas, `tmp_path`, `monkeypatch`), e `python -m unittest discover` não os executa. Os 4 testes passavam só com pytest. Convertidos para `unittest.TestCase` (T2.2 e T2.4).
- **T2.3 — `bases_adicionais._telefonia`, filtro de cliente:** a coluna `cliente` é mapeada como opcional, mas nunca é usada para filtrar. Todas as chamadas da base entram nos indicadores do cliente selecionado (exceto o recorte 77MED/UBS por Agente). Se a base de telefonia puder trazer mais de um cliente, os números se misturam. **Corrigido na 1.0.9:** a coluna filtra pelo cliente selecionado. O plano/contrato (`grupo`) continua sem filtrar, exceto 77MED/UBS por Agente.
- **T3.2 — `_parse_data` e `_data_excel` não unificados (`datas.py` não foi criado):** as versões têm comportamentos diferentes.
  - `_parse_data`: a de `bases_adicionais` devolve só a data e não trata serial do Excel (um número vira data perto de 1970 no pandas); a de `bases_nps` devolve `(data, (dia, mês))`, converte seriais e aceita datas sem ano.
  - `_data_excel`: a de `bases_nps` só aceita serial entre 1000 e 100000; a de `relatorio_lebes_pet` aceita datas, textos em vários formatos e o calendário 1904.
- **T3.2 — datas ISO em texto com dia e mês trocados:** `bases_adicionais._parse_data` e `bases_nps._parse_data` usam `pd.to_datetime(..., dayfirst=True)`, que lê `"2026-10-01"` como 10/01/2026. Afeta Telefonia, Reclamações e NPS só quando a base traz a data como texto ISO. É o mesmo erro corrigido no Relatório Resumido na 1.0.9.
- **T3.3 — hashes mantidos:** `validar` continua calculando o SHA-256 antes e depois da leitura, porque é a referência usada na checagem final. Numa gravação direta, as leituras completas caíram de 10 para 6. Nas checagens intermediárias, metadado diferente já reprova, sem recalcular o hash: a assinatura completa inclui a data de modificação, então o resultado seria o mesmo. Para relatório `.xlsb`, a checagem no início da gravação segue completa, porque a final usa a cópia convertida.
- **T5.2 — tabela única sem rótulo e sem quadro geral:** se o arquivo de NPS não tiver o quadro `Rede Mais Saúde` (ou a aba Consolidado), não há como calcular a razão. Nesse caso a tabela segue a escolha de antes (nome no bloco ou 5% da Frequência), em vez de ficar manual. Assim, arquivos de NPS antigos continuam funcionando como na 1.0.11.
- **T5.2/T5.4 — Santander:** a tabela única do Santander é sempre tratada como bloco do cliente, mesmo quando o arquivo não tem quadros do Santander. Sem isso, a regra da razão podia deixá-la manual, e a T5.4 pede "manter o cálculo pela Base".
- **T5.3 — relatório sem bloco do cliente:** quando o bloco do cliente não é encontrado, a simulação já parava antes de montar o detalhe (comportamento anterior, mantido): o detalhe da Base NPS não é gravado. Agora o bloco geral é gravado mesmo assim. **Decisão do Samuel (15/12/2026):** não é necessário gravar o detalhe nesse caso.
- **T5.3 — gravação só do bloco geral:** a gravação exigia a aba Base NPS no relatório mesmo sem detalhe a gravar. Agora essa aba só é procurada quando há registros de detalhe.
- **T6.3 × T4.4:** a Fase 4 ainda não foi feita. A T6.3 removeu `LojasLebes-Pet.png`/`.ico` e a entrada do `.png` no `datas` do `.spec`, o que cobre a T4.4.
