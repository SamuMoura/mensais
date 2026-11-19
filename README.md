# Automação do Relatório de Qualidade

**Versão do aplicativo: v1.0.5.**

Aplicação local para catalogar clientes de `ACIONAMENTOS`, validar relatórios, simular a classificação e acrescentar os registros em uma **nova cópia XLSX**. A seleção de cliente e grupo continua obrigatória para impedir mistura de dados.

## Formatos e modelos suportados

A leitura/simulação usa pandas com o engine Calamine e aceita arquivos de origem e relatórios `.xlsx`, `.xlsm` e `.xlsb`. Os quatro modelos preservam seus próprios layouts e são reconhecidos por títulos de abas e cabeçalhos, sem assumir uma ordem fixa de colunas:

A gravação é em `.xlsx` e já abrange os quatro layouts, usando os cabeçalhos efetivamente encontrados. Modelos `.xlsb` (como MedicFacil e Supermercado Lopes) podem ser lidos e gravados quando o LibreOffice está instalado: durante a gravação, o aplicativo converte o modelo apenas para uma cópia temporária `.xlsx` e preserva o arquivo original. Sem LibreOffice, salve manualmente o modelo como `.xlsx` antes de gravar. A origem `ACIONAMENTOS` ainda pode ser `.xlsb`.

A aplicação não grava diretamente em `.xlsb` e não depende de Excel COM/`pywin32`. Se precisar de um `.xlsb` final, converta manualmente a cópia `.xlsx` gerada pelo programa no Excel. Os arquivos de entrada nunca são alterados.

## Mapeamentos implementados

- Cabeçalhos opcionais são localizados por nome; a ordem das colunas pode variar. Campos que não existem no layout não são gravados.

- **Todos:** registros de cancelamento permanecem como pendências e não são gravados automaticamente. A origem `CONTATO ATIVO E COBRANÇA` só alimenta Contatos Ativos quando `Tipo Solicitação` normalizada é exatamente `CONTATO ATIVO`.
- **TopMed:** os planos `COMBO CHECK-UP MULHER FAMILIAR` e `COMBO CHECK-UP MULHER INDIVIDUAL` entram no recorte específico com ou sem o sufixo final `- CHECK-UP`, conforme a grafia encontrada na base de origem.

## Requisitos e instalação

- Python 3.10 ou posterior;
- Tkinter para a interface gráfica;
- dependências do projeto instaladas com:

```bash
python -m pip install -r requirements.txt
```

`requirements.txt` inclui `openpyxl`, `pandas`, `python-calamine` e `numpy`. Calamine lê os valores das planilhas; na validação XLSX, a descoberta de tabelas e fórmulas é feita por leitura incremental do XML, sem carregar a pasta inteira nem percorrer a cauda de formatação residual. A gravação continua alterando somente os XMLs das abas/tabelas de destino para preservar componentes não suportados por outras bibliotecas.

## Interface gráfica

```bash
python main.py
```

1. Selecione o relatório-modelo e o arquivo `ACIONAMENTOS`. Ambos podem ser `.xlsx`, `.xlsm` ou `.xlsb` para leitura/simulação.
2. Carregue a lista de clientes e selecione o cliente. Para E+ Saúde e Cardif, selecione também o grupo de contratos.
3. Use **Validar arquivos** e **Simular importação**. Revise o resumo, as prévias e as pendências.
4. Para gravar, informe um caminho `.xlsx` e use **Gravar nova cópia**. Se o modelo estiver em `.xlsb`, o aplicativo usará uma cópia temporária quando o LibreOffice estiver disponível; caso contrário, salve uma cópia `.xlsx` manualmente.

A gravação exige confirmação explícita; se o destino já existir, há uma segunda confirmação para substituí-lo. A aplicação não escreve sobre os arquivos de entrada.

### Assistência Pet — Lojas Lebes

1. Abra **Assistência Pet**, selecione o relatório de qualidade, a base **ACIONAMENTOS** e a exportação **Análises Sinistros**. Telefonia e Reclamações podem ser anexadas como entradas opcionais. Ao selecionar a base de sinistros, as competências de **Dt Pagto** são lidas imediatamente — não é preciso esperar pela validação.
2. Carregue os clientes de ACIONAMENTOS e selecione explicitamente o cliente e o grupo, quando solicitado. Valide os arquivos e use **Simular processamento** para revisar os totais mensais e Pet.
3. Informe **Salvar resultado como** ou escolha o destino no diálogo de gravação. Use **Gravar nova cópia XLSX** para processar as abas mensais RMS e acrescentar os registros na aba **Reembolsos Pet** da mesma cópia. Se já houver registros na competência Pet escolhida, a gravação é bloqueada para evitar duplicidade.

O programa provisório é gravado como **PET LEBES** e um aviso de revisão é inserido em B3. O agente deve conferir e corrigir o plano de cada registro no sistema antes de finalizar. Os valores das categorias preservam o formato monetário do modelo ao inserir linhas, mesmo quando a última linha existente está vazia naquela categoria; formatações inconsistentes de linhas vazias posteriores não são herdadas. Os erros de validação, simulação e gravação ficam detalhados no painel de resultado da própria tela Pet. Os originais ficam intactos e falhas não publicam uma cópia parcial. **NPS/CSAT geral permanece manual**; esta tela não importa a base de **Tele Consulta Pet**. O ícone da janela e o executável usam a marca RMS; a navegação usa um glifo genérico de cachorro para identificar a área Pet.

Na gravação mensal, cabeçalhos de destino **Sub Motivo da Solicitação** recebem o conteúdo de **Submotivo Solicitação** da origem, nos destinos aplicáveis.

## Linha de comando

O cliente é obrigatório em `--simular` e `--gravar`:

```bash
python main.py --listar-clientes ACIONAMENTOS.xlsb
python main.py --simular RELATORIO.xlsb ACIONAMENTOS.xlsx --cliente "MEDICFACIL"
python main.py --simular RELATORIO.xlsx ACIONAMENTOS.xlsx --cliente "E+SAUDE" --grupo 77MED
python main.py --gravar RELATORIO.xlsx ACIONAMENTOS.xlsx SAIDA.xlsx --cliente "CLIENTE"
```

`--gravar` aceita relatório-modelo `.xlsx` ou `.xlsb` e arquivo de saída `.xlsx`. Para `.xlsb`, o LibreOffice é usado somente durante a gravação para criar uma cópia temporária `.xlsx`; a conversão da saída para XLSB, se necessária, fica por conta do usuário.

## Regras de negócio mantidas

- Origens: `ACIONAMENTOS`, `AGENDAMENTOS`, `TELESSAÚDE` e `CONTATO ATIVO E COBRANÇA`.
- Para TELESSAÚDE, usa-se somente `Data`; `DATA TRIAGEM` e `DATA CONSULTA` são ignoradas.
- `AGENDAMENTOS` pode alimentar tanto Atendimentos quanto Agendamentos, conforme a classificação atual.
- A seleção de cliente/grupo, a classificação, as pendências, as conversões de datas/CPFs e a fórmula de redução permanecem protegidas por testes.

## Testes

```bash
python -m unittest discover -s tests -v
```

O comando acima executa os testes unittest. A suíte inclui regressões sintéticas para os fluxos mensal, resumido e Lebes Pet, carregamento de competência antes da validação geral, aliases de submotivo, o recorte TopMed Check-Up Mulher com título na coluna C e linhas 35–37, incluindo a variante de Plano sem o sufixo final observada na base real, campos opcionais, mapeamentos condicionais, fórmulas, expansão de tabelas, herança de estilo monetário em categorias vazias, gravação de linhas OOXML esparsas, composição mensal+Pet em uma única cópia, conversão temporária XLSB com comparação de identidade de arquivo compatível com caminhos Windows 8.3/longos, formato de saída e proteção dos arquivos de entrada. Os testes sintéticos não substituem uma homologação final no Excel com cópias `.xlsx` convertidas pelo usuário, especialmente para revisar a aparência e os objetos específicos de cada arquivo real.

Além da suíte, cópias temporárias dos quatro modelos reais foram exercitadas com dados sintéticos e reabertas com LibreOffice/openpyxl. As duas planilhas de origem `.xlsb` foram convertidas para esse teste somente em uma pasta temporária; isso não altera os arquivos do projeto e não substitui a conversão de produção no Microsoft Excel nem a conferência visual final.

## Desempenho e reutilização

A interface mantém o resultado da validação para a simulação seguinte. A validação é reaproveitada somente enquanto o conteúdo dos dois arquivos de entrada permanece idêntico (fingerprints SHA-256) e a simulação corresponde ao mesmo cliente/grupo. Alterar uma entrada invalida validação e simulação; alterar apenas o cliente invalida a simulação; alterar o caminho de saída não invalida nenhuma delas. Se arquivos ou seleção mudarem enquanto uma simulação assíncrona estiver em andamento, o resultado será descartado.

## Módulos principais

| Arquivo | Responsabilidade |
|---|---|
| `main.py` | Interface gráfica e CLI |
| `interface.py` | Seleção de arquivos/clientes, prévias e fluxo seguro de gravação |
| `planilhas.py` | Leitura Excel por pandas/Calamine e conversão de tipos |
| `leitura.py` | Leitura de registros de `ACIONAMENTOS` |
| `validacao.py` | Reconhecimento de abas/cabeçalhos e precondições de gravação |
| `mapeamento.py` | Aliases, campos de origem e mapeamentos por destino/layout |
| `filtro.py`, `regras.py` | Seleção segura de clientes e regras de classificação |
| `processamento.py` | Simulação, conversões, resumo, pendências e avisos |
| `gravacao.py` | Gravação XML preservadora de cópia `.xlsx` |
| `relatorio_lebes_pet.py` | Validação e simulação Pet; gravação integrada ao relatório mensal RMS |

## Compilação no GitHub Actions

O repositório já inclui o workflow `.github/workflows/build-windows.yml`. Ele verifica a sintaxe e os imports principais, compila um executável Windows sem console usando PyInstaller e publica o arquivo `AutomacaoRelatorios-windows.zip` como artefato da execução.

Para gerar uma compilação:

1. Faça push para a branch `main` ou abra um Pull Request.
2. No GitHub, abra **Actions → Build Windows → Run workflow** para iniciar manualmente, se necessário.
3. Ao final, baixe o artefato **AutomacaoRelatorios-windows**.
4. Em pushes de tags no formato `v*` — por exemplo, `v1.0.0` — o workflow também cria uma GitHub Release e anexa o ZIP automaticamente.

O pacote contém `AutomacaoRelatorios.exe` e `README.md`.

O aplicativo é compilado para Windows com Python 3.12. O Tkinter já faz parte da distribuição oficial do Python para Windows e não precisa ser instalado separadamente.

## Compilação local no Windows

```powershell
python -m venv .venv
.venv\\Scripts\\Activate.ps1
python -m pip install -r requirements.txt
python -m unittest discover -s tests -v
python -m PyInstaller --noconfirm --clean AutomacaoRelatorios.spec
```

O executável será criado em `dist\\AutomacaoRelatorios.exe`.
