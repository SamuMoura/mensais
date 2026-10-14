# Automação do Relatório de Qualidade — Entrega 1

Aplicação local (Windows) que valida os arquivos e **simula** a importação de
ACIONAMENTOS.xlsx para as abas `Detalhes Atendimentos` e `Detalhes Consultas Online`.
**Nesta entrega nenhum arquivo é alterado nem gravado.**

## Requisitos
- Python 3.10+ (com Tkinter, já incluso no instalador oficial para Windows)
- `pip install -r requirements.txt`

## Como usar
```
python main.py
```
1. Selecione o Relatório de Qualidade (**.xlsx** — converta o .xlsb no Excel com "Salvar como").
2. Selecione o ACIONAMENTOS.xlsx.
3. (Opcional) indique onde o resultado será salvo (usado na próxima etapa).
4. **Validar arquivos** e depois **Simular importação**.

Sem interface (útil para diagnóstico):
```
python main.py --simular RELATORIO.xlsx ACIONAMENTOS.xlsx
```

## Testes
```
python -m unittest discover -s tests -v
```

## Módulos
| Arquivo | Responsabilidade |
|---|---|
| `main.py` | Ponto de entrada (interface ou linha de comando) |
| `interface.py` | Janela, seletores de arquivo, pré-visualização |
| `validacao.py` | Abas e cabeçalhos obrigatórios; próxima linha livre dos destinos |
| `mapeamento.py` | Colunas de origem x destino (único lugar a editar se a planilha mudar) |
| `regras.py` | Comentários (4.1) e direcionamento da telessaúde (4.2) |
| `processamento.py` | Leitura, conversão (CPF numérico, datas), classificação, resumo |
| `texto.py` | Normalização de texto (sem acento/caixa/espaços) |

## Decisões registradas
- Colunas localizadas **pelo nome** do cabeçalho (normalizado), não por posição.
- Origem lida: ACIONAMENTOS, AGENDAMENTOS, TELESSAÚDE. `CONTATO ATIVO E COBRANÇA` fica fora por ora.
- Consultas Online: `Benemed` = Tipo Usuário (Titular/Dependente); `Observação` = Status.
- CPF gravado como número; data como data. CPF mascarado (com "x") é mantido como texto, com aviso.
- **Pendência** (não gravada, listada no resumo): motivo vazio; telessaúde sem especialidade;
  especialidade com grafia suspeita de "Triagem"; motivo com cara de telessaúde mas grafia diferente.
- Especialidade de telessaúde desconhecida (ex.: Nutrição) vai para Consultas Online, com aviso.
- Novos dados serão **acrescentados** abaixo das linhas existentes.
