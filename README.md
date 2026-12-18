# Automação de planilhas em Python

Script que lê um CSV bagunçado — espaços extras, linhas duplicadas, valores
em texto (`R$ 1.234,56`), datas em formatos mistos — limpa os dados e gera um
relatório em Excel pronto para uso.

Projeto de estudo/portfólio: automação de tarefas repetitivas com Python,
o tipo de trabalho que faço em projetos freelance.

## Antes → depois

**Entrada** (`dados_exemplo.csv`): separador `;`, espaços nas bordas,
duplicado, linha sem cliente, valor como texto.

**Saída** (`relatorio.xlsx`):
- aba `dados_limpos`: dados padronizados, sem duplicados, valor numérico e
  data de verdade;
- aba `resumo`: quantidade, total e média de valor por categoria.

## Como rodar

```bash
pip install -r requirements.txt
python limpeza_planilha.py dados_exemplo.csv relatorio.xlsx
```

Saída no terminal com os dados de exemplo (7 linhas lidas, sai 1 duplicada
e 1 sem cliente):

```text
Linhas lidas: 7 | Linhas no relatório: 5
Relatório salvo em: relatorio.xlsx
```

Aba `resumo` gerada a partir do exemplo:

| categoria   | quantidade | total   | media   |
|-------------|-----------:|--------:|--------:|
| Automação   | 2          | 2050.50 | 1025.25 |
| Consultoria | 1          | 1500.00 | 1500.00 |
| Planilhas   | 2          | 730.75  | 365.38  |

## Testes

```bash
python -m unittest -v
```

Cobrem remoção de duplicados/sem cliente, conversão de `R$ 1.234,56` para
número, datas mistas para `datetime` ordenadas e padronização de colunas.

## O que o script faz

1. Padroniza nomes de colunas e remove espaços extras;
2. Remove linhas vazias e duplicadas;
3. Converte `R$ 1.234,56` para número e datas mistas para `datetime`;
4. Descarta linhas sem cliente ou sem valor;
5. Gera o Excel com dados limpos + resumo agrupado por categoria.

## Stack

Python · pandas · openpyxl
