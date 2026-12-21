# Automação de planilhas em Python

![Automação de Planilhas](docs/capa.svg)

![Python](https://img.shields.io/badge/python-3.10%2B-blue?logo=python&logoColor=white) [![testes](https://github.com/ARGENTUM21/automacao-planilhas-python/actions/workflows/testes.yml/badge.svg)](https://github.com/ARGENTUM21/automacao-planilhas-python/actions/workflows/testes.yml) ![licença MIT](https://img.shields.io/badge/licen%C3%A7a-MIT-green) ![testes](https://img.shields.io/badge/testes-13%20testes-brightgreen)

Script que lê um CSV bagunçado — espaços extras, linhas duplicadas, valores
em texto (`R$ 1.234,56` ou `1234.56`), datas em formatos mistos — limpa os
dados e gera um relatório em Excel ou CSV pronto para uso.

Projeto de estudo/portfólio: automação de tarefas repetitivas com Python,
o tipo de trabalho que faço em projetos freelance.

## Antes → depois

**Entrada** (`dados_exemplo.csv`): separador `;`, espaços nas bordas,
duplicado, linha sem cliente, valor como texto.

**Saída em Excel** (`relatorio.xlsx`):
- aba `dados_limpos`: dados padronizados, sem duplicados, valor numérico e
  data de verdade;
- aba `resumo`: quantidade, total e média de valor por categoria.

**Saída em CSV** (`relatorio.csv`): os mesmos dados limpos no arquivo
principal e o resumo em `relatorio_resumo.csv`, ao lado dele.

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

Resumo (`resumo` no Excel / `relatorio_resumo.csv` no CSV) gerado a partir
do exemplo:

| categoria   | quantidade | total   | media   |
|-------------|-----------:|--------:|--------:|
| Automação   | 2          | 2050.50 | 1025.25 |
| Consultoria | 1          | 1500.00 | 1500.00 |
| Planilhas   | 2          | 730.75  | 365.38  |

## CLI

```text
usage: limpeza_planilha.py [-h] [--formato {xlsx,csv}] [-v] [entrada] [saida]

positional arguments:
  entrada               CSV de entrada (padrão: dados_exemplo.csv)
  saida                 arquivo de saída (padrão: relatorio.xlsx)

options:
  -h, --help            show this help message and exit
  --formato {xlsx,csv}  formato da saída (padrão: inferido da extensão de
                        SAIDA; csv também gera <nome>_resumo.csv)
  -v, --verbose         mostra mensagens de diagnóstico (logging em DEBUG)
```

Exemplo em CSV — o formato é inferido da extensão `.csv` e o resumo vai
para `relatorio_resumo.csv`:

```bash
python limpeza_planilha.py dados_exemplo.csv relatorio.csv
```

```text
Resumo salvo em: relatorio_resumo.csv
Linhas lidas: 7 | Linhas no relatório: 5
Relatório salvo em: relatorio.csv
```

Arquivo inexistente, vazio ou sem nenhuma linha válida após a limpeza
gera uma mensagem de erro clara e código de saída 1:

```text
$ python limpeza_planilha.py nao_existe.csv relatorio.xlsx
Erro: Arquivo de entrada não encontrado: nao_existe.csv
```

## Testes

```bash
python -m unittest -v
```

São 13 testes (`unittest`, sem dependências extras), cobrindo: remoção de
duplicados/sem cliente, conversão de `R$ 1.234,56` e de `1234.56` (sem
vírgula) para número, datas mistas para `datetime` ordenadas, padronização
de colunas, o resumo por categoria, a geração de relatório XLSX e CSV em
pasta temporária com leitura de volta dos arquivos, e os erros de arquivo
inexistente/vazio/sem linhas válidas (incluindo `main` retornando 1). 

## O que o script faz

1. Padroniza nomes de colunas e remove espaços extras;
2. Remove linhas vazias e duplicadas;
3. Converte `R$ 1.234,56`/`1234.56` para número e datas mistas para
   `datetime`;
4. Descarta linhas sem cliente ou sem valor;
5. Gera o relatório (Excel com dados limpos + resumo, ou CSV + arquivo de
   resumo) agrupando quantidade, total e média por categoria.

## Estrutura do projeto

```text
.
├── dados_exemplo.csv             # CSV de exemplo (bagunçado de propósito)
├── limpeza_planilha.py           # script/CLI (limpar, resumir, gerar_relatorio)
├── test_limpeza_planilha.py      # 13 testes com unittest
├── pyproject.toml                # metadados do projeto
├── requirements.txt              # pandas e openpyxl
├── LICENSE                       # MIT
└── README.md
```

## Stack

Python · pandas · openpyxl
