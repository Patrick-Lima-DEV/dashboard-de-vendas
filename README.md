# Dashboard de Vendas no Excel

Este projeto demonstra a criação de um dashboard de vendas utilizando dados fictícios gerados programaticamente. O objetivo é transformar dados brutos em visualizações claras para análise de desempenho de vendas.

## Descrição do Projeto

O dashboard inclui:
- Uma aba "Dados de Vendas" com dados mensais de vendas (janeiro a dezembro de 2023).
- Uma aba "Dashboard" com KPIs (Total Vendas, Média Vendas por Mês), gráficos de barras para vendas por produto e gráfico de linha para vendas mensais.

## Dados Utilizados

Os dados são fictícios e incluem:
- **Colunas**: Data, Produto, Região, Quantidade, Preço Unitário, Total Vendas
- **Produtos**: Produto A, Produto B, Produto C
- **Regiões**: Norte, Sul, Leste, Oeste
- **Período**: Janeiro a dezembro de 2023

## Como Reproduzir

1. Certifique-se de ter Python instalado.
2. Instale as dependências: `pip install openpyxl`
3. Execute o script: `python gerar_dashboard.py`
4. Abra o arquivo `dashboard_vendas.xlsx` no Excel para visualizar o dashboard.

## Arquivos

- `gerar_dashboard.py`: Script Python que gera o arquivo Excel.
- `dashboard_vendas.xlsx`: Arquivo Excel com o dashboard concluído.
- `README.md`: Este arquivo de documentação.

## Tecnologias Utilizadas

- Python
- Biblioteca openpyxl para manipulação de Excel
- Gráficos e fórmulas no Excel

Para mais detalhes, consulte o código fonte.