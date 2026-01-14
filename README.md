# Dashboard de Vendas no Excel - Versão Profissional

Este projeto demonstra a criação de um dashboard de vendas elegante e profissional utilizando dados fictícios gerados programaticamente. O objetivo é transformar dados brutos em visualizações claras e impactantes para análise de desempenho de vendas, com foco em design visual atrativo.

## Descrição do Projeto

O dashboard inclui:
- Uma aba "Dados de Vendas" com 100 transações de vendas (dados mais robustos para análise).
- Uma aba "Dashboard" com:
  - Título elegante e seções organizadas.
  - KPIs avançados: Total Vendas, Média por Transação, Número de Transações, Produto Mais Vendido.
  - Três gráficos profissionais: Barras (vendas por produto), Pizza (distribuição por região), Linha (tendência mensal).
  - Estilos visuais: Cores corporativas (azul), bordas, alinhamentos, fontes diferenciadas.

## Dados Utilizados

Os dados são fictícios e incluem:
- **Colunas**: Data, Produto, Região, Quantidade, Preço Unitário, Total Vendas
- **Produtos**: Produto A, Produto B, Produto C
- **Regiões**: Norte, Sul, Leste, Oeste
- **Período**: Todo o ano de 2023 (datas aleatórias)
- **Volume**: 100 transações para maior realismo

## Como Reproduzir

1. Certifique-se de ter Python instalado.
2. Instale as dependências: `pip install openpyxl`
3. Execute o script: `python gerar_dashboard.py`
4. Abra o arquivo `dashboard_vendas.xlsx` no Excel para visualizar o dashboard profissional.

## Arquivos

- `gerar_dashboard.py`: Script Python que gera o arquivo Excel com design elegante.
- `dashboard_vendas.xlsx`: Arquivo Excel com o dashboard concluído e visual profissional.
- `README.md`: Este arquivo de documentação.
- `.gitignore`: Arquivos a ignorar no versionamento.

## Tecnologias Utilizadas

- Python
- Biblioteca openpyxl para manipulação avançada de Excel (estilos, gráficos, fórmulas)
- Gráficos e fórmulas no Excel

Para mais detalhes, consulte o código fonte. Este dashboard é ideal para apresentações e tomadas de decisão baseadas em dados.