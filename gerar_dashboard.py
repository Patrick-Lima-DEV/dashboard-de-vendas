import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.chart import BarChart, LineChart, Reference
import random
from datetime import datetime, timedelta

# Criar workbook
wb = Workbook()
ws_data = wb.active
ws_data.title = "Dados de Vendas"

# Cabeçalhos
headers = ["Data", "Produto", "Região", "Quantidade", "Preço Unitário", "Total Vendas"]
for col_num, header in enumerate(headers, 1):
    ws_data.cell(row=1, column=col_num, value=header).font = Font(bold=True)

# Produtos e regiões
produtos = ["Produto A", "Produto B", "Produto C"]
regioes = ["Norte", "Sul", "Leste", "Oeste"]

# Gerar dados para 12 meses
start_date = datetime(2023, 1, 1)
for i in range(2, 13):  # Linhas 2 a 12
    data = start_date + timedelta(days=(i-2)*30)  # Aproximadamente mensal
    produto = random.choice(produtos)
    regiao = random.choice(regioes)
    quantidade = random.randint(10, 100)
    preco_unitario = round(random.uniform(50, 200), 2)
    total = quantidade * preco_unitario
    ws_data.cell(row=i, column=1, value=data.strftime("%Y-%m-%d"))
    ws_data.cell(row=i, column=2, value=produto)
    ws_data.cell(row=i, column=3, value=regiao)
    ws_data.cell(row=i, column=4, value=quantidade)
    ws_data.cell(row=i, column=5, value=preco_unitario)
    ws_data.cell(row=i, column=6, value=total)

# Criar aba Dashboard
ws_dash = wb.create_sheet("Dashboard")

# Título
ws_dash.cell(row=1, column=1, value="Dashboard de Vendas").font = Font(size=16, bold=True)
ws_dash.cell(row=1, column=1).alignment = Alignment(horizontal='center')
ws_dash.merge_cells('A1:E1')

# KPIs
ws_dash.cell(row=3, column=1, value="Total Vendas:").font = Font(bold=True)
ws_dash.cell(row=3, column=2, value="=SUM('Dados de Vendas'!F2:F12)")

ws_dash.cell(row=4, column=1, value="Média Vendas por Mês:").font = Font(bold=True)
ws_dash.cell(row=4, column=2, value="=AVERAGE('Dados de Vendas'!F2:F12)")

# Gráfico de Barras: Vendas por Produto
chart_bar = BarChart()
chart_bar.title = "Vendas Totais por Produto"
chart_bar.y_axis.title = "Total Vendas"
chart_bar.x_axis.title = "Produto"

# Dados para gráfico (usar SUMIF)
# Para simplificar, calcular manualmente ou usar fórmulas
# Como openpyxl não calcula, vamos adicionar uma tabela auxiliar

# Adicionar tabela auxiliar na aba Dashboard
ws_dash.cell(row=6, column=1, value="Produto").font = Font(bold=True)
ws_dash.cell(row=6, column=2, value="Total Vendas").font = Font(bold=True)

for idx, prod in enumerate(produtos, 7):
    ws_dash.cell(row=idx, column=1, value=prod)
    ws_dash.cell(row=idx, column=2, value=f"=SUMIF('Dados de Vendas'!B:B, \"{prod}\", 'Dados de Vendas'!F:F)")

# Gráfico de barras
data = Reference(ws_dash, min_col=2, min_row=7, max_row=9)
cats = Reference(ws_dash, min_col=1, min_row=7, max_row=9)
chart_bar.add_data(data, titles_from_data=True)
chart_bar.set_categories(cats)
ws_dash.add_chart(chart_bar, "A10")

# Gráfico de Linha: Vendas ao longo do tempo
chart_line = LineChart()
chart_line.title = "Vendas Mensais"
chart_line.y_axis.title = "Total Vendas"
chart_line.x_axis.title = "Mês"

# Dados mensais
ws_dash.cell(row=6, column=4, value="Mês").font = Font(bold=True)
ws_dash.cell(row=6, column=5, value="Total Vendas").font = Font(bold=True)

for i in range(1, 13):
    mes = f"2023-{i:02d}"
    ws_dash.cell(row=6+i, column=4, value=mes)
    ws_dash.cell(row=6+i, column=5, value=f"=SUMIFS('Dados de Vendas'!F:F, 'Dados de Vendas'!A:A, \">={mes}-01\", 'Dados de Vendas'!A:A, \"<{mes}-31\")")

data_line = Reference(ws_dash, min_col=5, min_row=7, max_row=18)
cats_line = Reference(ws_dash, min_col=4, min_row=7, max_row=18)
chart_line.add_data(data_line, titles_from_data=True)
chart_line.set_categories(cats_line)
ws_dash.add_chart(chart_line, "G10")

# Salvar
wb.save("dashboard_vendas.xlsx")
print("Dashboard criado com sucesso!")