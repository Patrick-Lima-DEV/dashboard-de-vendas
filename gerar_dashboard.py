import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill, NamedStyle
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
import random
from datetime import datetime, timedelta

# Criar workbook
wb = Workbook()
ws_data = wb.active
ws_data.title = "Dados de Vendas"

# Estilos
header_style = NamedStyle(name="header", font=Font(bold=True, color="FFFFFF"), fill=PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid"), alignment=Alignment(horizontal="center"))
data_style = NamedStyle(name="data", alignment=Alignment(horizontal="center"))
border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

# Cabeçalhos
headers = ["Data", "Produto", "Região", "Quantidade", "Preço Unitário", "Total Vendas"]
for col_num, header in enumerate(headers, 1):
    cell = ws_data.cell(row=1, column=col_num, value=header)
    cell.style = header_style
    cell.border = border

# Produtos e regiões
produtos = ["Produto A", "Produto B", "Produto C"]
regioes = ["Norte", "Sul", "Leste", "Oeste"]

# Gerar mais dados: 100 linhas
start_date = datetime(2023, 1, 1)
for i in range(2, 102):  # Linhas 2 a 101
    data = start_date + timedelta(days=random.randint(0, 364))
    produto = random.choice(produtos)
    regiao = random.choice(regioes)
    quantidade = random.randint(10, 100)
    preco_unitario = round(random.uniform(50, 200), 2)
    total = quantidade * preco_unitario
    ws_data.cell(row=i, column=1, value=data.strftime("%Y-%m-%d")).style = data_style
    ws_data.cell(row=i, column=2, value=produto).style = data_style
    ws_data.cell(row=i, column=3, value=regiao).style = data_style
    cell_qtd = ws_data.cell(row=i, column=4, value=quantidade)
    cell_qtd.style = data_style
    cell_qtd.number_format = '#,##0'
    cell_pu = ws_data.cell(row=i, column=5, value=preco_unitario)
    cell_pu.style = data_style
    cell_pu.number_format = '"R$ "#,##0.00'
    cell_total = ws_data.cell(row=i, column=6, value=total)
    cell_total.style = data_style
    cell_total.number_format = '"R$ "#,##0.00'
    # Adicionar bordas
    for col in range(1, 7):
        ws_data.cell(row=i, column=col).border = border

# Ajustar largura das colunas
for col in range(1, 7):
    ws_data.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 15

# Criar aba Dashboard
ws_dash = wb.create_sheet("Dashboard")

# Título principal
ws_dash.cell(row=1, column=1, value="Dashboard de Vendas - Análise de Performance").font = Font(size=18, bold=True, color="4F81BD")
ws_dash.cell(row=1, column=1).alignment = Alignment(horizontal='center')
ws_dash.merge_cells('A1:I1')

# KPIs Section
ws_dash.cell(row=3, column=1, value="Indicadores Chave de Performance (KPIs)").font = Font(size=14, bold=True, color="FFFFFF")
ws_dash.cell(row=3, column=1).fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
ws_dash.cell(row=3, column=1).alignment = Alignment(horizontal='center')
ws_dash.merge_cells('A3:I3')

# Tabela auxiliar para produto mais vendido
ws_dash.cell(row=5, column=4, value="Produto").font = Font(bold=True)
ws_dash.cell(row=5, column=5, value="Contagem").font = Font(bold=True)

for idx, prod in enumerate(produtos, 6):
    ws_dash.cell(row=idx, column=4, value=prod)
    ws_dash.cell(row=idx, column=5, value=f"=COUNTIF('Dados de Vendas'!B2:B101, \"{prod}\")")

kpis = [
    ("Total Vendas", "=SUM('Dados de Vendas'!F2:F101)"),
    ("Média Vendas por Transação", "=AVERAGE('Dados de Vendas'!F2:F101)"),
    ("Número de Transações", "=COUNT('Dados de Vendas'!F2:F101)"),
    ("Produto Mais Vendido", "=INDEX(D6:D8, MATCH(MAX(E6:E8), E6:E8, 0))"),
]

for idx, (label, formula) in enumerate(kpis, 5):
    ws_dash.cell(row=idx, column=1, value=label).font = Font(bold=True)
    cell = ws_dash.cell(row=idx, column=2, value=formula)
    cell.font = Font(size=12)
    if "Vendas" in label or "Média" in label:
        cell.number_format = '"R$ "#,##0.00'
    elif "Número" in label:
        cell.number_format = '#,##0'

# Gráficos Section
ws_dash.cell(row=10, column=1, value="Visualizações").font = Font(size=14, bold=True, color="FFFFFF")
ws_dash.cell(row=10, column=1).fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
ws_dash.cell(row=10, column=1).alignment = Alignment(horizontal='center')
ws_dash.merge_cells('A10:I10')

# Gráfico de Barras: Vendas por Produto
chart_bar = BarChart()
chart_bar.title = "Vendas Totais por Produto"
chart_bar.y_axis.title = "Total Vendas (R$)"
chart_bar.x_axis.title = "Produto"
chart_bar.style = 10  # Estilo do gráfico

# Tabela auxiliar para produtos
ws_dash.cell(row=12, column=1, value="Produto").font = Font(bold=True)
ws_dash.cell(row=12, column=2, value="Total Vendas").font = Font(bold=True)

for idx, prod in enumerate(produtos, 13):
    ws_dash.cell(row=idx, column=1, value=prod)
    cell = ws_dash.cell(row=idx, column=2, value=f"=SUMIF('Dados de Vendas'!B:B, \"{prod}\", 'Dados de Vendas'!F:F)")
    cell.number_format = '"R$ "#,##0.00'

data = Reference(ws_dash, min_col=2, min_row=13, max_row=15)
cats = Reference(ws_dash, min_col=1, min_row=13, max_row=15)
chart_bar.add_data(data, titles_from_data=True)
chart_bar.set_categories(cats)
ws_dash.add_chart(chart_bar, "A17")

# Gráfico de Pizza: Distribuição por Região
chart_pie = PieChart()
chart_pie.title = "Distribuição de Vendas por Região"
chart_pie.style = 3

# Tabela auxiliar para regiões
ws_dash.cell(row=12, column=4, value="Região").font = Font(bold=True)
ws_dash.cell(row=12, column=5, value="Total Vendas").font = Font(bold=True)

for idx, reg in enumerate(regioes, 13):
    ws_dash.cell(row=idx, column=4, value=reg)
    cell = ws_dash.cell(row=idx, column=5, value=f"=SUMIF('Dados de Vendas'!C:C, \"{reg}\", 'Dados de Vendas'!F:F)")
    cell.number_format = '"R$ "#,##0.00'

data_pie = Reference(ws_dash, min_col=5, min_row=13, max_row=16)
cats_pie = Reference(ws_dash, min_col=4, min_row=13, max_row=16)
chart_pie.add_data(data_pie, titles_from_data=True)
chart_pie.set_categories(cats_pie)
ws_dash.add_chart(chart_pie, "G17")

# Gráfico de Linha: Vendas Mensais
chart_line = LineChart()
chart_line.title = "Tendência de Vendas Mensais"
chart_line.y_axis.title = "Total Vendas (R$)"
chart_line.x_axis.title = "Mês"
chart_line.style = 12

# Dados mensais
ws_dash.cell(row=40, column=1, value="Mês").font = Font(bold=True)
ws_dash.cell(row=40, column=2, value="Total Vendas").font = Font(bold=True)

for i in range(1, 13):
    mes = f"2023-{i:02d}"
    ws_dash.cell(row=40+i, column=1, value=mes)
    cell = ws_dash.cell(row=40+i, column=2, value=f"=SUMIFS('Dados de Vendas'!F:F, 'Dados de Vendas'!A:A, \">={mes}-01\", 'Dados de Vendas'!A:A, \"<{mes}-31\")")
    cell.number_format = '"R$ "#,##0.00'

data_line = Reference(ws_dash, min_col=2, min_row=41, max_row=52)
cats_line = Reference(ws_dash, min_col=1, min_row=41, max_row=52)
chart_line.add_data(data_line, titles_from_data=True)
chart_line.set_categories(cats_line)
ws_dash.add_chart(chart_line, "A55")

# Ajustar largura das colunas no dashboard
for col in range(1, 10):
    ws_dash.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 15

# Salvar
wb.save("dashboard_vendas.xlsx")
print("Dashboard profissional criado com sucesso!")