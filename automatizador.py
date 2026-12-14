# Automatizador de planilhas de vendas
# Autor: Raisson Lúcio da Silva
#
# O que ele faz:
# - lê a planilha vendas.xlsx
# - calcula o valor total de cada venda
# - gera um relatório novo (relatorio.xlsx) com o resumo por produto,
#   por mês e o ranking de vendedores, já com gráfico

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference

# 1) Lê a planilha de vendas
vendas = pd.read_excel("vendas.xlsx")

# 2) Arruma os dados: garante que a data é data mesmo
#    e cria a coluna com o valor total de cada venda
vendas["data"] = pd.to_datetime(vendas["data"])
vendas["total"] = vendas["quantidade"] * vendas["preco_unitario"]

# 3) Resumo por produto: quanto vendeu de cada um
por_produto = vendas.groupby("produto").agg(
    quantidade_vendida=("quantidade", "sum"),
    valor_total=("total", "sum"),
).sort_values("valor_total", ascending=False)

# 4) Resumo por mês: quanto vendeu em cada mês
vendas["mes"] = vendas["data"].dt.strftime("%m/%Y")
por_mes = vendas.groupby("mes").agg(
    quantidade_vendida=("quantidade", "sum"),
    valor_total=("total", "sum"),
)

# 5) Ranking de vendedores
por_vendedor = vendas.groupby("vendedor").agg(
    vendas_realizadas=("produto", "count"),
    valor_total=("total", "sum"),
).sort_values("valor_total", ascending=False)

# 6) Salva tudo numa planilha nova, uma aba pra cada resumo
with pd.ExcelWriter("relatorio.xlsx") as arquivo:
    por_produto.to_excel(arquivo, sheet_name="Por produto")
    por_mes.to_excel(arquivo, sheet_name="Por mês")
    por_vendedor.to_excel(arquivo, sheet_name="Vendedores")

# 7) Coloca um gráfico de barras na aba "Por produto"
planilha = load_workbook("relatorio.xlsx")
aba = planilha["Por produto"]

grafico = BarChart()
grafico.title = "Valor vendido por produto"
grafico.y_axis.title = "R$"
dados = Reference(aba, min_col=3, min_row=1, max_row=len(por_produto) + 1)
categorias = Reference(aba, min_col=1, min_row=2, max_row=len(por_produto) + 1)
grafico.add_data(dados, titles_from_data=True)
grafico.set_categories(categorias)
aba.add_chart(grafico, "E2")

planilha.save("relatorio.xlsx")

# 8) Mostra um resumão no terminal
print("Relatório gerado: relatorio.xlsx")
print(f"Total vendido no período: R$ {vendas['total'].sum():.2f}")
print(f"Produto que mais vendeu: {por_produto.index[0]}")
print(f"Melhor vendedor: {por_vendedor.index[0]}")
