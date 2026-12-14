
import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference

#olha a planilha de vendas
vendas = pd.read_excel("vendas.xlsx")

#arruma os dados e cria a coluna com o valor total de cada venda
vendas["data"] = pd.to_datetime(vendas["data"])
vendas["total"] = vendas["quantidade"] * vendas["preco_unitario"]

#fqz um resumo por produto
por_produto = vendas.groupby("produto").agg(
    quantidade_vendida=("quantidade", "sum"),
    valor_total=("total", "sum"),
).sort_values("valor_total", ascending=False)

#resume por mes
vendas["mes"] = vendas["data"].dt.strftime("%m/%Y")
por_mes = vendas.groupby("mes").agg(
    quantidade_vendida=("quantidade", "sum"),
    valor_total=("total", "sum"),
)

#um rank de vendedores
por_vendedor = vendas.groupby("vendedor").agg(
    vendas_realizadas=("produto", "count"),
    valor_total=("total", "sum"),
).sort_values("valor_total", ascending=False)

#vai salva tudo numa planilha nova, uma aba pra cada resumo
with pd.ExcelWriter("relatorio.xlsx") as arquivo:
    por_produto.to_excel(arquivo, sheet_name="Por produto")
    por_mes.to_excel(arquivo, sheet_name="Por mês")
    por_vendedor.to_excel(arquivo, sheet_name="Vendedores")

#agr coloca um gráfico de barras na aba por produto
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

#mostra o resumão no terminal
print("Relatório gerado: relatorio.xlsx")
print(f"Total vendido no período: R$ {vendas['total'].sum():.2f}")
print(f"Produto que mais vendeu: {por_produto.index[0]}")
print(f"Melhor vendedor: {por_vendedor.index[0]}")
