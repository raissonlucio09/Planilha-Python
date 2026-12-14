# Automatizador de Planilhas de Vendas

Projeto em Python que lê uma planilha de vendas e gera um relatório pronto,
sem precisar fazer conta na mão no Excel.

**Autor:** Raisson Lúcio da Silva — estudante de Análise e Desenvolvimento de Sistemas (Uninove)

## O que ele faz

- Lê a planilha `vendas.xlsx` (data, produto, quantidade, preço unitário e vendedor)
- Calcula o valor total de cada venda
- Gera a planilha `relatorio.xlsx` com três abas:
  - **Por produto** — quantidade vendida e valor total de cada produto, com gráfico de barras
  - **Por mês** — quanto foi vendido em cada mês
  - **Vendedores** — ranking de quem mais vendeu
- Mostra no terminal o total do período, o produto que mais vendeu e o melhor vendedor

## Tecnologias

- Python
- pandas (leitura e resumo dos dados)
- openpyxl (criação da planilha e do gráfico)

## Como rodar

```bash
pip install pandas openpyxl
python automatizador.py
```

É só deixar a planilha `vendas.xlsx` na mesma pasta do script e rodar.
O relatório sai pronto em `relatorio.xlsx`.
