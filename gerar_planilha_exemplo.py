# Gera a planilha de vendas de exemplo (vendas.xlsx)
# Rode este arquivo uma vez se quiser testar o automatizador
# sem ter uma planilha de vendas de verdade.

import random
import pandas as pd

random.seed(7)

produtos = [
    ("Teclado mecânico", 189.90),
    ("Mouse óptico", 39.90),
    ("Monitor 24\"", 749.00),
    ("Cabo HDMI", 24.90),
    ("Headset gamer", 159.90),
]
vendedores = ["Ana", "Bruno", "Carla", "Raisson"]

linhas = []
for mes in [10, 11, 12]:
    for _ in range(20):
        nome, preco = random.choice(produtos)
        linhas.append({
            "data": f"2026-{mes:02d}-{random.randint(1, 28):02d}",
            "produto": nome,
            "quantidade": random.randint(1, 5),
            "preco_unitario": preco,
            "vendedor": random.choice(vendedores),
        })

vendas = pd.DataFrame(linhas).sort_values("data")
vendas.to_excel("vendas.xlsx", index=False)
print(f"Planilha vendas.xlsx gerada com {len(vendas)} vendas de exemplo.")
