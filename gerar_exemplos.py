"""Gera planilhas de vendas fictícias para testar o consolidador"""
import random
from pathlib import Path

import pandas as pd

PRODUTOS = {"Caderno": 15.90, "Caneta": 2.50, "Mochila": 89.90, "Estojo": 24.00}
LOJAS = ["Centro", "Shopping", "Bairro"]
PASTA = Path("exemplos")

def estragar_nomes(tabela: pd.DataFrame) -> pd.DataFrame:
    """Simula outra pessoa preenchendo a planilha com outros nomes de coluna"""
    return tabela.rename(columns={
        "data": "Data",
        "loja": "Loja",
        "produto": "Produto",
        "quantidade": "Qtd",
        "preco_unitario": "Preço Unitário",
    })

def estragar_valores(tabela: pd.DataFrame) -> pd.DataFrame:
    """Simula preços digitados como texto, com vírgula, e linhas em branco"""
    tabela = tabela.copy()
    tabela["preco_unitario"] = tabela["preco_unitario"].map(
        lambda preco: f"{preco:.2f}".replace(".", ",")
    )
    linhas_vazias = pd.DataFrame([{}] * 3)
    metade = len(tabela) // 2
    return pd.concat(
        [tabela.iloc[:metade], linhas_vazias, tabela.iloc[metade:]],
        ignore_index=True,
    )

def gerar_mes(ano: int, mes: int, linhas: int) -> pd.DataFrame:
    """Cria uma tabela com vendas aleatórias de um mês"""
    vendas = []
    for _ in range(linhas):
        produto = random.choice(list(PRODUTOS))
        vendas.append({
            "data": pd.Timestamp(ano, mes, random.randint(1, 28)),
            "loja": random.choice(LOJAS),
            "produto": produto,
            "quantidade": random.randint(1, 5),
            "preco_unitario": PRODUTOS[produto],
        })
    return pd.DataFrame(vendas)

if __name__ == "__main__":
    # Semente fixa: as mesmas planilhas a cada execução, o que permite
    # conferir os resultados do consolidador contra valores conhecidos
    random.seed(42)
    PASTA.mkdir(exist_ok=True)
    for mes, nome in [(1, "janeiro"), (2, "fevereiro"), (3, "marco")]:
        tabela = gerar_mes(2026, mes, linhas=30)
        if nome == "fevereiro":
            tabela = estragar_nomes(tabela)
        elif nome == "marco":
            tabela = estragar_valores(tabela)
        tabela.to_excel(PASTA / f"vendas_{nome}.xlsx", index=False)
        print(f"{nome}: {len(tabela)} linhas")