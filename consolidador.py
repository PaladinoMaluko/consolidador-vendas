"""Junta várias planilhas de vendas numa tabela só"""
from pathlib import Path

import pandas as pd

# nomes que a limpeza automática não resolve
NOMES_PADROES = {
    "qtd":"quantidade",
    "preço_unitário":"preco_unitario"
}

def ler_planilhas(pasta: Path) -> list[pd.DataFrame]:
    """Lê todas as planilhas .xlsx de uma pasta, em ordem alfabética

    Levanta FileNotFoundError se a pasta não tiver nenhuma planilha
    """
    # Torna a ordem mais previsível
    arquivos = sorted(pasta.glob("*.xlsx"))
    # A pasta está vazia?
    if not arquivos:
        raise FileNotFoundError(f"Nenhuma planilha .xlsx encontrada em: {pasta}")
    return [pd.read_excel(arquivo) for arquivo in arquivos]

def padronizar_colunas(tabela: pd.DataFrame) -> pd.DataFrame:
    """Normaliza as colunas, alterando nomes e padronizando-os"""
    tabela = tabela.copy()
    tabela.columns = tabela.columns.str.strip().str.lower().str.replace(" ", "_")

    tabela = tabela.rename(columns=NOMES_PADROES)
    return tabela

def _texto_para_numero(valor: str | float) -> float:
    """Converte '1.234,56' (formato brasileiro) em 1234.56; números passam direto

    Assume que os textos usam vírgula como separador decimal: um texto
    como '15.90' seria lido como 1590
    """
    if isinstance(valor, str):
        valor = valor.strip().replace(".", "").replace(",", ".")
    return float(valor) 

def resumir_por(tabela: pd.DataFrame, coluna: str) -> pd.DataFrame:
    """Soma a quantidade e o faturamento para cada valor de uma coluna.

    O resultado vem ordenado do maior para o menor faturamento.
    """
    return (
        tabela.groupby(coluna, as_index=False)[["quantidade", "valor_total"]]
        .sum()
        .sort_values("valor_total", ascending=False)
    )

def adicionar_valor_total(tabela: pd.DataFrame) -> pd.DataFrame:
    """Adiciona o valor total na tabela"""
    tabela = tabela.copy()
    tabela["valor_total"] = tabela["quantidade"] * tabela["preco_unitario"]
    return tabela

def adicionar_mes(tabela: pd.DataFrame) -> pd.DataFrame:
    """Adiciona a coluna mes na tabela"""
    tabela = tabela.copy()
    tabela["mes"] = tabela["data"].dt.strftime("%Y-%m")
    return tabela


def limpar_dados(tabela: pd.DataFrame) -> pd.DataFrame:
    """Remove as linhas totalmente vazias e corrige os tipos das colunas
    
    A função também reordena a tabela por data
    """
    # Remove todas as linhas totalmente vazias
    tabela = tabela.dropna(how="all")
    # Reordena por data e reinicia o index com o valor correto
    tabela = tabela.sort_values(by="data").reset_index(drop=True)  
    tabela["preco_unitario"] = tabela["preco_unitario"].map(_texto_para_numero)
    tabela["quantidade"] = tabela["quantidade"].astype(int) 
    return tabela

def salvar_relatorio(caminho: Path, abas: dict[str, pd.DataFrame]) -> None:
    """Grava cada tabela numa aba da mesma planilha, na ordem do dicionário"""
    caminho.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(caminho) as escritor:
        for nome, tabela in abas.items():
            tabela.to_excel(escritor, sheet_name=nome, index=False)


if __name__ == "__main__":
    tabelas = ler_planilhas(Path("exemplos"))
    tabelas_normalizadas = [padronizar_colunas(tabela) for tabela in tabelas]
    juntas = pd.concat(tabelas_normalizadas, ignore_index=True)
    juntas = limpar_dados(juntas)
    juntas = adicionar_valor_total(juntas)
    juntas = adicionar_mes(juntas)
    print(f"Faturamento total:{round(juntas['valor_total'].sum(), 2)}")
    salvar_relatorio(Path("saidas/relatorio.xlsx"), {
        "Dados": juntas,
        "Por mês": resumir_por(juntas, "mes").sort_values(by="mes"), 
        "Por loja": resumir_por(juntas, "loja"),
        "Por produto": resumir_por(juntas, "produto"),
    })
    print("Relatório salvo em saidas/relatorio.xlsx")
    