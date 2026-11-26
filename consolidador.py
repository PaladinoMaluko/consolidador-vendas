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

def adicionar_valor_total(tabela: pd.DataFrame) -> pd.DataFrame:
    """Adiciona o valor total na tabela"""
    tabela = tabela.copy()
    tabela["valor_total"] = tabela["quantidade"] * tabela["preco_unitario"]
    return tabela

def limpar_dados(tabela: pd.DataFrame) -> pd.DataFrame:
    """Remove as linhas totalmente vazias e corrige os tipos das colunas"""
    # Remove todas as linhas totalmente vazias e reinicia o index com o valor correto
    tabela = tabela.dropna(how="all").reset_index(drop=True)
    tabela["preco_unitario"] = tabela["preco_unitario"].map(_texto_para_numero)
    tabela["quantidade"] = tabela["quantidade"].astype(int)
    return tabela

if __name__ == "__main__":
    tabelas = ler_planilhas(Path("exemplos"))
    tabelas_normalizadas = [padronizar_colunas(tabela) for tabela in tabelas]
    juntas = pd.concat(tabelas_normalizadas, ignore_index=True)
    juntas = limpar_dados(juntas)
    juntas = adicionar_valor_total(juntas)
    print(f"Faturamento total:{round(juntas['valor_total'].sum(), 2)}")
    print(juntas.shape)
    print(juntas.dtypes)