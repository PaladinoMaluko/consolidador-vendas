"""Junta várias planilhas de vendas numa tabela só"""
from pathlib import Path
from datetime import datetime
import argparse
import sys

import pandas as pd

from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.chart import BarChart, Reference

# nomes que a limpeza automática não resolve
NOMES_PADROES = {
    "qtd":"quantidade",
    "preço_unitário":"preco_unitario"
}

# Títulos que o leitor do relatório vê
TITULOS = {
    "data": "Data",
    "loja": "Loja",
    "produto": "Produto",
    "quantidade": "Quantidade",
    "preco_unitario": "Preço unitário",
    "valor_total": "Valor total",
    "mes": "Mês",
}

FORMATO_MOEDA = '"R$" #,##0.00'

# Formato de exibição de cada coluna
FORMATOS = {
    "Data": "DD/MM/YYYY",
    "Preço unitário": FORMATO_MOEDA,
    "Valor total": FORMATO_MOEDA,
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

def _texto_exibido(valor: object) -> str:
    """Texto "real" que será exibido"""
    if isinstance(valor, datetime):
        texto = valor.strftime('%Y-%m-%d')   
    else:
        texto = str(valor)
    return texto

def _texto_para_numero(valor: str | float) -> float:
    """Converte '1.234,56' (formato brasileiro) em 1234.56; números passam direto

    Assume que os textos usam vírgula como separador decimal: um texto
    como '15.90' seria lido como 1590
    
    Levanta ValueError se o valor não puder ser lido como número.
    """
    original = valor
    if isinstance(valor, str):
        valor = valor.strip().replace(".", "").replace(",", ".")
    try:
        return float(valor)
    except ValueError as erro:
        raise ValueError(f"Preço inválido nas planilhas: {original!r}") from erro

def _formatar_aba(planilha: Worksheet) -> None:
    """Destaca o cabeçalho, aplica os formatos de data e moeda e ajusta as larguras"""
    # O cabeçalho continua visível quando rolar a tabela para baixo
    planilha.freeze_panes = "A2"
    
    for coluna in planilha.iter_cols():
        cabecalho = coluna[0]
        cabecalho.font = Font(bold=True, color="FFFFFF")
        cabecalho.fill = PatternFill(fill_type="solid", start_color="305496")

        formato = FORMATOS.get(cabecalho.value)
        if formato:
            for celula in coluna[1:]:
                celula.number_format = formato


        largura = max(len(_texto_exibido(celula.value)) for celula in coluna)
        letra = get_column_letter(cabecalho.column)
        planilha.column_dimensions[letra].width = largura + 2

def _adicionar_grafico(planilha: Worksheet, coluna_valores: int, titulo: str) -> None:
    """Cria um gráfico de barras ao lado da tabela.

    As categorias (o eixo X) vêm da primeira coluna, e os valores, da coluna indicada.
    """
    ultima_linha = planilha.max_row

    grafico = BarChart()
    grafico.title = titulo
    grafico.y_axis.title = "Faturamento"
    grafico.y_axis.number_format = FORMATO_MOEDA
    grafico.legend = None
    # Nas versões recentes do openpyxl, alguns programas escondem os eixos
    # se isso não for dito explicitamente
    grafico.x_axis.delete = False
    grafico.y_axis.delete = False

    valores = Reference(planilha, min_col=coluna_valores, min_row=1, max_row=ultima_linha)
    categorias = Reference(planilha, min_col=1, min_row=2, max_row=ultima_linha)
    grafico.add_data(valores, titles_from_data=True)
    grafico.set_categories(categorias)

    planilha.add_chart(grafico, "E2")

def _procurar_coluna(planilha: Worksheet, nome: str) -> int:
    """Procura pelo nome e devolve o indice da coluna"""
    for i, nome_coluna in enumerate(planilha[1], start=1):
        if nome_coluna.value == nome:
            return i
    raise ValueError(f"Coluna {nome!r} não encontrada")

def salvar_relatorio(caminho: Path, abas: dict[str, pd.DataFrame], 
                     com_grafico: tuple[str, ...]=()) -> None:
    """Grava cada tabela numa aba formatada da mesma planilha, na ordem do dicionário
    
    O argumento 'com_grafico' permite passar o nome das abas que apresentarão gráfico
    """
    caminho.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(caminho, engine="openpyxl") as escritor:
        for nome, tabela in abas.items():
            tabela.rename(columns=TITULOS).to_excel(escritor, sheet_name=nome, index=False)
            planilha = escritor.sheets[nome]
            _formatar_aba(planilha)

            if nome in com_grafico:
                coluna = _procurar_coluna(planilha, TITULOS["valor_total"])
                _adicionar_grafico(planilha, coluna, f"Faturamento {nome.lower()}")

def gerar_relatorio(entrada: Path, saida: Path,) -> float:
    """Consolida as planilhas da pasta de entrada e grava o relatório.

    Devolve o faturamento total.
    """
    if saida.suffix.lower() != ".xlsx":
        raise ValueError(
            f"O relatório precisa ter a extensão .xlsx; recebido: {saida.name}"
        )

    tabelas = ler_planilhas(entrada)
    tabelas_normalizadas = [padronizar_colunas(tabela) for tabela in tabelas]
    juntas = pd.concat(tabelas_normalizadas, ignore_index=True)
    juntas = limpar_dados(juntas)
    juntas = adicionar_valor_total(juntas)
    juntas = adicionar_mes(juntas)

    salvar_relatorio(saida, {
        "Dados": juntas,
        "Por mês": resumir_por(juntas, "mes").sort_values(by="mes"), 
        "Por loja": resumir_por(juntas, "loja"),
        "Por produto": resumir_por(juntas, "produto"),
    }, com_grafico=("Por mês", "Por produto", "Por loja"))
    return round(juntas['valor_total'].sum(), 2)

def criar_parser() -> argparse.ArgumentParser:
    """Define os argumentos aceitos pelo comando"""
    parser = argparse.ArgumentParser(
        prog="consolidador",
        description="Consolida as planilhas passadas pela entrada e gera um relatório"
    )
    parser.add_argument("--entrada", required=True, type=Path, 
                        help="caminho da(s) planilha(s)")
    parser.add_argument("--saida", default="./saidas/relatorio.xlsx", type=Path, 
                        help="caminho final de onde ficará o relatório")
    return parser

def main() -> int:
    """Roda o comando e devolve o codigo de saida (0 = sucesso)"""
    args = criar_parser().parse_args()
    try:
        faturamento = gerar_relatorio(args.entrada, args.saida)
        print(f"Faturamento total: R${faturamento:.2f}")
        print(f"Relatório salvo em: {args.saida}")

    except (FileNotFoundError, ValueError) as erro:
        print(f"Erro: {erro}", file=sys.stderr)
        return 1
    
    return 0

if __name__ == "__main__":
    sys.exit(main())