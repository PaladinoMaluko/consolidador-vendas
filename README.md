# Consolidador de planilhas de vendas

Junta várias planilhas de vendas numa só, corrige os problemas mais comuns de preenchimento e gera um relatório em Excel com os dados limpos, resumos por mês, loja e produto, e gráficos.

![Aba "Por mês" do relatório, com o gráfico de faturamento](docs/relatorio.png)

## O problema que ele resolve

Quando cada mês, loja ou funcionário preenche a própria planilha, os arquivos raramente vêm iguais: um escreve "Qtd", outro "Quantidade"; um digita o preço como número, outro como texto com vírgula; sobram linhas em branco no meio. Juntar tudo à mão para fechar o mês leva tempo e abre espaço para erros.

O consolidador faz esse trabalho em um comando:

- **Lê todas as planilhas `.xlsx`** de uma pasta.
- **Padroniza os nomes das colunas** (maiúsculas, espaços e variações como `Qtd` e `Preço Unitário`).
- **Remove as linhas totalmente vazias.**
- **Converte preços digitados como texto** no formato brasileiro (`"1.234,56"`) em números.
- **Calcula o valor de cada venda** e ordena tudo por data.
- **Gera um relatório `.xlsx`** com quatro abas, formatado e com gráficos.

## O relatório

| Aba | Conteúdo |
|---|---|
| Dados | todas as vendas, limpas e em ordem de data |
| Por mês | quantidade vendida e faturamento de cada mês, em ordem cronológica, com gráfico |
| Por loja | o mesmo, por loja, do maior para o menor faturamento, com gráfico |
| Por produto | o mesmo, por produto, com gráfico |

Formatação aplicada: títulos legíveis, cabeçalho em destaque e fixo ao rolar, datas no formato `DD/MM/AAAA`, valores em reais (`R$ 1.234,56`) e larguras de coluna ajustadas ao conteúdo. Os valores continuam sendo números de verdade, então dá para fazer contas com eles na planilha.

## Instalação

Desenvolvido e testado com Python 3.12.

```bash
git clone https://github.com/PaladinoMaluko/consolidador-vendas.git
cd consolidador-vendas
```

```bash
python3 -m venv .venv
source .venv/bin/activate
```

```bash
pip install -r requirements.txt
```

## Uso

```bash
python consolidador.py --entrada pasta_com_planilhas --saida saidas/relatorio.xlsx
```

| Opção | Padrão | Descrição |
|---|---|---|
| `--entrada` | (obrigatória) | Pasta com as planilhas `.xlsx` |
| `--saida` | `saidas/relatorio.xlsx` | Arquivo do relatório (precisa terminar em `.xlsx`) |

No final, o programa mostra o faturamento total e onde o relatório foi salvo. Se algo estiver errado, mostra uma mensagem explicando o problema e termina com o código de saída `1`:

```
Erro: Nenhuma planilha .xlsx encontrada em: pasta_com_planilhas
Erro: O relatório precisa ter a extensão .xlsx; recebido: relatorio.csv
Erro: Preço inválido nas planilhas: 'abc'
```

### Formato esperado das planilhas

Cada planilha deve ter as colunas abaixo, em qualquer ordem. Variações de maiúsculas e espaços são aceitas, assim como `Qtd` para quantidade e `Preço Unitário` para o preço.

| Coluna | Exemplo |
|---|---|
| data | 15/01/2026 |
| loja | Centro |
| produto | Caderno |
| quantidade | 3 |
| preco_unitario | 15,90 |

## Testando com dados de exemplo

O script `gerar_exemplos.py` cria três planilhas fictícias (janeiro a março de 2026) na pasta `exemplos/`, cada uma com um tipo de defeito:

| Planilha | Defeito |
|---|---|
| janeiro | nenhum (referência) |
| fevereiro | nomes de coluna diferentes (`Data`, `Qtd`, `Preço Unitário`...) |
| março | preços como texto com vírgula e linhas em branco no meio |

```bash
python gerar_exemplos.py
python consolidador.py --entrada exemplos
```

Os dados são gerados com uma semente fixa, então o resultado é sempre o mesmo e serve para conferência: 90 vendas e faturamento total de **R$ 6.308,00** (janeiro: R$ 2.520,40; fevereiro: R$ 1.871,50; março: R$ 1.916,10). O faturamento de janeiro calculado direto da planilha original é igual ao do relatório, o que confirma que nenhuma venda se perde ou muda no caminho.

## Como funciona

```
planilhas → leitura → nomes padronizados → junção → limpeza → valor e mês → resumos → relatório formatado
```

Algumas decisões do projeto:

- **Padronizar antes de juntar.** Os nomes das colunas são corrigidos em cada planilha antes da junção; senão, `Data` e `data` virariam duas colunas diferentes.
- **Remover só linhas totalmente vazias** (`dropna(how="all")`). Linhas com alguma informação faltando não são descartadas em silêncio.
- **Nunca inventar valores.** Um preço que não pode ser lido como número gera um erro com o valor problemático, em vez de virar zero.
- **Nomes do código separados dos títulos.** O código usa nomes simples (`preco_unitario`), e o relatório mostra títulos legíveis (`Preço unitário`).
- **Mês como texto `AAAA-MM`.** Nesse formato, a ordem alfabética coincide com a cronológica.
- **Gráficos ligados às células.** Os gráficos apontam para as células da planilha; se um valor for corrigido, o gráfico se atualiza.

## Estrutura do projeto

```
consolidador-vendas/
├── consolidador.py      # leitura, limpeza, resumos, relatório e linha de comando
├── gerar_exemplos.py    # gera as planilhas de exemplo com defeitos
└── requirements.txt
```

## Limitações e melhorias futuras

- **Mensagens de erro sem localização.** Um preço inválido é informado pelo valor, mas não pelo arquivo e pela linha. Melhoria: guardar o nome do arquivo de origem de cada linha e incluí-lo na mensagem.
- **Separador decimal assumido.** Preços em texto são lidos no formato brasileiro (vírgula decimal). Um texto como `"15.90"` seria lido como 1590.
- **Colunas fixas.** Planilhas com nomes de coluna fora das variações previstas, ou sem alguma das colunas, não são tratadas com uma mensagem amigável. Melhoria: verificar as colunas de cada arquivo e informar o que falta.
- **Linhas parcialmente preenchidas.** Uma venda sem quantidade, por exemplo, interrompe o processamento. Melhoria: listar essas linhas num relatório de inconsistências em vez de parar.
- **Só a primeira aba e só `.xlsx`.** Cada arquivo é lido pela primeira aba; arquivos `.xls` e `.csv` não são considerados.
- **Largura das colunas de valores** é calculada pelo número guardado, não pelo texto formatado (`R$ 1.234.567,89`); valores muito grandes podem precisar de ajuste manual.

## Licença

Distribuído sob a licença MIT. Veja o arquivo `LICENSE`.
