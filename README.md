# Dashboard de vendas no Excel

[![verificar](https://github.com/fabinvendas/dashboard-excel-vendas/actions/workflows/verificar.yml/badge.svg)](https://github.com/fabinvendas/dashboard-excel-vendas/actions/workflows/verificar.yml)

Projeto de estudo de dashboard de vendas para praticar Excel (e, se quiser, Power BI). A base é pequena de propósito: 24 vendas fictícias de janeiro a agosto de 2026, para dar para conferir cada número na mão.

> Todos os dados são fictícios — vendedores, produtos e valores inventados só para estudo.

A planilha pronta está em [planilha/dashboard_vendas.xlsx](planilha/dashboard_vendas.xlsx): aba `Dashboard` com os indicadores e recortes por fórmula e gráficos de receita por mês e por categoria, e aba `vendas_ficticias` com a base em tabela do Excel. O roteiro abaixo mostra como ela foi montada e os resultados esperados, para conferir ou refazer do zero. Se a base mudar, dá para gerar a planilha de novo com `pip install openpyxl` e `python planilha/gerar_planilha.py`.

## A base

`dados/vendas_ficticias.csv` está no formato que o Excel em português abre sem bagunçar: colunas separadas por `;` e valores com vírgula decimal (`2500,00`).

| Coluna | O que é |
| --- | --- |
| `data` | Data da venda |
| `mes` | Mês em texto (`jan/2026`, `fev/2026`...), para agrupar sem o Excel converter para data |
| `vendedor` | Vendedor fictício A, B ou C |
| `produto` / `categoria` | Produto e categoria fictícios |
| `região` | Região fictícia da venda |
| `quantidade` | Itens vendidos |
| `valor_unitario` / `valor_total` | Preço do item e total da venda (`quantidade × valor_unitario`) |

## Montando no Excel

1. Baixe o CSV e abra no Excel, ou importe por **Dados > De Texto/CSV** escolhendo o delimitador `;`.
2. Confira se `quantidade`, `valor_unitario` e `valor_total` entraram como número (alinhados à direita). Se entrarem como texto, as fórmulas abaixo retornam zero.
3. Selecione o intervalo `A1:I25` e crie uma tabela com **Inserir > Tabela**.
4. Numa aba nova chamada `Dashboard`, monte os indicadores com as fórmulas da próxima seção.
5. Para os gráficos, crie uma tabela dinâmica (**Inserir > Tabela Dinâmica**) com `mes` nas linhas e a soma de `valor_total` nos valores, e insira um gráfico de colunas a partir dela. Repita trocando `mes` por `categoria` num gráfico de barras.
6. Se quiser filtrar o painel, adicione segmentações de dados por `região` e `vendedor` na tabela dinâmica.

## Fórmulas dos indicadores

As fórmulas abaixo consideram os dados nas linhas 2 a 25 da aba da base. Se você colar os indicadores na aba `Dashboard`, coloque o nome da aba da base antes de cada intervalo (por exemplo, `=SOMA(vendas_ficticias!I2:I25)`, ajustando para o nome que a sua aba tiver):

| Indicador | Fórmula | Resultado esperado |
| --- | --- | --- |
| Receita total | `=SOMA(I2:I25)` | R$ 96.350,00 |
| Número de vendas | `=CONT.VALORES(A2:A25)` | 24 |
| Ticket médio | `=MÉDIA(I2:I25)` | R$ 4.014,58 |
| Itens vendidos | `=SOMA(G2:G25)` | 131 |

Receita por mês, com `SOMASE` na coluna `mes` (B):

```excel
=SOMASE($B$2:$B$25;"jan/2026";$I$2:$I$25)
```

| Mês | Receita |
| --- | --- |
| jan/2026 | R$ 8.200,00 |
| fev/2026 | R$ 5.400,00 |
| mar/2026 | R$ 12.300,00 |
| abr/2026 | R$ 12.450,00 |
| mai/2026 | R$ 12.300,00 |
| jun/2026 | R$ 10.400,00 |
| jul/2026 | R$ 16.900,00 |
| ago/2026 | R$ 18.400,00 |

A mesma ideia serve para os outros recortes, trocando a coluna do critério: `categoria` é a coluna E, `região` é a F e `vendedor` é a C. Por exemplo, a receita de Informática:

```excel
=SOMASE($E$2:$E$25;"Informática";$I$2:$I$25)
```

## O que os números mostram

- **Categoria:** Informática lidera com R$ 48.200,00, seguida de Telefonia (R$ 32.400,00) e Móveis (R$ 15.750,00).
- **Região:** o Sudeste concentra R$ 48.600,00, um pouco mais da metade da receita.
- **Mês:** agosto é o melhor mês (R$ 18.400,00) e fevereiro o pior (R$ 5.400,00) — mas são só 3 vendas por mês, então é mais um exercício de leitura do que uma tendência de verdade.
- **Vendedor:** o Vendedor A soma R$ 46.600,00 em 8 vendas; o B, R$ 29.400,00; o C, R$ 20.350,00.

## Se preferir Power BI

Importe o CSV em **Obter dados > Texto/CSV**, confira no Power Query se o delimitador é `;` e se os valores entraram como número decimal, e crie as medidas:

```dax
Receita Total = SUM(vendas_ficticias[valor_total])
Pedidos = COUNTROWS(vendas_ficticias)
Ticket Médio = DIVIDE([Receita Total], [Pedidos])
```

Os resultados têm que bater com os da tabela de indicadores acima.

## Conferência automática

A cada push, uma verificação confere se o CSV continua com 24 linhas, se `valor_total` é `quantidade × valor_unitario` em todas elas e se o total fecha em R$ 96.350,00. Assim os números deste README não ficam desatualizados sem ninguém perceber.

## Autor

Fabio Henrique Ferreira — Mauá/SP

- GitHub: https://github.com/fabinvendas
- LinkedIn: https://www.linkedin.com/in/fabioferreira01
