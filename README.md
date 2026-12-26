# dashboard-excel-vendas

Projeto **de estudo** de dashboard de vendas para praticar **Excel** e **Power BI**.

> Aviso: todos os dados deste repositório são **fictícios**, inventados apenas para estudo. Não representam vendas, clientes ou empresas reais.

## Conteúdo

| Arquivo | Descrição |
|---|---|
| `dados/vendas_ficticias.csv` | Base fictícia de vendas (data, vendedor fictício, produto, categoria, região, quantidade, valor). |

## Como montar o dashboard no Excel

1. Abra o Excel e importe o CSV: **Dados > De Texto/CSV** e selecione `dados/vendas_ficticias.csv`.
2. Converta o intervalo em tabela: **Inserir > Tabela**.
3. Crie uma tabela dinâmica: **Inserir > Tabela Dinâmica**.
   - Linhas: `mes` ou `categoria`
   - Valores: soma de `valor_total` e soma de `quantidade`
4. Insira gráficos a partir da tabela dinâmica: **Inserir > Gráfico Dinâmico** (colunas para vendas por mês, barras para vendas por categoria).
5. Adicione segmentações de dados (slicers) por `regiao` e `vendedor` para filtrar o painel.
6. Monte os KPIs no topo: receita total, ticket médio (`valor_total / pedidos`) e quantidade vendida.

## Como montar no Power BI

1. **Obter dados > Texto/CSV** e selecione o arquivo CSV.
2. No Power Query, confira os tipos: `data` como Data, `quantidade` como Número inteiro, `valor_total` como Número decimal.
3. Crie medidas DAX de estudo, por exemplo:
   - `Receita Total = SUM(vendas_ficticias[valor_total])`
   - `Pedidos = COUNTROWS(vendas_ficticias)`
   - `Ticket Médio = DIVIDE([Receita Total], [Pedidos])`
4. Monte visuais: cartão (Receita Total), gráfico de colunas por mês, gráfico de barras por categoria e mapa/filtro por região.
5. Adicione segmentações por `regiao` e `categoria`.

## Perguntas que o dashboard responde (estudo)

- Qual categoria mais vendeu em valor?
- Qual região teve maior receita?
- Como as vendas evoluíram mês a mês?
- Qual vendedor fictício teve maior ticket médio?

## Objetivo de estudo

Praticar importação e tratamento de dados, tabelas dinâmicas, gráficos, KPIs e medidas DAX com uma base segura e fictícia.
