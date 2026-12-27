"""Gera a planilha do dashboard a partir do CSV de vendas fictícias.

Uso:
    pip install openpyxl
    python planilha/gerar_planilha.py

Lê dados/vendas_ficticias.csv e grava planilha/dashboard_vendas.xlsx com:
- aba Dashboard: indicadores e recortes por fórmula (SOMA, MÉDIA, SOMASE
  no Excel em português) e gráficos de receita por mês e por categoria;
- aba vendas_ficticias: a base em tabela do Excel, com filtro.

Os indicadores são fórmulas, não valores colados: se a base mudar,
o dashboard acompanha. Todos os dados são fictícios.
"""

import csv
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.table import Table, TableStyleInfo

RAIZ = Path(__file__).resolve().parent.parent
CSV = RAIZ / "dados" / "vendas_ficticias.csv"
SAIDA = RAIZ / "planilha" / "dashboard_vendas.xlsx"

MOEDA = 'R$ #,##0.00'
AZUL = "1F4E79"
AZUL_CLARO = "D9E2F3"
BORDA = Border(*[Side(style="thin", color="B4C6E7")] * 4)

MESES = ["jan/2026", "fev/2026", "mar/2026", "abr/2026",
         "mai/2026", "jun/2026", "jul/2026", "ago/2026"]
CATEGORIAS = ["Informática", "Telefonia", "Móveis"]
REGIOES = ["Sudeste", "Sul", "Nordeste", "Centro-Oeste", "Norte"]
VENDEDORES = ["Vendedor A (fictício)", "Vendedor B (fictício)",
              "Vendedor C (fictício)"]


def numero(texto):
    """Converte '2500,00' (formato do CSV) para float."""
    return float(texto.replace(".", "").replace(",", "."))


def ler_vendas():
    with open(CSV, encoding="utf-8") as arquivo:
        linhas = list(csv.DictReader(arquivo, delimiter=";"))
    vendas = []
    for linha in linhas:
        ano, mes, dia = (int(parte) for parte in linha["data"].split("-"))
        vendas.append([
            date(ano, mes, dia), linha["mes"], linha["vendedor"],
            linha["produto"], linha["categoria"], linha["região"],
            int(linha["quantidade"]), numero(linha["valor_unitario"]),
            numero(linha["valor_total"]),
        ])
    return list(linhas[0].keys()), vendas


def aba_dados(planilha, cabecalho, vendas):
    aba = planilha.create_sheet("vendas_ficticias")
    aba.append(cabecalho)
    for venda in vendas:
        aba.append(venda)
    ultima = len(vendas) + 1
    tabela = Table(displayName="vendas", ref=f"A1:I{ultima}")
    tabela.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium9", showRowStripes=True)
    aba.add_table(tabela)
    aba.freeze_panes = "A2"
    larguras = [12, 11, 24, 20, 15, 14, 12, 16, 14]
    for indice, largura in enumerate(larguras, start=1):
        aba.column_dimensions[chr(64 + indice)].width = largura
    for linha in range(2, ultima + 1):
        aba.cell(row=linha, column=1).number_format = "dd/mm/yyyy"
        for coluna in (8, 9):
            aba.cell(row=linha, column=coluna).number_format = MOEDA
    aba.sheet_properties.pageSetUpPr.fitToPage = True
    aba.page_setup.orientation = "landscape"
    aba.page_setup.fitToWidth = 1
    return ultima


def titulo_secao(aba, celula, texto):
    aba[celula] = texto
    aba[celula].font = Font(bold=True, color="FFFFFF")
    aba[celula].fill = PatternFill("solid", fgColor=AZUL)
    aba[celula].alignment = Alignment(horizontal="left")


def recorte(aba, coluna_rotulo, linha_inicial, titulo, itens,
            coluna_criterio, ultima):
    """Tabela de receita por item, com SOMASE (SUMIF) sobre a base."""
    titulo_secao(aba, f"{coluna_rotulo}{linha_inicial}", titulo)
    aba[f"{chr(ord(coluna_rotulo) + 1)}{linha_inicial}"] = "Receita"
    aba[f"{chr(ord(coluna_rotulo) + 1)}{linha_inicial}"].font = Font(bold=True)
    aba[f"{chr(ord(coluna_rotulo) + 1)}{linha_inicial}"].fill = PatternFill(
        "solid", fgColor=AZUL_CLARO)
    for deslocamento, item in enumerate(itens, start=1):
        linha = linha_inicial + deslocamento
        aba[f"{coluna_rotulo}{linha}"] = item
        celula = aba[f"{chr(ord(coluna_rotulo) + 1)}{linha}"]
        celula.value = (
            f"=SUMIF(vendas_ficticias!${coluna_criterio}$2:"
            f"${coluna_criterio}${ultima},${coluna_rotulo}{linha},"
            f"vendas_ficticias!$I$2:$I${ultima})")
        celula.number_format = MOEDA
        for coluna in (coluna_rotulo, chr(ord(coluna_rotulo) + 1)):
            aba[f"{coluna}{linha}"].border = BORDA
    return linha_inicial + 1, linha_inicial + len(itens)


def grafico(aba, titulo, tipo, coluna_valor, linha_ini, linha_fim,
            coluna_rotulo, posicao):
    chart = BarChart()
    chart.type = tipo
    chart.title = titulo
    chart.style = 10
    chart.legend = None
    chart.height = 7.5
    chart.width = 14
    dados = Reference(aba, min_col=coluna_valor, min_row=linha_ini - 1,
                      max_row=linha_fim)
    rotulos = Reference(aba, min_col=coluna_rotulo, min_row=linha_ini,
                        max_row=linha_fim)
    chart.add_data(dados, titles_from_data=True)
    chart.set_categories(rotulos)
    eixo = chart.y_axis if tipo == "col" else chart.x_axis
    eixo.number_format = MOEDA
    aba.add_chart(chart, posicao)


def aba_dashboard(planilha, ultima):
    aba = planilha.active
    aba.title = "Dashboard"
    aba.sheet_properties.pageSetUpPr.fitToPage = True
    aba.page_setup.orientation = "landscape"
    aba.page_setup.fitToWidth = 1
    aba.page_setup.fitToHeight = 1
    for coluna, largura in zip("ABCDEFGH",
                               [26, 18, 3, 26, 18, 3, 18, 18]):
        aba.column_dimensions[coluna].width = largura
    aba.merge_cells("A1:H1")
    aba["A1"] = "Dashboard de vendas (dados fictícios)"
    aba["A1"].font = Font(size=16, bold=True, color=AZUL)
    aba.merge_cells("A2:H2")
    aba["A2"] = ("Projeto de estudo — 24 vendas fictícias de jan a ago/2026. "
                 "Indicadores por fórmula sobre a aba vendas_ficticias.")
    aba["A2"].font = Font(italic=True, color="595959")
    titulo_secao(aba, "A4", "Indicador")
    aba["B4"] = "Valor"
    aba["B4"].font = Font(bold=True)
    aba["B4"].fill = PatternFill("solid", fgColor=AZUL_CLARO)
    indicadores = [
        ("Receita total", f"=SUM(vendas_ficticias!I2:I{ultima})", MOEDA),
        ("Número de vendas", f"=COUNTA(vendas_ficticias!A2:A{ultima})", "0"),
        ("Ticket médio", f"=AVERAGE(vendas_ficticias!I2:I{ultima})", MOEDA),
        ("Itens vendidos", f"=SUM(vendas_ficticias!G2:G{ultima})", "0"),
    ]
    for deslocamento, (rotulo, formula, formato) in enumerate(indicadores, 1):
        linha = 4 + deslocamento
        aba[f"A{linha}"] = rotulo
        aba[f"B{linha}"] = formula
        aba[f"B{linha}"].number_format = formato
        aba[f"B{linha}"].font = Font(bold=True, size=12)
        aba[f"A{linha}"].border = BORDA
        aba[f"B{linha}"].border = BORDA
    ini_mes, fim_mes = recorte(aba, "A", 10, "Mês", MESES, "B", ultima)
    ini_cat, fim_cat = recorte(aba, "D", 10, "Categoria", CATEGORIAS,
                               "E", ultima)
    recorte(aba, "A", 20, "Região", REGIOES, "F", ultima)
    recorte(aba, "D", 20, "Vendedor", VENDEDORES, "C", ultima)
    grafico(aba, "Receita por mês", "col", 2, ini_mes, fim_mes, 1, "G4")
    grafico(aba, "Receita por categoria", "bar", 5, ini_cat, fim_cat, 4,
            "G20")
    aba.print_title_rows = "1:2"


def main():
    cabecalho, vendas = ler_vendas()
    planilha = Workbook()
    planilha.properties.creator = "Fabio Henrique Ferreira"
    planilha.properties.title = "Dashboard de vendas (dados fictícios)"
    planilha.properties.description = (
        "Projeto de estudo com dados fictícios. "
        "Gerado por planilha/gerar_planilha.py a partir do CSV.")
    ultima = aba_dados(planilha, cabecalho, vendas)
    aba_dashboard(planilha, ultima)
    planilha.active = planilha["Dashboard"]
    SAIDA.parent.mkdir(parents=True, exist_ok=True)
    planilha.save(SAIDA)
    print(f"Planilha gerada: {SAIDA} ({len(vendas)} vendas)")


if __name__ == "__main__":
    main()
