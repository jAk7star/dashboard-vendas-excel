import random
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.chart import BarChart, LineChart, DoughnutChart, Reference

random.seed(42)

# Paleta de cores corporativa
NAVY = "1B365D"
TEAL = "008080"
SLATE = "4A607A"
LIGHT_BG = "F4F6F9"
WHITE = "FFFFFF"
BORDER_GRAY = "D9E1EC"
TEXT_DARK = "1E293B"
TEXT_MUTED = "64748B"

MESES_PT = [
    "Jan", "Fev", "Mar", "Abr", "Mai", "Jun",
    "Jul", "Ago", "Set", "Out", "Nov", "Dez"
]

REGIOES = {
    "Sudeste": ["SP", "RJ", "MG", "ES"],
    "Sul": ["PR", "SC", "RS"],
    "Nordeste": ["BA", "PE", "CE"],
    "Centro-Oeste": ["DF", "GO", "MT"],
    "Norte": ["PA", "AM"],
}

PRODUTOS = {
    "Eletrônicos": [
        ("Notebook Pro 15", 4200.0, 0.72),
        ("Monitor Ultrawide 29\"", 1650.0, 0.68),
        ("Smartphone X12", 3100.0, 0.74),
        ("Fone Bluetooth ANC", 480.0, 0.58),
    ],
    "Móveis": [
        ("Cadeira Ergonômica", 1250.0, 0.62),
        ("Mesa Standing Desk", 1890.0, 0.65),
        ("Estante Modular", 760.0, 0.60),
    ],
    "Periféricos": [
        ("Teclado Mecânico RGB", 390.0, 0.55),
        ("Mouse Sem Fio Pro", 240.0, 0.52),
        ("Webcam Full HD", 320.0, 0.56),
        ("Hub USB-C 7 em 1", 210.0, 0.50),
    ],
    "Software & Serviços": [
        ("Licença Suite Office Anual", 450.0, 0.25),
        ("Plano Cloud Backup 1TB", 280.0, 0.22),
        ("Suporte Técnico Corporativo", 950.0, 0.35),
    ],
}

VENDEDORES = [
    "Ana Silva",
    "Bruno Costa",
    "Carla Mendes",
    "Diego Rocha",
    "Fernanda Lima",
    "Gabriel Souza",
]

CANAIS = ["E-commerce", "Vendas Diretas", "Marketplace", "Parceiros"]


def gerar_dados(qtd=150):
    dados = []
    inicio = date(2025, 1, 1)
    for i in range(1, qtd + 1):
        dias = random.randint(0, 364)
        dt = inicio + timedelta(days=dias)
        mes_nome = MESES_PT[dt.month - 1]
        regiao = random.choices(
            list(REGIOES.keys()), weights=[42, 22, 18, 11, 7], k=1
        )[0]
        estado = random.choice(REGIOES[regiao])
        categoria = random.choices(
            list(PRODUTOS.keys()), weights=[35, 20, 28, 17], k=1
        )[0]
        produto, preco, fator_custo = random.choice(PRODUTOS[categoria])
        quantidade = random.randint(1, 8)
        custo_total = round(preco * quantidade * fator_custo, 2)
        vendedor = random.choice(VENDEDORES)
        canal = random.choice(CANAIS)
        dados.append({
            "id": f"PED-{i:04d}",
            "data": dt,
            "mes": mes_nome,
            "regiao": regiao,
            "estado": estado,
            "categoria": categoria,
            "produto": produto,
            "vendedor": vendedor,
            "quantidade": quantidade,
            "preco": preco,
            "custo_total": custo_total,
            "canal": canal,
        })
    dados.sort(key=lambda x: x["data"])
    return dados


def criar_workbook():
    wb = openpyxl.Workbook()

    # Renomear aba inicial para Dashboard
    ws_dash = wb.active
    ws_dash.title = "Dashboard"
    ws_resumo = wb.create_sheet("Resumo_Analitico")
    ws_dados = wb.create_sheet("Dados_Vendas")

    dados = gerar_dados(150)
    n_linhas = len(dados) + 1  # +1 cabeçalho

    # =========================================================================
    # 1. ABA Dados_Vendas
    # =========================================================================
    headers = [
        "ID_Pedido", "Data", "Mês", "Região", "Estado", "Categoria",
        "Produto", "Vendedor", "Quantidade", "Preço_Unitário",
        "Faturamento_Total", "Custo_Total", "Lucro", "Margem_%", "Canal_Venda"
    ]
    ws_dados.append(headers)

    header_fill = PatternFill("solid", fgColor=NAVY)
    header_font = Font(name="Calibri", size=11, bold=True, color=WHITE)
    for col_idx in range(1, len(headers) + 1):
        cell = ws_dados.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for idx, item in enumerate(dados, start=2):
        ws_dados.append([
            item["id"],
            item["data"],
            item["mes"],
            item["regiao"],
            item["estado"],
            item["categoria"],
            item["produto"],
            item["vendedor"],
            item["quantidade"],
            item["preco"],
            f"=I{idx}*J{idx}",
            item["custo_total"],
            f"=K{idx}-L{idx}",
            f"=M{idx}/K{idx}",
            item["canal"],
        ])
        ws_dados.cell(row=idx, column=2).number_format = "dd/mm/yyyy"
        ws_dados.cell(row=idx, column=10).number_format = 'R$ #,##0.00'
        ws_dados.cell(row=idx, column=11).number_format = 'R$ #,##0.00'
        ws_dados.cell(row=idx, column=12).number_format = 'R$ #,##0.00'
        ws_dados.cell(row=idx, column=13).number_format = 'R$ #,##0.00'
        ws_dados.cell(row=idx, column=14).number_format = '0.0%'

    # Formatar como Tabela do Excel
    tab = Table(displayName="TabelaVendas", ref=f"A1:O{n_linhas}")
    style = TableStyleInfo(
        name="TableStyleMedium2", showFirstColumn=False,
        showLastColumn=False, showRowStripes=True, showColumnStripes=False
    )
    tab.tableStyleInfo = style
    ws_dados.add_table(tab)

    larguras_dados = [12, 12, 8, 14, 8, 20, 26, 16, 12, 15, 18, 15, 15, 11, 16]
    for i, w in enumerate(larguras_dados, start=1):
        ws_dados.column_dimensions[get_column_letter(i)].width = w

    # =========================================================================
    # 2. ABA Resumo_Analitico (Fórmulas dinâmicas)
    # =========================================================================
    ws_resumo["A1"] = "RESUMO ANALÍTICO DE VENDAS (2025)"
    ws_resumo["A1"].font = Font(name="Calibri", size=14, bold=True, color=NAVY)

    # Tabela 1: Evolução Mensal (A3:D15)
    ws_resumo["A3"] = "Mês"
    ws_resumo["B3"] = "Faturamento"
    ws_resumo["C3"] = "Lucro"
    ws_resumo["D3"] = "Pedidos"
    for c in range(1, 5):
        cell = ws_resumo.cell(row=3, column=c)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for idx, mes in enumerate(MESES_PT, start=4):
        ws_resumo[f"A{idx}"] = mes
        ws_resumo[f"B{idx}"] = f'=SUMIFS(Dados_Vendas!$K$2:$K${n_linhas}, Dados_Vendas!$C$2:$C${n_linhas}, A{idx})'
        ws_resumo[f"C{idx}"] = f'=SUMIFS(Dados_Vendas!$M$2:$M${n_linhas}, Dados_Vendas!$C$2:$C${n_linhas}, A{idx})'
        ws_resumo[f"D{idx}"] = f'=COUNTIF(Dados_Vendas!$C$2:$C${n_linhas}, A{idx})'
        ws_resumo[f"B{idx}"].number_format = 'R$ #,##0.00'
        ws_resumo[f"C{idx}"].number_format = 'R$ #,##0.00'
        ws_resumo[f"D{idx}"].number_format = '#,##0'

    # Tabela 2: Por Categoria (F3:I7)
    ws_resumo["F3"] = "Categoria"
    ws_resumo["G3"] = "Faturamento"
    ws_resumo["H3"] = "Lucro"
    ws_resumo["I3"] = "Margem %"
    for c in range(6, 10):
        cell = ws_resumo.cell(row=3, column=c)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for idx, cat in enumerate(PRODUTOS.keys(), start=4):
        ws_resumo[f"F{idx}"] = cat
        ws_resumo[f"G{idx}"] = f'=SUMIFS(Dados_Vendas!$K$2:$K${n_linhas}, Dados_Vendas!$F$2:$F${n_linhas}, F{idx})'
        ws_resumo[f"H{idx}"] = f'=SUMIFS(Dados_Vendas!$M$2:$M${n_linhas}, Dados_Vendas!$F$2:$F${n_linhas}, F{idx})'
        ws_resumo[f"I{idx}"] = f'=IF(G{idx}>0, H{idx}/G{idx}, 0)'
        ws_resumo[f"G{idx}"].number_format = 'R$ #,##0.00'
        ws_resumo[f"H{idx}"].number_format = 'R$ #,##0.00'
        ws_resumo[f"I{idx}"].number_format = '0.0%'

    # Tabela 3: Por Região (F10:H15)
    ws_resumo["F10"] = "Região"
    ws_resumo["G10"] = "Faturamento"
    ws_resumo["H10"] = "Participação %"
    for c in range(6, 9):
        cell = ws_resumo.cell(row=10, column=c)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for idx, reg in enumerate(REGIOES.keys(), start=11):
        ws_resumo[f"F{idx}"] = reg
        ws_resumo[f"G{idx}"] = f'=SUMIFS(Dados_Vendas!$K$2:$K${n_linhas}, Dados_Vendas!$D$2:$D${n_linhas}, F{idx})'
        ws_resumo[f"H{idx}"] = f'=G{idx}/SUM($G$11:$G$15)'
        ws_resumo[f"G{idx}"].number_format = 'R$ #,##0.00'
        ws_resumo[f"H{idx}"].number_format = '0.0%'

    # Tabela 4: Por Vendedor (K3:N9)
    ws_resumo["K3"] = "Vendedor"
    ws_resumo["L3"] = "Faturamento"
    ws_resumo["M3"] = "Pedidos"
    ws_resumo["N3"] = "Ticket Médio"
    for c in range(11, 15):
        cell = ws_resumo.cell(row=3, column=c)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for idx, vend in enumerate(VENDEDORES, start=4):
        ws_resumo[f"K{idx}"] = vend
        ws_resumo[f"L{idx}"] = f'=SUMIFS(Dados_Vendas!$K$2:$K${n_linhas}, Dados_Vendas!$H$2:$H${n_linhas}, K{idx})'
        ws_resumo[f"M{idx}"] = f'=COUNTIF(Dados_Vendas!$H$2:$H${n_linhas}, K{idx})'
        ws_resumo[f"N{idx}"] = f'=IF(M{idx}>0, L{idx}/M{idx}, 0)'
        ws_resumo[f"L{idx}"].number_format = 'R$ #,##0.00'
        ws_resumo[f"M{idx}"].number_format = '#,##0'
        ws_resumo[f"N{idx}"].number_format = 'R$ #,##0.00'

    for col in range(1, 15):
        ws_resumo.column_dimensions[get_column_letter(col)].width = 16
    ws_resumo.column_dimensions["F"].width = 22
    ws_resumo.column_dimensions["K"].width = 18

    # =========================================================================
    # 3. ABA Dashboard (Visual Executivo)
    # =========================================================================
    ws_dash.views.sheetView[0].showGridLines = False

    # Fundo claro nas células do dashboard
    bg_fill = PatternFill("solid", fgColor=LIGHT_BG)
    for r in range(1, 42):
        for c in range(1, 18):
            ws_dash.cell(row=r, column=c).fill = bg_fill

    # Banner de Título
    ws_dash.merge_cells("B2:P3")
    titulo = ws_dash["B2"]
    titulo.value = "DASHBOARD DE DESEMPENHO DE VENDAS — 2025"
    titulo.font = Font(name="Calibri", size=18, bold=True, color=WHITE)
    titulo.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for r in (2, 3):
        for c in range(2, 17):
            ws_dash.cell(row=r, column=c).fill = PatternFill("solid", fgColor=NAVY)

    # Cards de KPI (Linha 5 a 7)
    thin_border = Border(
        left=Side(style="thin", color=BORDER_GRAY),
        right=Side(style="thin", color=BORDER_GRAY),
        top=Side(style="thin", color=BORDER_GRAY),
        bottom=Side(style="thin", color=BORDER_GRAY),
    )

    kpis = [
        ("B", "D", "FATURAMENTO TOTAL", f"=SUM(Dados_Vendas!K2:K{n_linhas})", 'R$ #,##0.00'),
        ("E", "G", "LUCRO TOTAL", f"=SUM(Dados_Vendas!M2:M{n_linhas})", 'R$ #,##0.00'),
        ("H", "J", "TOTAL DE PEDIDOS", f"=COUNTA(Dados_Vendas!A2:A{n_linhas})", '#,##0'),
        ("K", "M", "TICKET MÉDIO", f"=AVERAGE(Dados_Vendas!K2:K{n_linhas})", 'R$ #,##0.00'),
        ("N", "P", "MARGEM MÉDIA", f"=SUM(Dados_Vendas!M2:M{n_linhas})/SUM(Dados_Vendas!K2:K{n_linhas})", '0.0%'),
    ]

    white_fill = PatternFill("solid", fgColor=WHITE)
    for col_start, col_end, label, formula, num_fmt in kpis:
        ws_dash.merge_cells(f"{col_start}5:{col_end}5")
        ws_dash.merge_cells(f"{col_start}6:{col_end}7")

        c_label = ws_dash[f"{col_start}5"]
        c_label.value = label
        c_label.font = Font(name="Calibri", size=9, bold=True, color=TEXT_MUTED)
        c_label.alignment = Alignment(horizontal="center", vertical="bottom")

        c_val = ws_dash[f"{col_start}6"]
        c_val.value = formula
        c_val.font = Font(name="Calibri", size=16, bold=True, color=NAVY)
        c_val.alignment = Alignment(horizontal="center", vertical="center")
        c_val.number_format = num_fmt

        c1 = openpyxl.utils.column_index_from_string(col_start)
        c2 = openpyxl.utils.column_index_from_string(col_end)
        for r in range(5, 8):
            for c in range(c1, c2 + 1):
                cell = ws_dash.cell(row=r, column=c)
                cell.fill = white_fill
                cell.border = thin_border

    # Gráfico 1: Evolução Mensal de Faturamento e Lucro (Linha)
    chart_mensal = LineChart()
    chart_mensal.title = "Evolução Mensal: Faturamento vs Lucro (R$)"
    chart_mensal.style = 10
    chart_mensal.y_axis.title = "Valor (R$)"
    chart_mensal.x_axis.title = "Mês"
    data_ref = Reference(ws_resumo, min_col=2, min_row=3, max_col=3, max_row=15)
    cats_ref = Reference(ws_resumo, min_col=1, min_row=4, max_row=15)
    chart_mensal.add_data(data_ref, titles_from_data=True)
    chart_mensal.set_categories(cats_ref)
    chart_mensal.width = 18
    chart_mensal.height = 10
    ws_dash.add_chart(chart_mensal, "B9")

    # Gráfico 2: Faturamento por Categoria (Barras)
    chart_cat = BarChart()
    chart_cat.type = "col"
    chart_cat.title = "Faturamento por Categoria (R$)"
    chart_cat.style = 10
    chart_cat.legend = None
    data_cat = Reference(ws_resumo, min_col=7, min_row=3, max_row=7)
    cats_cat = Reference(ws_resumo, min_col=6, min_row=4, max_row=7)
    chart_cat.add_data(data_cat, titles_from_data=True)
    chart_cat.set_categories(cats_cat)
    chart_cat.width = 16
    chart_cat.height = 10
    ws_dash.add_chart(chart_cat, "J9")

    # Gráfico 3: Participação por Região (Rosca)
    chart_reg = DoughnutChart()
    chart_reg.title = "Participação de Vendas por Região"
    chart_reg.style = 10
    data_reg = Reference(ws_resumo, min_col=7, min_row=10, max_row=15)
    cats_reg = Reference(ws_resumo, min_col=6, min_row=11, max_row=15)
    chart_reg.add_data(data_reg, titles_from_data=True)
    chart_reg.set_categories(cats_reg)
    chart_reg.width = 18
    chart_reg.height = 10
    ws_dash.add_chart(chart_reg, "B25")

    # Gráfico 4: Desempenho por Vendedor (Barras Horizontais)
    chart_vend = BarChart()
    chart_vend.type = "bar"
    chart_vend.title = "Faturamento por Vendedor (R$)"
    chart_vend.style = 10
    chart_vend.legend = None
    data_vend = Reference(ws_resumo, min_col=12, min_row=3, max_row=9)
    cats_vend = Reference(ws_resumo, min_col=11, min_row=4, max_row=9)
    chart_vend.add_data(data_vend, titles_from_data=True)
    chart_vend.set_categories(cats_vend)
    chart_vend.width = 16
    chart_vend.height = 10
    ws_dash.add_chart(chart_vend, "J25")

    # Ajustar larguras de coluna do Dashboard
    for c in range(1, 18):
        ws_dash.column_dimensions[get_column_letter(c)].width = 11

    output_path = "/home/antigravity/dashboard-vendas-excel/dashboard_vendas.xlsx"
    wb.save(output_path)
    print(f"Arquivo gerado com sucesso: {output_path}")


if __name__ == "__main__":
    criar_workbook()
