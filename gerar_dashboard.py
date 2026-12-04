import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.chart import BarChart, DoughnutChart, PieChart, Reference

# Paleta Xbox
XBOX_GREEN = "107C10"
XBOX_LIGHT = "9BC848"
DARK_BG = "1E293B"
LIGHT_BG = "F4F6F9"
WHITE = "FFFFFF"
BORDER_GRAY = "D9E1EC"
TEXT_MUTED = "64748B"


def criar_dashboard_xbox():
    # Carregar dados da planilha de referência
    ref_wb = openpyxl.load_workbook("/home/antigravity/exemplo_referencia.xlsx", data_only=True)
    ref_bases = ref_wb["B̳ases"]

    wb = openpyxl.Workbook()
    ws_dash = wb.active
    ws_dash.title = "Dashboard"
    ws_calc = wb.create_sheet("Cálculos")
    ws_bases = wb.create_sheet("Bases")
    ws_assets = wb.create_sheet("Assets")

    # =========================================================================
    # 1. ABA Assets (Paleta de Cores)
    # =========================================================================
    ws_assets["A1"] = "PALETA DE CORES — XBOX GAME PASS"
    ws_assets["A1"].font = Font(name="Calibri", size=14, bold=True, color=XBOX_GREEN)

    cores = [
        ("Xbox Dark Green", "#107C10", XBOX_GREEN, "Cor principal / Cabeçalhos"),
        ("Xbox Light Green", "#9BC848", XBOX_LIGHT, "Destaques e gráficos"),
        ("Dark Slate", "#1E293B", DARK_BG, "Textos principais"),
        ("Light Gray", "#F4F6F9", LIGHT_BG, "Fundo do Dashboard"),
        ("White", "#FFFFFF", WHITE, "Cartões de KPI"),
    ]
    ws_assets.append([])
    ws_assets.append(["Nome", "Código Hex", "Amostra", "Uso"])
    for c in range(1, 5):
        cell = ws_assets.cell(row=3, column=c)
        cell.fill = PatternFill("solid", fgColor=XBOX_GREEN)
        cell.font = Font(name="Calibri", size=11, bold=True, color=WHITE)

    for idx, (nome, hex_code, fg, uso) in enumerate(cores, start=4):
        ws_assets[f"A{idx}"] = nome
        ws_assets[f"B{idx}"] = hex_code
        ws_assets[f"C{idx}"].fill = PatternFill("solid", fgColor=fg)
        ws_assets[f"D{idx}"] = uso

    for col, w in zip(["A", "B", "C", "D"], [20, 14, 14, 30]):
        ws_assets.column_dimensions[col].width = w

    # =========================================================================
    # 2. ABA Bases (Dados importados da referência)
    # =========================================================================
    rows_data = []
    for r_idx, row in enumerate(ref_bases.iter_rows(values_only=True), start=1):
        if any(v is not None for v in row):
            rows_data.append(list(row[:12]))

    headers = rows_data[0]
    ws_bases.append(headers)
    header_fill = PatternFill("solid", fgColor=XBOX_GREEN)
    header_font = Font(name="Calibri", size=11, bold=True, color=WHITE)
    for col_idx in range(1, len(headers) + 1):
        cell = ws_bases.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row in rows_data[1:]:
        ws_bases.append(row)

    n_linhas = len(rows_data)
    for r in range(2, n_linhas + 1):
        ws_bases.cell(row=r, column=4).number_format = "dd/mm/yyyy"
        ws_bases.cell(row=r, column=6).number_format = "$#,##0.00"

    tab = Table(displayName="TabelaAssinaturas", ref=f"A1:{get_column_letter(len(headers))}{n_linhas}")
    tab.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium7", showFirstColumn=False,
        showLastColumn=False, showRowStripes=True, showColumnStripes=False
    )
    ws_bases.add_table(tab)

    for c in range(1, len(headers) + 1):
        ws_bases.column_dimensions[get_column_letter(c)].width = 18

    # =========================================================================
    # 3. ABA Cálculos (Perguntas de negócio com fórmulas)
    # =========================================================================
    ws_calc["A1"] = "ANÁLISES E PERGUNTAS DE NEGÓCIO"
    ws_calc["A1"].font = Font(name="Calibri", size=14, bold=True, color=XBOX_GREEN)

    # Tabela 1: Receita e Assinantes por Plano (A3:D6)
    ws_calc["A3"] = "Plano"
    ws_calc["B3"] = "Assinantes"
    ws_calc["C3"] = "Receita (USD)"
    ws_calc["D3"] = "Participação %"
    for c in range(1, 5):
        cell = ws_calc.cell(row=3, column=c)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    planos = ["Ultimate", "Standard", "Core"]
    for idx, plano in enumerate(planos, start=4):
        ws_calc[f"A{idx}"] = plano
        ws_calc[f"B{idx}"] = f'=COUNTIF(Bases!$C$2:$C${n_linhas}, A{idx})'
        ws_calc[f"C{idx}"] = f'=SUMIFS(Bases!$F$2:$F${n_linhas}, Bases!$C$2:$C${n_linhas}, A{idx})'
        ws_calc[f"D{idx}"] = f'=C{idx}/SUM($C$4:$C$6)'
        ws_calc[f"B{idx}"].number_format = "#,##0"
        ws_calc[f"C{idx}"].number_format = "$#,##0.00"
        ws_calc[f"D{idx}"].number_format = "0.0%"

    # Tabela 2: Por Tipo de Assinatura (F3:H6)
    ws_calc["F3"] = "Tipo de Assinatura"
    ws_calc["G3"] = "Assinantes"
    ws_calc["H3"] = "Receita (USD)"
    for c in range(6, 9):
        cell = ws_calc.cell(row=3, column=c)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    tipos = ["Monthly", "Quarterly", "Annual"]
    for idx, tipo in enumerate(tipos, start=4):
        ws_calc[f"F{idx}"] = tipo
        ws_calc[f"G{idx}"] = f'=COUNTIF(Bases!$G$2:$G${n_linhas}, F{idx})'
        ws_calc[f"H{idx}"] = f'=SUMIFS(Bases!$F$2:$F${n_linhas}, Bases!$G$2:$G${n_linhas}, F{idx})'
        ws_calc[f"G{idx}"].number_format = "#,##0"
        ws_calc[f"H{idx}"].number_format = "$#,##0.00"

    # Tabela 3: Renovação Automática (A9:C11)
    ws_calc["A9"] = "Auto Renewal"
    ws_calc["B9"] = "Assinantes"
    ws_calc["C9"] = "Participação %"
    for c in range(1, 4):
        cell = ws_calc.cell(row=9, column=c)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for idx, status in enumerate(["Yes", "No"], start=10):
        ws_calc[f"A{idx}"] = status
        ws_calc[f"B{idx}"] = f'=COUNTIF(Bases!$E$2:$E${n_linhas}, A{idx})'
        ws_calc[f"C{idx}"] = f'=B{idx}/SUM($B$10:$B$11)'
        ws_calc[f"B{idx}"].number_format = "#,##0"
        ws_calc[f"C{idx}"].number_format = "0.0%"

    # Tabela 4: Add-on EA Play (F9:G11)
    ws_calc["F9"] = "EA Play Season Pass"
    ws_calc["G9"] = "Assinantes"
    for c in range(6, 8):
        cell = ws_calc.cell(row=9, column=c)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for idx, status in enumerate(["Yes", "No"], start=10):
        ws_calc[f"F{idx}"] = status
        ws_calc[f"G{idx}"] = f'=COUNTIF(Bases!$H$2:$H${n_linhas}, F{idx})'
        ws_calc[f"G{idx}"].number_format = "#,##0"

    for c in range(1, 10):
        ws_calc.column_dimensions[get_column_letter(c)].width = 20

    # =========================================================================
    # 4. ABA Dashboard (Visual Executivo)
    # =========================================================================
    ws_dash.views.sheetView[0].showGridLines = False

    bg_fill = PatternFill("solid", fgColor=LIGHT_BG)
    for r in range(1, 42):
        for c in range(1, 18):
            ws_dash.cell(row=r, column=c).fill = bg_fill

    ws_dash.merge_cells("B2:P3")
    titulo = ws_dash["B2"]
    titulo.value = "XBOX GAME PASS — SUBSCRIPTIONS SALES DASHBOARD"
    titulo.font = Font(name="Calibri", size=18, bold=True, color=WHITE)
    titulo.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for r in (2, 3):
        for c in range(2, 17):
            ws_dash.cell(row=r, column=c).fill = PatternFill("solid", fgColor=XBOX_GREEN)

    thin_border = Border(
        left=Side(style="thin", color=BORDER_GRAY),
        right=Side(style="thin", color=BORDER_GRAY),
        top=Side(style="thin", color=BORDER_GRAY),
        bottom=Side(style="thin", color=BORDER_GRAY),
    )

    kpis = [
        ("B", "D", "TOTAL ASSINANTES", f"=COUNTA(Bases!A2:A{n_linhas})", "#,##0"),
        ("E", "G", "RECEITA DE ASSINATURAS", f"=SUM(Bases!F2:F{n_linhas})", "$#,##0.00"),
        ("H", "J", "TICKET MÉDIO", f"=AVERAGE(Bases!F2:F{n_linhas})", "$#,##0.00"),
        ("K", "M", "TAXA AUTO-RENEWAL", f'=COUNTIF(Bases!E2:E{n_linhas},"Yes")/COUNTA(Bases!E2:E{n_linhas})', "0.0%"),
        ("N", "P", "ADESÃO EA PLAY", f'=COUNTIF(Bases!H2:H{n_linhas},"Yes")/COUNTA(Bases!H2:H{n_linhas})', "0.0%"),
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
        c_val.font = Font(name="Calibri", size=16, bold=True, color=XBOX_GREEN)
        c_val.alignment = Alignment(horizontal="center", vertical="center")
        c_val.number_format = num_fmt

        c1 = openpyxl.utils.column_index_from_string(col_start)
        c2 = openpyxl.utils.column_index_from_string(col_end)
        for r in range(5, 8):
            for c in range(c1, c2 + 1):
                cell = ws_dash.cell(row=r, column=c)
                cell.fill = white_fill
                cell.border = thin_border

    # Gráfico 1: Receita por Plano (Colunas)
    chart1 = BarChart()
    chart1.type = "col"
    chart1.title = "Receita por Plano (USD)"
    chart1.style = 10
    chart1.legend = None
    chart1.add_data(Reference(ws_calc, min_col=3, min_row=3, max_row=6), titles_from_data=True)
    chart1.set_categories(Reference(ws_calc, min_col=1, min_row=4, max_row=6))
    chart1.width = 17
    chart1.height = 10
    ws_dash.add_chart(chart1, "B9")

    # Gráfico 2: Assinantes por Tipo de Assinatura (Barras)
    chart2 = BarChart()
    chart2.type = "bar"
    chart2.title = "Assinantes por Tipo de Assinatura"
    chart2.style = 10
    chart2.legend = None
    chart2.add_data(Reference(ws_calc, min_col=7, min_row=3, max_row=6), titles_from_data=True)
    chart2.set_categories(Reference(ws_calc, min_col=6, min_row=4, max_row=6))
    chart2.width = 17
    chart2.height = 10
    ws_dash.add_chart(chart2, "J9")

    # Gráfico 3: Renovação Automática (Rosca)
    chart3 = DoughnutChart()
    chart3.title = "Renovação Automática (Auto Renewal)"
    chart3.style = 10
    chart3.add_data(Reference(ws_calc, min_col=2, min_row=9, max_row=11), titles_from_data=True)
    chart3.set_categories(Reference(ws_calc, min_col=1, min_row=10, max_row=11))
    chart3.width = 17
    chart3.height = 10
    ws_dash.add_chart(chart3, "B25")

    # Gráfico 4: Adesão EA Play Season Pass (Pizza)
    chart4 = PieChart()
    chart4.title = "Adesão ao EA Play Season Pass"
    chart4.style = 10
    chart4.add_data(Reference(ws_calc, min_col=7, min_row=9, max_row=11), titles_from_data=True)
    chart4.set_categories(Reference(ws_calc, min_col=6, min_row=10, max_row=11))
    chart4.width = 17
    chart4.height = 10
    ws_dash.add_chart(chart4, "J25")

    for c in range(1, 18):
        ws_dash.column_dimensions[get_column_letter(c)].width = 11

    output_path = "/home/antigravity/dashboard-vendas-excel/dashboard_vendas.xlsx"
    wb.save(output_path)
    print(f"Dashboard Xbox Game Pass gerado com sucesso: {output_path}")


if __name__ == "__main__":
    criar_dashboard_xbox()
