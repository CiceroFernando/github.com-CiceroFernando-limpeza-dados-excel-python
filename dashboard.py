import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference

# 1. BASE DE DADOS SANITIZADA (ESTRUTURA PURA SEM ARQUIVOS EXTERNOS)
columns = [
    "sale_id", "SaleDate", "SaleDateSanitized", "customer_name", "porsche_model", "PorscheModelSanitized", 
    "model_year", "ModelYearSanitized", "sales_price", "SalesPriceSanitized", "vehicle_mileage", 
    "VehicleMileageSanitized", "payment_method", "PayMethodSanitized", "city", "CitySanitized", 
    "state", "StateSanitized", "salesperson", "delivery_status", "DeliveryStatusSanitized"
]

raw_data = [
    [1, "2024-02-30", "2024-03-01", "Michael Adams", "911 Turbo", "911 Turbo", 2022, 2022, "$79,500.00", 79500.00, "9,800 miles", 9800, "credit card", "Credit Card", "boston", "Boston", "ma", "MA", "Amanda Scott", "delivered", "Delivered"],
    [2, "03/14/2024", "2024-03-14", "Sophia Miller", "911 Turbo S", "911 Turbo S", 2024, 2024, "235000 USD", 235000.00, "1,200 mi", 1200, "Wire", "Bank Transfer", "seattle", "Seattle", "Washington", "WA", "Kevin Green", "delivered!!!", "Delivered"],
    [3, "2024-04-18", "2024-04-18", "Daniel Jones", "Cayenne Coupe", "Cayenne Coupe", 2023, 2023, "USD 112,750", 112750.00, "miles: 6,400", 6400, "Financing", "Financing", "austin", "Austin", "tx", "TX", "Brian Hall", "In transit", "In Transit"],
    [4, "###########", "2024-04-22", "Olivia Brown", "Macan", "Macan", 2021, 2021, "68,900.00", 68900.00, "28000", 28000, "cash", "Cash", "denver", "Denver", "colorado", "CO", "Rachel Turner", "CANCELLED", "Cancelled"],
    [5, "2024-05-02", "2024-05-02", "William Smith", "Taycan 4S", "Taycan 4S", 2024, 2024, "$103,200", 103200.00, "0", 0, "bank-transfer", "Bank Transfer", "los angeles", "Los Angeles", "ca", "CA", "Thomas King", "delivered!!!", "Delivered"],
    [12, "2024.07.11", "2024-07-11", "Noah Davis", "Cayenne", "Cayenne", "2020-2021", 2020, "USD 96,300", 96300.00, "41,000 mi", 41000, "lease", "Lease", "new york", "New York", "New York", "NY", "Mark Evans", "pending approval", "Pending Approval"],
    [14, "08/19/24", "2024-08-19", "Liam Rodriguez", "718 Boxster", "718 Boxster", "two thousand twenty two", 2022, "73500", 73500.00, "22,300 miles", 22300, "debit card", "Debit Card", "chicago", "Chicago", "IL", "IL", "George Bell", "shipped", "Shipped"],
    [15, "###########", "2024-09-02", "Mia Hernandez", "Macan GTS", "Macan GTS", 2024, 2024, "95,000 dollars", 95000.00, "3,500 mi", 3500, "Financing", "Financing", "phoenix", "Phoenix", "arizona", "AZ", "Helen Brooks", "IN TRANSIT", "In Transit"],
    [16, "September 17, 2024", "2024-09-17", "James Lopez", "Taycan Turbo", "Taycan Turbo", 2024, 2024, "$153,200.50", 153200.50, "750 miles", 750, "ACH payment", "Bank Transfer", "dallas", "Dallas", "tx", "TX", "Samuel Price", "delivered", "Delivered"],
    [17, "2024-10-40", "INVALID", "Charlotte Young", "911 GT3", "911 GT3", 2023, 2023, "241,000", 241000.00, "19,250", 19250, "WireTransfer", "Bank Transfer", "las vegas", "Las Vegas", "nv", "NV", "Peter Ford", "pending", "Pending"],
    [47, "2026-12-40", "INVALID", "Nora Simmons", "911 GT3 RS", "911 GT3 RS", 2024, 2024, "$286,500", 286500.00, "700 miles", 700, "WireTransfer", "Bank Transfer", "arlington", "Arlington", "tx", "TX", "Peter Lane", "pending", "Pending"]
]

df = pd.DataFrame(raw_data, columns=columns)

# 2. INICIALIZAÇÃO DO WORKBOOK EXCEL
wb = openpyxl.Workbook()

# Definição de Estilos Visuais (Paleta Executiva Grafite/Slate)
font_family = "Segoe UI"
header_fill = PatternFill(start_color="2A3439", end_color="2A3439", fill_type="solid")
zebra_fill = PatternFill(start_color="F5F7F8", end_color="F5F7F8", fill_type="solid")
kpi_fill = PatternFill(start_color="EAEEF0", end_color="EAEEF0", fill_type="solid")

font_title = Font(name=font_family, size=18, bold=True, color="2A3439")
font_section = Font(name=font_family, size=13, bold=True, color="2A3439")
font_header = Font(name=font_family, size=11, bold=True, color="FFFFFF")
font_body = Font(name=font_family, size=11, color="333333")
font_bold = Font(name=font_family, size=11, bold=True, color="333333")

thin_border = Border(
    left=Side(style="thin", color="D3D3D3"),
    right=Side(style="thin", color="D3D3D3"),
    top=Side(style="thin", color="D3D3D3"),
    bottom=Side(style="thin", color="D3D3D3")
)
double_bottom = Border(bottom=Side(style="double", color="2A3439"))

# 3. ABA 1: CONSTRUÇÃO DO DASHBOARD VISUAL
ws_dash = wb.active
ws_dash.title = "Dashboard"
ws_dash.views.sheetView[0].showGridLines = True

# Cabeçalho do Dashboard
ws_dash["B2"] = "PORSCHE PERFORMANCE DASHBOARD"
ws_dash["B2"].font = font_title
ws_dash["B3"] = "Visão Geral de Vendas e KPIs da Operação"
ws_dash["B3"].font = Font(name=font_family, size=11, italic=True, color="555555")

# Configuração dos Blocos de KPIs (Fórmulas puras do Excel em formato string estável)
kpis = [
    {"col_start": 2, "col_end": 4, "lbl": "FATURAMENTO TOTAL", "formula": "=SUM(Dados!J:J)", "fmt": "$#,##0.00"},
    {"col_start": 5, "col_end": 6, "lbl": "TOTAL DE VENDAS", "formula": "=COUNTA(Dados!A:A)-1", "fmt": "#,##0"},
    {"col_start": 7, "col_end": 8, "lbl": "TICKET MÉDIO", "formula": "=B6/E6", "fmt": "$#,##0.00"}
]

for kpi in kpis:
    cs, ce = kpi["col_start"], kpi["col_end"]
    ws_dash.merge_cells(start_row=5, start_column=cs, end_row=5, end_column=ce)
    ws_dash.merge_cells(start_row=6, start_column=cs, end_row=6, end_column=ce)
    
    lbl_cell = ws_dash.cell(row=5, column=cs, value=kpi["lbl"])
    lbl_cell.font = Font(name=font_family, size=9, color="555555")
    lbl_cell.alignment = Alignment(horizontal="center", vertical="center")
    lbl_cell.fill = kpi_fill
    
    val_cell = ws_dash.cell(row=6, column=cs, value=kpi["formula"])
    val_cell.font = Font(name=font_family, size=18, bold=True, color="2A3439")
    val_cell.alignment = Alignment(horizontal="center", vertical="center")
    val_cell.fill = kpi_fill
    val_cell.number_format = kpi["fmt"]
    
    for r in range(5, 7):
        for c in range(cs, ce + 1):
            ws_dash.cell(row=r, column=c).border = thin_border

# Tabela Resumo de Modelos para Alimentar o Gráfico
ws_dash["B9"] = "Métricas por Modelo de Veículo"
ws_dash["B9"].font = font_section

headers = ["Modelo", "Qtd Vendas", "Faturamento"]
for idx, text in enumerate(headers, 2):
    cell = ws_dash.cell(row=11, column=idx, value=text)
    cell.font = font_header
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="left" if idx == 2 else "right", vertical="center")

models_unique = sorted(list(df["PorscheModelSanitized"].unique()))
row_idx = 12

for model in models_unique:
    m_cell = ws_dash.cell(row=row_idx, column=2, value=model)
    m_cell.font = font_body
    m_cell.border = thin_border
    
    q_cell = ws_dash.cell(row=row_idx, column=3, value=f'=COUNTIF(Dados!F:F, "{model}")')
    q_cell.font = font_body
    q_cell.alignment = Alignment(horizontal="right")
    q_cell.number_format = "#,##0"
    q_cell.border = thin_border
    
    v_cell = ws_dash.cell(row=row_idx, column=4, value=f'=SUMIF(Dados!F:F, "{model}", Dados!J:J)')
    v_cell.font = font_body
    v_cell.alignment = Alignment(horizontal="right")
    v_cell.number_format = "$#,##0.00"
    v_cell.border = thin_border
    
    fill = zebra_fill if row_idx %
