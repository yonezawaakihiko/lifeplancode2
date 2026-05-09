import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "売上データ"

# ヘッダー
headers = ["月", "売上 (万円)", "費用 (万円)", "利益 (万円)"]
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True)

for col, h in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col, value=h)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center")

# データ
data = [
    ("1月", 120, 80),
    ("2月", 135, 85),
    ("3月", 150, 90),
    ("4月", 142, 88),
    ("5月", 160, 95),
    ("6月", 175, 100),
]

for row, (month, sales, cost) in enumerate(data, 2):
    ws.cell(row=row, column=1, value=month)
    ws.cell(row=row, column=2, value=sales)
    ws.cell(row=row, column=3, value=cost)
    profit_cell = ws.cell(row=row, column=4)
    profit_cell.value = f"=B{row}-C{row}"

# 列幅調整
ws.column_dimensions["A"].width = 8
ws.column_dimensions["B"].width = 14
ws.column_dimensions["C"].width = 14
ws.column_dimensions["D"].width = 14

# 罫線
thin = Side(style="thin")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
for row in ws.iter_rows(min_row=1, max_row=7, min_col=1, max_col=4):
    for cell in row:
        cell.border = border

# 棒グラフ追加
chart = BarChart()
chart.title = "月別売上・費用・利益"
chart.style = 10
chart.y_axis.title = "万円"
chart.x_axis.title = "月"

data_ref = Reference(ws, min_col=2, max_col=4, min_row=1, max_row=7)
cats = Reference(ws, min_col=1, min_row=2, max_row=7)
chart.add_data(data_ref, titles_from_data=True)
chart.set_categories(cats)
chart.shape = 4
ws.add_chart(chart, "F2")

wb.save("test_excel.xlsx")
print("test_excel.xlsx を出力しました。")
