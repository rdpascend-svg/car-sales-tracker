import subprocess, sys

# Install openpyxl if needed
try:
    import openpyxl
except ImportError:
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl"])
    import openpyxl

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os

wb = Workbook()
ws = wb.active
ws.title = "Sales Log"

header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
header_fill = PatternFill("solid", start_color="1F4E79")
center = Alignment(horizontal="center", vertical="center")
thin = Side(style="thin", color="CCCCCC")
bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

headers = ["Date", "Customer Name", "Year", "Make", "Model", "Sale Price ($)", "Cost ($)", "Profit ($)"]
col_widths = [12, 22, 8, 14, 18, 16, 14, 14]

for i, (h, w) in enumerate(zip(headers, col_widths), 1):
    cell = ws.cell(row=1, column=i, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = center
    cell.border = bdr
    ws.column_dimensions[get_column_letter(i)].width = w

ws.row_dimensions[1].height = 22

# Data rows with profit formula
for r in range(2, 202):
    ws.cell(row=r, column=8).value = f'=IF(AND(F{r}<>"",G{r}<>""),F{r}-G{r},"")'
    for c in range(1, 9):
        ws.cell(row=r, column=c).border = bdr
    for c in [6, 7, 8]:
        ws.cell(row=r, column=c).number_format = "$#,##0"

# Totals row
total_row = 202
ws.cell(total_row, 1).value = "WEEK TOTAL"
ws.cell(total_row, 1).font = Font(bold=True, name="Arial")
for c, col in [(6, "F"), (7, "G"), (8, "H")]:
    cell = ws.cell(total_row, c)
    cell.value = f"=SUM({col}2:{col}201)"
    cell.number_format = "$#,##0"
    cell.font = Font(bold=True, name="Arial")
    cell.fill = PatternFill("solid", start_color="D6E4F0")

out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Car_Sales_Tracker.xlsx")
wb.save(out)
print(f"Created: {out}")
