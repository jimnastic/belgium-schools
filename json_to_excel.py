#!/usr/bin/env python3
"""Regenerate Belgium_International_Schools.xlsx from schools.json.
Run from the Schools folder: python json_to_excel.py
"""
import json
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
DATA = HERE / "schools.json"
OUT  = HERE / "Belgium_International_Schools.xlsx"

HEADERS = [
    "School Name", "Address", "City", "Curriculum",
    "Total Students", "Est. Year 10 Students", "Year 10 Annual Fees (€)",
    "Graduation Results", "Subjects Offered (Year 10)",
    "Extracurricular Activities", "Notes / Comments",
    "Distance to Cochlear Mechelen (km)", "Peak Hour Drive Time (min)"
]

COL_WIDTHS = [32, 40, 22, 32, 14, 18, 22, 50, 50, 50, 40, 28, 24]

def thin_border():
    s = Side(style='thin', color='D3D1C7')
    return Border(left=s, right=s, top=s, bottom=s)

def header_fill():
    return PatternFill("solid", fgColor="0C447C")

def alt_fill():
    return PatternFill("solid", fgColor="E6F1FB")

schools = json.loads(DATA.read_text())

wb = Workbook()
ws = wb.active
ws.title = "Schools"
ws.freeze_panes = "A2"

# Header row
for col, (hdr, width) in enumerate(zip(HEADERS, COL_WIDTHS), start=1):
    cell = ws.cell(row=1, column=col, value=hdr)
    cell.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    cell.fill = header_fill()
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = thin_border()
    ws.column_dimensions[get_column_letter(col)].width = width

ws.row_dimensions[1].height = 30

# Data rows
for row_idx, s in enumerate(schools, start=2):
    fill = alt_fill() if row_idx % 2 == 0 else PatternFill()
    values = [
        s["name"], s["address"], s["city"], s["curriculum"],
        s["students"], s["yr10students"], s["fees"],
        s["results"], s["subjects"], s["extra"], s["notes"],
        s["distKm"], s["peakMin"]
    ]
    for col, val in enumerate(values, start=1):
        cell = ws.cell(row=row_idx, column=col, value=val)
        cell.font = Font(name="Arial", size=10)
        cell.alignment = Alignment(vertical="top", wrap_text=True)
        cell.border = thin_border()
        if fill.fill_type:
            cell.fill = fill

    # Hyperlink: school name
    name_cell = ws.cell(row=row_idx, column=1)
    name_cell.hyperlink = s["siteUrl"]
    name_cell.font = Font(name="Arial", size=10, color="185FA5", underline="single")

    # Hyperlink: address
    addr_cell = ws.cell(row=row_idx, column=2)
    addr_cell.hyperlink = s["addressUrl"]
    addr_cell.font = Font(name="Arial", size=10, color="185FA5", underline="single")

    # Fee formatting
    fee_cell = ws.cell(row=row_idx, column=7)
    fee_cell.number_format = '€#,##0'

    ws.row_dimensions[row_idx].height = 60

wb.save(OUT)
print(f"Saved: {OUT}")

# Update the embedded fallback in schools_explorer.html
html_path = HERE / "schools_explorer.html"
if html_path.exists():
    import re
    html = html_path.read_text()
    embedded_json = json.dumps(schools, separators=(',', ':'))
    replacement = f'const SCHOOLS_EMBEDDED = {embedded_json};'
    html = re.sub(
        r'const SCHOOLS_EMBEDDED = \[.*?\];',
        lambda m: replacement,
        html,
        flags=re.DOTALL
    )
    html_path.write_text(html)
    print(f"Updated embedded fallback in: {html_path.name}")
