"""Build an Excel dashboard workbook from the retail summary tables.

The summary CSVs in data/ come from my retail-sales-check project
(UCI Online Retail, public data). This script writes them into a
workbook with live Excel formulas and charts, so the numbers on the
Dashboard sheet update if a data sheet changes.
"""
import csv
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).parent
DATA = ROOT / "data"
OUT = ROOT / "output" / "retail_dashboard.xlsx"

TABLES = [
    ("Monthly", "revenue_by_month.csv"),
    ("Products", "top_products.csv"),
    ("Countries", "top_countries.csv"),
]


def read_csv(name):
    with open(DATA / name, newline="", encoding="utf-8") as f:
        rows = list(csv.reader(f))
    header, body = rows[0], rows[1:]
    converted = []
    for row in body:
        out = []
        for value in row:
            try:
                out.append(int(value))
            except ValueError:
                try:
                    out.append(float(value))
                except ValueError:
                    out.append(value)
        converted.append(out)
    return header, converted


def write_sheet(wb, title, header, body):
    ws = wb.create_sheet(title)
    ws.append(header)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for row in body:
        ws.append(row)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for i, name in enumerate(header, start=1):
        width = max(len(str(name)), *(len(str(r[i - 1])) for r in body)) + 2
        ws.column_dimensions[get_column_letter(i)].width = min(width, 42)
    return ws


def build(out_path=OUT):
    wb = Workbook()
    dash = wb.active
    dash.title = "Dashboard"

    sheets = {}
    for title, filename in TABLES:
        header, body = read_csv(filename)
        sheets[title] = (write_sheet(wb, title, header, body), header, body)

    monthly_rows = len(sheets["Monthly"][2]) + 1   # last data row
    product_rows = len(sheets["Products"][2]) + 1
    country_rows = len(sheets["Countries"][2]) + 1

    dash["A1"] = "Retail sales dashboard"
    dash["A1"].font = Font(bold=True, size=16)
    dash["A2"] = "Public UCI Online Retail data, Dec 2010 to Dec 2011. Revenue, not profit."
    labels = [
        ("Total revenue (GBP)", f"=SUM(Monthly!D2:D{monthly_rows})", '#,##0'),
        ("Best month revenue (GBP)", f"=MAX(Monthly!D2:D{monthly_rows})", '#,##0'),
        ("Best month", f"=INDEX(Monthly!A2:A{monthly_rows},MATCH(MAX(Monthly!D2:D{monthly_rows}),Monthly!D2:D{monthly_rows},0))", None),
        ("Top product revenue (GBP)", f"=MAX(Products!D2:D{product_rows})", '#,##0'),
        ("Top product", f"=INDEX(Products!B2:B{product_rows},MATCH(MAX(Products!D2:D{product_rows}),Products!D2:D{product_rows},0))", None),
        ("UK share of revenue", f'=SUMIF(Countries!A2:A{country_rows},"United Kingdom",Countries!C2:C{country_rows})/SUM(Countries!C2:C{country_rows})', '0.0%'),
        ("Countries in file", f"=COUNTA(Countries!A2:A{country_rows})", '0'),
        ("Check: Monthly minus Countries (0 is good)",
         f"=SUM(Monthly!D2:D{monthly_rows})-SUM(Countries!C2:C{country_rows})", '#,##0.00'),
    ]
    row = 4
    for label, formula, fmt in labels:
        dash.cell(row=row, column=1, value=label).font = Font(bold=True)
        cell = dash.cell(row=row, column=2, value=formula)
        if fmt:
            cell.number_format = fmt
        row += 1
    dash.sheet_properties.pageSetUpPr.fitToPage = True
    dash.page_setup.orientation = "landscape"
    dash.page_setup.fitToWidth = 1
    dash.print_title_rows = "1:2"
    dash.column_dimensions["A"].width = 28
    dash.column_dimensions["B"].width = 38
    dash.column_dimensions["A"].width = 42

    month_chart = BarChart()
    month_chart.title = "Revenue by month"
    month_chart.y_axis.title = "GBP"
    month_chart.add_data(Reference(sheets["Monthly"][0], min_col=4, min_row=1, max_row=monthly_rows), titles_from_data=True)
    month_chart.set_categories(Reference(sheets["Monthly"][0], min_col=1, min_row=2, max_row=monthly_rows))
    month_chart.legend = None
    dash.add_chart(month_chart, "A12")

    product_chart = BarChart()
    product_chart.type = "bar"
    product_chart.title = "Top products by revenue"
    product_chart.add_data(Reference(sheets["Products"][0], min_col=4, min_row=1, max_row=product_rows), titles_from_data=True)
    product_chart.set_categories(Reference(sheets["Products"][0], min_col=2, min_row=2, max_row=product_rows))
    product_chart.legend = None
    dash.add_chart(product_chart, "A28")

    notes = wb.create_sheet("Notes")
    for line in [
        ("Source", "Public UCI Online Retail data, Dec 2010 to Dec 2011. Not employer data."),
        ("One row", "Monthly/Products/Countries sheets hold summary rows from retail-sales-check, not raw invoice lines."),
        ("Revenue", "Quantity x unit price on sales lines only. Cancelled lines are left out. No costs in the file, so this is not profit."),
        ("Check", "Dashboard total is SUM of Monthly revenue. It matches the retail project total, GBP 10,642,111 rounded."),
        ("Watch out", "December 2011 is a part month, so do not compare it with full months."),
        ("Use", "Plan stock and staffing before November, the biggest month. Check cancellations separately."),
    ]:
        notes.append(list(line))
    notes.column_dimensions["A"].width = 14
    notes.column_dimensions["B"].width = 95
    for cell in notes["A"]:
        cell.font = Font(bold=True)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path


if __name__ == "__main__":
    print(build())
