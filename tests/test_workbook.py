import csv
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))
from build_workbook import DATA, build

from openpyxl import load_workbook


def test_workbook_sheets_and_formulas(tmp_path):
    path = build(tmp_path / "dash.xlsx")
    wb = load_workbook(path)
    assert wb.sheetnames == ["Dashboard", "Monthly", "Products", "Countries", "Notes"]
    dash = wb["Dashboard"]
    assert dash["B4"].value.startswith("=SUM(Monthly!")
    assert "INDEX" in dash["B6"].value and "MATCH" in dash["B6"].value
    assert "SUMIF" in dash["B9"].value
    assert len(dash._charts) == 2


def test_monthly_total_matches_csv(tmp_path):
    path = build(tmp_path / "dash.xlsx")
    wb = load_workbook(path, data_only=False)
    sheet_total = sum(r[3] for r in wb["Monthly"].iter_rows(min_row=2, values_only=True))
    with open(DATA / "revenue_by_month.csv", newline="") as f:
        csv_total = sum(float(r["revenue"]) for r in csv.DictReader(f))
    assert abs(sheet_total - csv_total) < 0.01
    assert round(csv_total) == 10642111


def test_notes_sheet_states_source_and_limit(tmp_path):
    wb = load_workbook(build(tmp_path / "dash.xlsx"))
    text = " ".join(str(c.value) for row in wb["Notes"].iter_rows() for c in row)
    assert "UCI" in text and "not profit" in text and "part month" in text

def test_check_cell_compares_monthly_and_countries(tmp_path):
    wb = load_workbook(build(tmp_path / "d.xlsx"))
    vals = [str(c.value) for row in wb["Dashboard"].iter_rows() for c in row]
    assert any("Monthly!" in v and "Countries!" in v for v in vals)
