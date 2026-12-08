from datetime import date
from pathlib import Path

from openpyxl import Workbook

from mospi_validator.excel_parser import parse_excel_workbook


def test_parse_statement2_monthly_wpr(tmp_path: Path) -> None:
    xlsx = tmp_path / "statement2.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["Statement 2: Worker Population Ratio (in per cent) in CWS"])
    ws.append(["Month", "Sector", "Age Group", "Male", "Female", "Person"])
    ws.append([date(2025, 4, 1), "Rural", "15-29 years", 55.3, 21.2, 38.0])
    ws.append(["May-25", "Rural + Urban", "all ages", 54.2, 24.0, 39.0])
    wb.save(xlsx)

    sheets = parse_excel_workbook(xlsx)
    assert len(sheets) == 1
    sheet = sheets[0]
    assert sheet.indicator_code == 2
    assert sheet.frequency_code == 3
    assert len(sheet.records) == 6

    first_three = sheet.records[:3]
    assert all(r.year == "2025" and r.month == "April" for r in first_three)
    assert [r.gender for r in first_three] == ["male", "female", "person"]
    assert [r.value for r in first_three] == [55.3, 21.2, 38.0]
    assert sheet.records[3].year == "2025"
    assert sheet.records[3].month == "May"
    assert sheet.records[3].sector == "Rural + Urban"
