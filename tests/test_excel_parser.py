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


def test_parse_nested_merged_headers_and_cws(tmp_path: Path) -> None:
    xlsx = tmp_path / "nested_state_wpr.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "StateWPR"
    ws.append(["Statement 5: WPR (in per cent) in CWS for 2023-24"])
    ws.append(["State/UT", "Age Group", "Rural", None, None, "Urban", None, None])
    ws.append([None, None, "Male", "Female", "Person", "Male", "Female", "Person"])
    ws.merge_cells("C2:E2")
    ws.merge_cells("F2:H2")
    ws.append(["Bihar", "All ages", 44.1, "-", 31.2, 48.5, 16.0, 33.1])
    wb.save(xlsx)

    sheets = parse_excel_workbook(xlsx)
    assert len(sheets) == 1
    sheet = sheets[0]
    assert sheet.indicator_code == 2
    assert sheet.frequency_code == 1
    assert len(sheet.records) == 6
    assert sheet.records[0].weekly_status == "CWS"
    assert sheet.records[0].sector == "rural"
    assert sheet.records[0].gender == "male"
    assert sheet.records[1].is_suppressed is True
    assert sheet.records[1].value is None
    assert sheet.records[3].sector == "urban"
    assert sheet.records[3].value == 48.5
