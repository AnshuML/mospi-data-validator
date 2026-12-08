from pathlib import Path

from mospi_validator.excel_parser import ParsedSheet
from mospi_validator.models import BatchValidationReport, IssueType, PLFSRecord
from mospi_validator.reporter import write_excel_report, write_html_report
from mospi_validator.validator import validate_sheet


def _rec(state: str, age: str, gender: str, val: float, ref: str = "Sheet1!D3") -> PLFSRecord:
    return PLFSRecord(
        indicator="WPR",
        frequency="Annually",
        year="2023-24",
        state=state,
        sector="rural",
        age_group=age,
        gender=gender,
        value=val,
        source_ref=ref,
    )


def test_validator_tolerance_and_state_swap_detection() -> None:
    excel_records = [
        # Assam in Excel actually has Bihar's numbers (swapped)
        _rec("Assam", "15-29 years", "male", 41.0, "Sheet1!D3"),
        _rec("Assam", "15 years and above", "male", 61.0, "Sheet1!D4"),
        _rec("Assam", "All ages", "male", 44.0, "Sheet1!D5"),
        # Bihar in Excel has Assam's numbers (swapped)
        _rec("Bihar", "15-29 years", "male", 52.0, "Sheet1!D6"),
        _rec("Bihar", "15 years and above", "male", 72.0, "Sheet1!D7"),
        _rec("Bihar", "All ages", "male", 55.0, "Sheet1!D8"),
        # Kerala matches within 0.1 tolerance
        _rec("Kerala", "15-29 years", "male", 48.1, "Sheet1!D9"),
    ]
    target_records = [
        _rec("Assam", "15-29 years", "male", 52.0),
        _rec("Assam", "15 years and above", "male", 72.0),
        _rec("Assam", "All ages", "male", 55.0),
        _rec("Bihar", "15-29 years", "male", 41.0),
        _rec("Bihar", "15 years and above", "male", 61.0),
        _rec("Bihar", "All ages", "male", 44.0),
        _rec("Kerala", "15-29 years", "male", 48.0),
    ]

    sheet = ParsedSheet(
        file_path="state_wpr.xlsx",
        sheet_name="Sheet1",
        statement_title="WPR State-wise",
        indicator_code=2,
        frequency_code=1,
        records=excel_records,
    )

    report = validate_sheet(sheet, target_records, target_source="SQL:plfs", tolerance=0.1)
    assert report.total_cells_checked == 7
    assert report.within_tolerance == 1
    assert report.mismatches == 6
    assert report.missing_in_target == 0
    assert not report.passed
    assert all(i.issue_type == IssueType.MISMATCH for i in report.issues)

    swaps = {
        (s.dimension, s.excel_label, s.suspected_target_label): s.confidence
        for s in report.swap_suspects
    }
    assert swaps[("state", "Assam", "Bihar")] == 1.0
    assert swaps[("state", "Bihar", "Assam")] == 1.0


def test_duplicate_extra_suppressed_and_three_way_checks() -> None:
    ex_records = [
        _rec("Bihar", "15-29 years", "male", 41.0, "Sheet1!D3"),
        _rec("Bihar", "15 years and above", "male", 61.0, "Sheet1!D4"),
        PLFSRecord(
            indicator="WPR",
            frequency="Annually",
            year="2023-24",
            state="Bihar",
            sector="rural",
            age_group="All ages",
            gender="male",
            value=None,
            is_suppressed=True,
            raw_value="-",
            source_ref="Sheet1!D5",
        ),
    ]
    sql_records = [
        _rec("Bihar", "15-29 years", "male", 99.9),  # SQL mismatch vs Excel & MCP
        _rec("Bihar", "15 years and above", "male", 61.0),
        _rec("Bihar", "15 years and above", "male", 61.0),  # Duplicate row in SQL
        _rec("Bihar", "All ages", "male", 12.3),  # Should be suppressed
        _rec("Bihar", "All ages", "female", 22.0),  # Extra row in SQL within Bihar/2023-24 scope
    ]
    mcp_records = [
        _rec("Bihar", "15-29 years", "male", 41.0),
        _rec("Bihar", "15 years and above", "male", 61.0),
    ]

    sheet = ParsedSheet(
        file_path="bihar.xlsx",
        sheet_name="Sheet1",
        statement_title="Statement WPR",
        indicator_code=2,
        frequency_code=1,
        records=ex_records,
    )
    report = validate_sheet(
        sheet,
        sql_records,
        target_source="3-Way (SQL + MCP)",
        tolerance=0.1,
        mcp_records=mcp_records,
    )
    assert report.mismatches == 1
    assert report.duplicates_in_target == 1
    assert report.suppressed_mismatches == 1
    assert report.extra_in_target == 1
    assert not report.passed

    types = {i.issue_type for i in report.issues}
    assert IssueType.THREE_WAY_SQL_MISMATCH in types
    assert IssueType.DUPLICATE_IN_TARGET in types
    assert IssueType.SUPPRESSED_MISMATCH in types
    assert IssueType.EXTRA_IN_TARGET in types


def test_html_and_excel_report_generation(tmp_path: Path) -> None:
    sheet = ParsedSheet(
        file_path="sample.xlsx",
        sheet_name="Sheet1",
        statement_title="Statement 2: WPR",
        indicator_code=2,
        frequency_code=3,
        records=[_rec("All India", "15-29 years", "male", 55.3, "Sheet1!D3")],
    )
    report = validate_sheet(
        sheet,
        [_rec("All India", "15-29 years", "male", 55.3)],
        target_source="MoSPI MCP",
        tolerance=0.1,
    )
    batch = BatchValidationReport(tolerance=0.1, target_source="MoSPI MCP", sheets=[report])
    html_file = write_html_report(batch, tmp_path / "audit.html")
    xlsx_file = write_excel_report(batch, tmp_path / "audit.xlsx")
    assert html_file.exists() and "ALL CHECKS PASSED" in html_file.read_text(encoding="utf-8")
    assert xlsx_file.exists() and xlsx_file.stat().st_size > 0
