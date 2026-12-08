"""Rich console, JSON, and Excel audit report writers."""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from rich.console import Console
from rich.table import Table

from mospi_validator.models import BatchValidationReport

console = Console()


def print_batch_summary(report: BatchValidationReport) -> None:
    """Print a concise summary table and any state-swap detections to terminal."""
    table = Table(title=f"MoSPI PLFS Validation Summary (tolerance=±{report.tolerance})")
    table.add_column("File", style="cyan", overflow="fold")
    table.add_column("Sheet", style="white")
    table.add_column("Ind/Freq", style="magenta")
    table.add_column("Checked", justify="right")
    table.add_column("Exact", justify="right", style="green")
    table.add_column("Within Tol.", justify="right", style="yellow")
    table.add_column("Mismatch", justify="right", style="red")
    table.add_column("Missing", justify="right", style="red")
    table.add_column("Status", style="bold")

    for s in report.sheets:
        status = "[green]PASS[/green]" if s.passed else "[red]FAIL[/red]"
        ind_freq = f"{s.indicator_code or '?'}/{s.frequency_code or '?'}"
        table.add_row(
            Path(s.file_path).name,
            s.sheet_name,
            ind_freq,
            str(s.total_cells_checked),
            str(s.exact_matches),
            str(s.within_tolerance),
            str(s.mismatches),
            str(s.missing_in_target),
            status,
        )

    console.print(table)

    for s in report.sheets:
        for swap in s.swap_suspects:
            console.print(
                f"[bold red]SWAP SUSPECT[/bold red] in {Path(s.file_path).name} [{s.sheet_name}]: "
                f"Excel '{swap.excel_state}' matches Target '{swap.suspected_target_state}' "
                f"({swap.matched_in_suspected_state}/{swap.compared_points} points, "
                f"{swap.confidence * 100:.1f}%)"
            )


def write_json_report(report: BatchValidationReport, output_path: str | Path) -> Path:
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(report.model_dump_json(indent=2), encoding="utf-8")
    return path


def write_excel_report(report: BatchValidationReport, output_path: str | Path) -> Path:
    """Write a multi-tab Excel audit workbook (`Summary`, `Issues`, `State Swaps`)."""
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    # 1. Summary tab
    ws_sum = wb.active
    ws_sum.title = "Summary"
    sum_headers = [
        "File",
        "Sheet",
        "Statement Title",
        "Indicator",
        "Frequency",
        "Target Source",
        "Tolerance",
        "Cells Checked",
        "Exact Matches",
        "Within Tolerance",
        "Mismatches",
        "Missing in Target",
        "Status",
    ]
    ws_sum.append(sum_headers)
    for cell in ws_sum[1]:
        cell.fill = header_fill
        cell.font = header_font

    for s in report.sheets:
        ws_sum.append(
            [
                Path(s.file_path).name,
                s.sheet_name,
                s.statement_title,
                s.indicator_code,
                s.frequency_code,
                s.target_source,
                s.tolerance,
                s.total_cells_checked,
                s.exact_matches,
                s.within_tolerance,
                s.mismatches,
                s.missing_in_target,
                "PASS" if s.passed else "FAIL",
            ]
        )

    # 2. Issues tab
    ws_iss = wb.create_sheet("Issues")
    iss_headers = [
        "File",
        "Sheet",
        "Cell Ref",
        "Issue Type",
        "Year",
        "Month",
        "Quarter",
        "State",
        "Sector",
        "Age Group",
        "Gender",
        "Excel Value",
        "Target Value",
        "Abs Diff",
        "Message",
    ]
    ws_iss.append(iss_headers)
    for cell in ws_iss[1]:
        cell.fill = header_fill
        cell.font = header_font

    for s in report.sheets:
        fname = Path(s.file_path).name
        for iss in s.issues:
            ws_iss.append(
                [
                    fname,
                    iss.sheet_name,
                    iss.source_ref,
                    iss.issue_type.value,
                    iss.year,
                    iss.month,
                    iss.quarter,
                    iss.state,
                    iss.sector,
                    iss.age_group,
                    iss.gender,
                    iss.excel_value,
                    iss.target_value,
                    iss.diff,
                    iss.message,
                ]
            )

    # 3. State Swaps tab
    ws_swap = wb.create_sheet("State Swaps")
    swap_headers = [
        "File",
        "Sheet",
        "Excel State",
        "Suspected Target State",
        "Matched Points",
        "Compared Points",
        "Confidence",
    ]
    ws_swap.append(swap_headers)
    for cell in ws_swap[1]:
        cell.fill = header_fill
        cell.font = header_font

    for s in report.sheets:
        fname = Path(s.file_path).name
        for sw in s.swap_suspects:
            ws_swap.append(
                [
                    fname,
                    s.sheet_name,
                    sw.excel_state,
                    sw.suspected_target_state,
                    sw.matched_in_suspected_state,
                    sw.compared_points,
                    sw.confidence,
                ]
            )

    wb.save(path)
    return path
