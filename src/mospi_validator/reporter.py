"""Rich console, JSON, Excel, and HTML dashboard audit report writers."""

from __future__ import annotations

import html
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from rich.console import Console
from rich.panel import Panel
from rich.table import Table

from mospi_validator.models import BatchValidationReport, SheetValidationReport

console = Console()

INDICATOR_NAMES = {
    1: "LFPR (1)",
    2: "WPR (2)",
    3: "UR (3)",
    4: "Worker Dist. (4)",
    5: "Emp. Cond. (5)",
    6: "Salaried Wage (6)",
    7: "Casual Wage (7)",
    8: "Self-Emp. Earn. (8)",
}

FREQUENCY_NAMES = {
    1: "Annual (1)",
    2: "Quarterly (2)",
    3: "Monthly (3)",
}


def _ind_label(code: int | None) -> str:
    if code is None:
        return "Unknown"
    return INDICATOR_NAMES.get(code, f"Indicator {code}")


def _freq_label(code: int | None) -> str:
    if code is None:
        return "Unknown"
    return FREQUENCY_NAMES.get(code, f"Freq {code}")


def _summarize_list(items: list[str], limit: int = 3) -> str:
    if not items:
        return "-"
    if len(items) <= limit:
        return ", ".join(items)
    return f"{', '.join(items[:limit])} (+{len(items) - limit} more)"


def _period_label(year: str, month: str, quarter: str) -> str:
    parts = [p for p in (year, month or quarter) if p]
    return " ".join(parts) or "-"


def print_batch_summary(report: BatchValidationReport) -> None:
    """Print an executive KPI panel, sheet table, and issue/sample previews."""
    total_cells = report.total_cells
    total_exact = sum(s.exact_matches for s in report.sheets)
    total_tol = sum(s.within_tolerance for s in report.sheets)
    total_sup = sum(s.suppressed_mismatches for s in report.sheets)
    total_swaps = sum(len(s.swap_suspects) for s in report.sheets)
    match_pct = ((total_exact + total_tol) / total_cells * 100.0) if total_cells else 0.0
    overall_ok = all(s.passed for s in report.sheets) and total_cells > 0
    badge = "[bold green]ALL CHECKS PASSED[/bold green]" if overall_ok else "[bold red]ISSUES DETECTED[/bold red]"

    kpi_text = (
        f"Status: {badge}   |   Target: [cyan]{report.target_source}[/cyan]   |   "
        f"Tolerance: [yellow]±{report.tolerance}[/yellow]\n"
        f"Files: [bold]{report.total_files}[/bold]   |   "
        f"Sheets: [bold]{len(report.sheets)}[/bold]   |   "
        f"Cells Checked: [bold]{total_cells}[/bold]   |   "
        f"Exact: [green]{total_exact}[/green]   |   "
        f"Tol.: [yellow]{total_tol}[/yellow]   |   "
        f"Mismatch: [red]{report.total_mismatches}[/red]   |   "
        f"Missing: [red]{report.total_missing}[/red]   |   "
        f"Extra: [red]{report.total_extra}[/red]   |   "
        f"Dup.: [red]{report.total_duplicates}[/red]   |   "
        f"Suppressed Err: [red]{total_sup}[/red]   |   "
        f"Match Rate: [bold]{match_pct:.2f}%[/bold]   |   "
        f"Swaps: [red]{total_swaps}[/red]"
    )
    console.print(Panel(kpi_text, title="MoSPI PLFS Data Validation Agent", border_style="green" if overall_ok else "red"))

    table = Table(show_lines=True, expand=False)
    table.add_column("File", style="cyan", min_width=18)
    table.add_column("Sheet", style="white")
    table.add_column("Ind / Freq", style="magenta")
    table.add_column("Checked", justify="right", no_wrap=True)
    table.add_column("Exact", justify="right", style="green", no_wrap=True)
    table.add_column("Tol.", justify="right", style="yellow", no_wrap=True)
    table.add_column("Mis.", justify="right", style="red", no_wrap=True)
    table.add_column("Miss.", justify="right", style="red", no_wrap=True)
    table.add_column("Extra", justify="right", style="red", no_wrap=True)
    table.add_column("Dup.", justify="right", style="red", no_wrap=True)
    table.add_column("Match%", justify="right", no_wrap=True)
    table.add_column("Status", style="bold", no_wrap=True)

    for s in report.sheets:
        status = "[green]PASS[/green]" if s.passed else "[red]FAIL[/red]"
        ind_freq = f"{_ind_label(s.indicator_code)} / {_freq_label(s.frequency_code)}"
        table.add_row(
            Path(s.file_path).name,
            s.sheet_name,
            ind_freq,
            str(s.total_cells_checked),
            str(s.exact_matches),
            str(s.within_tolerance),
            str(s.mismatches + s.suppressed_mismatches),
            str(s.missing_in_target),
            str(s.extra_in_target),
            str(s.duplicates_in_target),
            f"{s.match_rate:.1f}%",
            status,
        )

    console.print(table)

    for s in report.sheets:
        for swap in s.swap_suspects:
            console.print(
                Panel(
                    f"[bold red]Possible {swap.dimension.upper()} Code Shuffle Detected[/bold red]\n"
                    f"File: [cyan]{Path(s.file_path).name}[/cyan] [{s.sheet_name}]\n"
                    f"Excel {swap.dimension} [bold]'{swap.excel_label}'[/bold] matches Target "
                    f"[bold]'{swap.suspected_target_label}'[/bold] "
                    f"({swap.matched_in_suspected}/{swap.compared_points} points, "
                    f"[bold]{swap.confidence * 100:.1f}%[/bold] confidence)",
                    border_style="red",
                )
            )

    all_issues = [(Path(s.file_path).name, iss) for s in report.sheets for iss in s.issues]
    if all_issues:
        iss_table = Table(title=f"Top Discrepancies (showing {min(15, len(all_issues))} of {len(all_issues)})")
        iss_table.add_column("File", style="cyan")
        iss_table.add_column("Cell", style="white")
        iss_table.add_column("Type", style="red")
        iss_table.add_column("State")
        iss_table.add_column("Period")
        iss_table.add_column("Slice (Sector / Age / Gender)")
        iss_table.add_column("Excel", justify="right")
        iss_table.add_column("Target", justify="right")
        iss_table.add_column("MCP", justify="right")
        iss_table.add_column("Diff", justify="right", style="red")

        for fname, iss in all_issues[:15]:
            slice_txt = " / ".join(p for p in (iss.sector, iss.age_group, iss.gender) if p)
            iss_table.add_row(
                fname,
                iss.source_ref,
                iss.issue_type.value,
                iss.state,
                _period_label(iss.year, iss.month, iss.quarter),
                slice_txt,
                "-" if iss.excel_value is None else f"{iss.excel_value}",
                "-" if iss.target_value is None else f"{iss.target_value}",
                "-" if iss.mcp_value is None else f"{iss.mcp_value}",
                "-" if iss.diff is None else f"{iss.diff}",
            )
        console.print(iss_table)
    else:
        samples = [(Path(s.file_path).name, m) for s in report.sheets for m in s.sample_matches]
        if samples:
            samp_table = Table(title=f"Sample Verified Cells (showing {min(5, len(samples))})")
            samp_table.add_column("File", style="cyan")
            samp_table.add_column("Cell", style="white")
            samp_table.add_column("State")
            samp_table.add_column("Period")
            samp_table.add_column("Slice (Sector / Age / Gender)")
            samp_table.add_column("Excel", justify="right", style="green")
            samp_table.add_column("Target", justify="right", style="green")
            samp_table.add_column("Diff", justify="right")

            for fname, m in samples[:5]:
                slice_txt = " / ".join(p for p in (m.sector, m.age_group, m.gender) if p)
                samp_table.add_row(
                    fname,
                    m.source_ref,
                    m.state,
                    _period_label(m.year, m.month, m.quarter),
                    slice_txt,
                    f"{m.excel_value}",
                    f"{m.target_value}",
                    f"{m.diff}",
                )
            console.print(samp_table)


def write_json_report(report: BatchValidationReport, output_path: str | Path) -> Path:
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(report.model_dump_json(indent=2), encoding="utf-8")
    return path


def _style_worksheet(ws, headers: list[str]) -> None:
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    ws.append(headers)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"


def _autofit_columns(ws) -> None:
    for col_idx in range(1, ws.max_column + 1):
        max_len = 0
        for row_idx in range(1, ws.max_row + 1):
            val = ws.cell(row_idx, col_idx).value
            if val is not None:
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 4, 12), 52)
    if ws.max_row >= 1 and ws.max_column >= 1:
        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"


def write_excel_report(report: BatchValidationReport, output_path: str | Path) -> Path:
    """Write a styled multi-tab Excel workbook (`Summary`, `Issues`, `Dimension Swaps`, `Sample Verified`)."""
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    pass_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    pass_font = Font(color="274E13", bold=True)
    fail_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    fail_font = Font(color="9C0006", bold=True)

    ws_sum = wb.active
    ws_sum.title = "Summary"
    _style_worksheet(
        ws_sum,
        [
            "File",
            "Sheet",
            "Statement Title",
            "Indicator",
            "Frequency",
            "States",
            "Years",
            "Target Source",
            "Tolerance",
            "Cells Checked",
            "Exact Matches",
            "Within Tolerance",
            "Mismatches",
            "Suppressed Err",
            "Missing in Target",
            "Extra in Target",
            "Duplicates in Target",
            "Match %",
            "Status",
        ],
    )

    for s in report.sheets:
        status_str = "PASS" if s.passed else "FAIL"
        ws_sum.append(
            [
                Path(s.file_path).name,
                s.sheet_name,
                s.statement_title,
                _ind_label(s.indicator_code),
                _freq_label(s.frequency_code),
                _summarize_list(s.states_checked, 4),
                _summarize_list(s.years_checked, 5),
                s.target_source,
                s.tolerance,
                s.total_cells_checked,
                s.exact_matches,
                s.within_tolerance,
                s.mismatches,
                s.suppressed_mismatches,
                s.missing_in_target,
                s.extra_in_target,
                s.duplicates_in_target,
                round(s.match_rate, 2),
                status_str,
            ]
        )
        status_cell = ws_sum.cell(ws_sum.max_row, 19)
        status_cell.fill = pass_fill if s.passed else fail_fill
        status_cell.font = pass_font if s.passed else fail_font
        status_cell.alignment = Alignment(horizontal="center")

    _autofit_columns(ws_sum)

    ws_iss = wb.create_sheet("Issues")
    _style_worksheet(
        ws_iss,
        [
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
            "MCP Value",
            "Abs Diff",
            "Message",
        ],
    )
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
                    iss.mcp_value,
                    iss.diff,
                    iss.message,
                ]
            )
    _autofit_columns(ws_iss)

    ws_swap = wb.create_sheet("Dimension Swaps")
    _style_worksheet(
        ws_swap,
        [
            "File",
            "Sheet",
            "Dimension",
            "Excel Label",
            "Suspected Target Label",
            "Matched Points",
            "Compared Points",
            "Confidence %",
        ],
    )
    for s in report.sheets:
        fname = Path(s.file_path).name
        for sw in s.swap_suspects:
            ws_swap.append(
                [
                    fname,
                    s.sheet_name,
                    sw.dimension,
                    sw.excel_label,
                    sw.suspected_target_label,
                    sw.matched_in_suspected,
                    sw.compared_points,
                    round(sw.confidence * 100, 2),
                ]
            )
    _autofit_columns(ws_swap)

    ws_samp = wb.create_sheet("Sample Verified")
    _style_worksheet(
        ws_samp,
        [
            "File",
            "Sheet",
            "Cell Ref",
            "Year",
            "Month",
            "Quarter",
            "State",
            "Sector",
            "Age Group",
            "Gender",
            "Excel Value",
            "Target Value",
            "MCP Value",
            "Abs Diff",
            "Note",
        ],
    )
    for s in report.sheets:
        fname = Path(s.file_path).name
        for m in s.sample_matches:
            ws_samp.append(
                [
                    fname,
                    m.sheet_name,
                    m.source_ref,
                    m.year,
                    m.month,
                    m.quarter,
                    m.state,
                    m.sector,
                    m.age_group,
                    m.gender,
                    m.excel_value,
                    m.target_value,
                    m.mcp_value,
                    m.diff,
                    m.message,
                ]
            )
    _autofit_columns(ws_samp)

    wb.save(path)
    return path


def _esc(val: object) -> str:
    return html.escape("" if val is None else str(val))


def write_html_report(report: BatchValidationReport, output_path: str | Path) -> Path:
    """Write a self-contained interactive HTML validation dashboard."""
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)

    total_cells = report.total_cells
    total_exact = sum(s.exact_matches for s in report.sheets)
    total_tol = sum(s.within_tolerance for s in report.sheets)
    total_swaps = sum(len(s.swap_suspects) for s in report.sheets)
    match_pct = ((total_exact + total_tol) / total_cells * 100.0) if total_cells else 0.0
    overall_ok = all(s.passed for s in report.sheets) and total_cells > 0

    def sheet_row_html(s: SheetValidationReport) -> str:
        badge_cls = "pass" if s.passed else "fail"
        status_txt = "PASS" if s.passed else "FAIL"
        return (
            f"<tr data-status='{badge_cls}'>"
            f"<td><strong>{_esc(Path(s.file_path).name)}</strong><div class='sub'>{_esc(s.statement_title)}</div></td>"
            f"<td>{_esc(s.sheet_name)}</td>"
            f"<td>{_esc(_ind_label(s.indicator_code))}</td>"
            f"<td>{_esc(_freq_label(s.frequency_code))}</td>"
            f"<td>{_esc(_summarize_list(s.states_checked, 2))}</td>"
            f"<td>{_esc(_summarize_list(s.years_checked, 3))}</td>"
            f"<td class='num'>{s.total_cells_checked}</td>"
            f"<td class='num ok'>{s.exact_matches}</td>"
            f"<td class='num warn'>{s.within_tolerance}</td>"
            f"<td class='num err'>{s.mismatches + s.suppressed_mismatches}</td>"
            f"<td class='num err'>{s.missing_in_target}</td>"
            f"<td class='num err'>{s.extra_in_target}</td>"
            f"<td class='num err'>{s.duplicates_in_target}</td>"
            f"<td class='num'><strong>{s.match_rate:.1f}%</strong></td>"
            f"<td><span class='badge {badge_cls}'>{status_txt}</span></td>"
            "</tr>"
        )

    sheet_rows_html = "\n".join(sheet_row_html(s) for s in report.sheets)

    swap_cards = []
    for s in report.sheets:
        fname = Path(s.file_path).name
        for sw in s.swap_suspects:
            swap_cards.append(
                "<div class='swap-card'>"
                f"<strong>{_esc(sw.dimension.upper())}-Code Shuffle Suspected:</strong> {_esc(fname)} [{_esc(s.sheet_name)}] — "
                f"Excel <code>{_esc(sw.excel_label)}</code> matches Target <code>{_esc(sw.suspected_target_label)}</code> "
                f"({sw.matched_in_suspected}/{sw.compared_points} points, <strong>{sw.confidence * 100:.1f}%</strong>)"
                "</div>"
            )
    swaps_section = (
        "<section class='section'><h2>Dimension-Swap Alerts</h2>" + "\n".join(swap_cards) + "</section>"
        if swap_cards
        else ""
    )

    issue_rows = []
    for s in report.sheets:
        fname = Path(s.file_path).name
        for iss in s.issues:
            slice_txt = " / ".join(p for p in (iss.sector, iss.age_group, iss.gender) if p)
            issue_rows.append(
                "<tr>"
                f"<td>{_esc(fname)}</td>"
                f"<td><code>{_esc(iss.source_ref)}</code></td>"
                f"<td><span class='badge fail'>{_esc(iss.issue_type.value)}</span></td>"
                f"<td>{_esc(iss.state)}</td>"
                f"<td>{_esc(_period_label(iss.year, iss.month, iss.quarter))}</td>"
                f"<td>{_esc(slice_txt)}</td>"
                f"<td class='num'>{_esc(iss.excel_value)}</td>"
                f"<td class='num'>{_esc(iss.target_value)}</td>"
                f"<td class='num'>{_esc(iss.mcp_value)}</td>"
                f"<td class='num err'>{_esc(iss.diff)}</td>"
                f"<td>{_esc(iss.message)}</td>"
                "</tr>"
            )

    issues_section = (
        "<section class='section'><h2>Discrepancies ("
        + str(len(issue_rows))
        + ")</h2><div class='table-wrap'><table><thead><tr>"
        "<th>File</th><th>Cell</th><th>Type</th><th>State</th><th>Period</th>"
        "<th>Slice</th><th>Excel</th><th>Target</th><th>MCP</th><th>Diff</th><th>Message</th>"
        "</tr></thead><tbody>"
        + "\n".join(issue_rows)
        + "</tbody></table></div></section>"
        if issue_rows
        else "<section class='section'><div class='ok-banner'>Zero mismatches, zero duplicates, zero extra rows, and zero missing cells found across all checked workbooks.</div></section>"
    )

    sample_rows = []
    for s in report.sheets:
        fname = Path(s.file_path).name
        for m in s.sample_matches:
            slice_txt = " / ".join(p for p in (m.sector, m.age_group, m.gender) if p)
            sample_rows.append(
                "<tr>"
                f"<td>{_esc(fname)}</td>"
                f"<td><code>{_esc(m.source_ref)}</code></td>"
                f"<td>{_esc(m.state)}</td>"
                f"<td>{_esc(_period_label(m.year, m.month, m.quarter))}</td>"
                f"<td>{_esc(slice_txt)}</td>"
                f"<td class='num ok'>{_esc(m.excel_value)}</td>"
                f"<td class='num ok'>{_esc(m.target_value)}</td>"
                f"<td class='num'>{_esc(m.diff)}</td>"
                "</tr>"
            )
    samples_section = (
        "<section class='section'><h2>Sample Verified Cells</h2><div class='table-wrap'><table><thead><tr>"
        "<th>File</th><th>Cell</th><th>State</th><th>Period</th><th>Slice</th><th>Excel</th><th>Target</th><th>Diff</th>"
        "</tr></thead><tbody>"
        + "\n".join(sample_rows)
        + "</tbody></table></div></section>"
        if sample_rows
        else ""
    )

    doc = f"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>MoSPI PLFS Data Validation Dashboard</title>
<style>
  :root {{ --bg:#0f172a; --card:#1e293b; --border:#334155; --text:#f1f5f9; --muted:#94a3b8; --ok:#22c55e; --err:#ef4444; --warn:#eab308; --accent:#38bdf8; }}
  * {{ box-sizing:border-box; }}
  body {{ margin:0; font-family:system-ui,-apple-system,Segoe UI,Roboto,sans-serif; background:var(--bg); color:var(--text); padding:24px; }}
  .container {{ max-width:1400px; margin:0 auto; }}
  header {{ display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:16px; margin-bottom:20px; }}
  h1 {{ margin:0; font-size:1.5rem; }}
  h2 {{ font-size:1.1rem; margin:0 0 12px; color:var(--accent); }}
  .meta {{ color:var(--muted); font-size:0.9rem; margin-top:4px; }}
  .pill {{ padding:8px 14px; border-radius:999px; font-weight:700; font-size:0.85rem; }}
  .pill.pass {{ background:rgba(34,197,94,.16); color:var(--ok); border:1px solid rgba(34,197,94,.4); }}
  .pill.fail {{ background:rgba(239,68,68,.16); color:var(--err); border:1px solid rgba(239,68,68,.4); }}
  .kpis {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(145px,1fr)); gap:12px; margin-bottom:24px; }}
  .kpi {{ background:var(--card); border:1px solid var(--border); border-radius:12px; padding:14px 16px; }}
  .kpi .label {{ color:var(--muted); font-size:0.76rem; text-transform:uppercase; letter-spacing:.04em; }}
  .kpi .val {{ font-size:1.45rem; font-weight:700; margin-top:6px; }}
  .ok {{ color:var(--ok); }} .err {{ color:var(--err); }} .warn {{ color:var(--warn); }}
  .section {{ background:var(--card); border:1px solid var(--border); border-radius:12px; padding:18px; margin-bottom:20px; }}
  .toolbar {{ display:flex; flex-wrap:wrap; gap:10px; align-items:center; margin-bottom:12px; }}
  input[type=search] {{ background:#0f172a; color:var(--text); border:1px solid var(--border); border-radius:8px; padding:8px 12px; min-width:260px; }}
  button.flt {{ background:#0f172a; color:var(--text); border:1px solid var(--border); border-radius:8px; padding:7px 12px; cursor:pointer; }}
  button.flt.active {{ border-color:var(--accent); color:var(--accent); }}
  .table-wrap {{ overflow-x:auto; }}
  table {{ width:100%; border-collapse:collapse; font-size:0.86rem; }}
  th, td {{ text-align:left; padding:9px 8px; border-bottom:1px solid var(--border); vertical-align:top; }}
  th {{ color:var(--muted); font-weight:600; font-size:0.75rem; text-transform:uppercase; }}
  td.num, th.num {{ text-align:right; font-variant-numeric:tabular-nums; }}
  .sub {{ color:var(--muted); font-size:0.74rem; margin-top:2px; }}
  .badge {{ display:inline-block; padding:2px 9px; border-radius:999px; font-size:0.73rem; font-weight:700; }}
  .badge.pass {{ background:rgba(34,197,94,.16); color:var(--ok); }}
  .badge.fail {{ background:rgba(239,68,68,.16); color:var(--err); }}
  .swap-card {{ background:rgba(239,68,68,.12); border:1px solid rgba(239,68,68,.4); padding:12px; border-radius:8px; margin-bottom:8px; }}
  .ok-banner {{ background:rgba(34,197,94,.12); border:1px solid rgba(34,197,94,.35); color:#bbf7d0; padding:12px 14px; border-radius:8px; }}
  code {{ background:#0f172a; padding:2px 6px; border-radius:4px; font-size:0.8rem; }}
</style>
</head>
<body>
<div class="container">
  <header>
    <div>
      <h1>MoSPI PLFS Data Validation Report</h1>
      <div class="meta">Target Source: <strong>{_esc(report.target_source)}</strong> &middot; Tolerance: <strong>&plusmn;{report.tolerance}</strong></div>
    </div>
    <div class="pill {'pass' if overall_ok else 'fail'}">{'ALL CHECKS PASSED' if overall_ok else 'ISSUES DETECTED'}</div>
  </header>

  <div class="kpis">
    <div class="kpi"><div class="label">Files / Sheets</div><div class="val">{report.total_files} / {len(report.sheets)}</div></div>
    <div class="kpi"><div class="label">Cells Checked</div><div class="val">{total_cells}</div></div>
    <div class="kpi"><div class="label">Exact Matches</div><div class="val ok">{total_exact}</div></div>
    <div class="kpi"><div class="label">Within Tolerance</div><div class="val warn">{total_tol}</div></div>
    <div class="kpi"><div class="label">Mismatches</div><div class="val {'err' if report.total_mismatches else 'ok'}">{report.total_mismatches}</div></div>
    <div class="kpi"><div class="label">Missing</div><div class="val {'err' if report.total_missing else 'ok'}">{report.total_missing}</div></div>
    <div class="kpi"><div class="label">Extra in Target</div><div class="val {'err' if report.total_extra else 'ok'}">{report.total_extra}</div></div>
    <div class="kpi"><div class="label">Duplicates</div><div class="val {'err' if report.total_duplicates else 'ok'}">{report.total_duplicates}</div></div>
    <div class="kpi"><div class="label">Match Rate</div><div class="val">{match_pct:.2f}%</div></div>
    <div class="kpi"><div class="label">Swap Alerts</div><div class="val {'err' if total_swaps else 'ok'}">{total_swaps}</div></div>
  </div>

  {swaps_section}

  <section class="section">
    <h2>Workbook &amp; Sheet Summary</h2>
    <div class="toolbar">
      <input id="q" type="search" placeholder="Filter by filename, state, indicator..." oninput="filterRows()" />
      <button class="flt active" onclick="setStatus('all', this)">All ({len(report.sheets)})</button>
      <button class="flt" onclick="setStatus('pass', this)">Passed ({sum(1 for s in report.sheets if s.passed)})</button>
      <button class="flt" onclick="setStatus('fail', this)">Failed ({sum(1 for s in report.sheets if not s.passed)})</button>
    </div>
    <div class="table-wrap">
      <table id="summaryTable">
        <thead>
          <tr>
            <th>File &amp; Statement</th><th>Sheet</th><th>Indicator</th><th>Frequency</th>
            <th>States</th><th>Years</th><th class="num">Checked</th><th class="num">Exact</th>
            <th class="num">Tol.</th><th class="num">Mis.</th><th class="num">Miss.</th>
            <th class="num">Extra</th><th class="num">Dup.</th><th class="num">Match %</th><th>Status</th>
          </tr>
        </thead>
        <tbody>{sheet_rows_html}</tbody>
      </table>
    </div>
  </section>

  {issues_section}
  {samples_section}
</div>
<script>
let activeStatus = 'all';
function setStatus(st, btn) {{
  activeStatus = st;
  document.querySelectorAll('button.flt').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  filterRows();
}}
function filterRows() {{
  const q = document.getElementById('q').value.toLowerCase();
  document.querySelectorAll('#summaryTable tbody tr').forEach(tr => {{
    const stOk = activeStatus === 'all' || tr.dataset.status === activeStatus;
    const txtOk = tr.textContent.toLowerCase().includes(q);
    tr.style.display = (stOk && txtOk) ? '' : 'none';
  }});
}}
</script>
</body>
</html>"""

    path.write_text(doc, encoding="utf-8")
    return path
