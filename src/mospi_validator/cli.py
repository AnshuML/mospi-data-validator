"""CLI entrypoint for MoSPI PLFS Data Validation Agent."""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import Optional

from rich.console import Console
from rich.markup import escape

from mospi_validator.excel_parser import parse_excel_workbook
from mospi_validator.mcp_client import MoSPIMCPClient
from mospi_validator.models import BatchValidationReport, PLFSRecord
from mospi_validator.reporter import (
    print_batch_summary,
    write_excel_report,
    write_html_report,
    write_json_report,
)
from mospi_validator.sql_source import parse_sql_dump, sql_rows_to_plfs_records
from mospi_validator.validator import validate_sheet

console = Console()


def _collect_excel_files(target: Path) -> list[Path]:
    if target.is_file():
        return [target]
    if target.is_dir():
        return sorted(p for p in target.rglob("*.xlsx") if not p.name.startswith("~$"))
    raise FileNotFoundError(f"Path not found: {target}")


def _cmd_validate(args: argparse.Namespace) -> int:
    excel_files = _collect_excel_files(Path(args.excel_path))
    if not excel_files:
        console.print(f"[yellow]No .xlsx files found at {escape(str(args.excel_path))}[/yellow]")
        return 1

    sql_records_cache: Optional[list[PLFSRecord]] = None
    target_source_label = "MoSPI MCP" if args.use_mcp else "MoSPI REST API"

    if args.sql_dump:
        tables = parse_sql_dump(args.sql_dump)
        if not tables:
            console.print(f"[red]No INSERT/COPY rows parsed from {escape(str(args.sql_dump))}[/red]")
            return 1
        table_name = args.sql_table or max(tables, key=lambda k: len(tables[k]))
        if table_name not in tables:
            console.print(
                f"[red]Table '{table_name}' not found. Available: {list(tables.keys())}[/red]"
            )
            return 1
        sql_records_cache = sql_rows_to_plfs_records(
            tables[table_name],
            source_name=f"{Path(args.sql_dump).name}:{table_name}",
        )
        target_source_label = (
            f"3-Way (SQL:{table_name} + MoSPI MCP)" if args.three_way else f"SQL:{table_name}"
        )

    batch = BatchValidationReport(
        tolerance=args.tolerance,
        target_source=target_source_label,
    )

    api_cache: dict[tuple[int, int], list[PLFSRecord]] = {}

    with MoSPIMCPClient() as client:
        for file_path in excel_files:
            sheets = parse_excel_workbook(
                file_path,
                indicator_override=args.indicator_code,
                frequency_override=args.frequency_code,
            )
            for sheet in sheets:
                ind = sheet.indicator_code or args.indicator_code
                freq = sheet.frequency_code or args.frequency_code

                mcp_records: Optional[list[PLFSRecord]] = None
                if sql_records_cache is None or args.three_way:
                    if ind is None or freq is None:
                        console.print(
                            f"[red]Could not infer indicator/frequency for {file_path.name} [{sheet.sheet_name}]. "
                            "Pass --indicator-code and --frequency-code.[/red]"
                        )
                        continue
                    cache_key = (ind, freq)
                    if cache_key not in api_cache:
                        src_name = "MoSPI MCP" if args.use_mcp else "MoSPI REST API"
                        console.print(
                            f"[cyan]Fetching PLFS data via {src_name} "
                            f"(indicator={ind}, frequency={freq})...[/cyan]"
                        )
                        api_cache[cache_key] = client.fetch_plfs_records(
                            indicator_code=ind,
                            frequency_code=freq,
                            use_mcp=args.use_mcp,
                        )
                    mcp_records = api_cache[cache_key]

                target_records = sql_records_cache if sql_records_cache is not None else (mcp_records or [])
                sheet_report = validate_sheet(
                    sheet=sheet,
                    target_records=target_records,
                    target_source=target_source_label,
                    tolerance=args.tolerance,
                    check_reverse=not args.no_reverse,
                    mcp_records=mcp_records if (sql_records_cache is not None and args.three_way) else None,
                )
                batch.sheets.append(sheet_report)

    print_batch_summary(batch)

    if args.json_out:
        out_j = write_json_report(batch, args.json_out)
        console.print(f"[green]Saved JSON report:[/green] {out_j}")
    if args.excel_out:
        out_x = write_excel_report(batch, args.excel_out)
        console.print(f"[green]Saved Excel audit report:[/green] {out_x}")
    if args.html_out:
        out_h = write_html_report(batch, args.html_out)
        console.print(f"[green]Saved HTML dashboard:[/green] {out_h}")

    return 0 if (batch.sheets and all(s.passed for s in batch.sheets)) else 2


def _cmd_inspect_mcp(args: argparse.Namespace) -> int:
    with MoSPIMCPClient() as client:
        indicators = client.get_indicators("PLFS", frequency_code=args.frequency_code)
        console.print_json(data=indicators)
        if args.indicator_code is not None and args.frequency_code is not None:
            meta = client.get_metadata(
                indicator_code=args.indicator_code,
                frequency_code=args.frequency_code,
            )
            console.print_json(data=meta)
    return 0


def _cmd_inspect_sql(args: argparse.Namespace) -> int:
    tables = parse_sql_dump(args.sql_dump)
    if not tables:
        console.print("[yellow]No INSERT INTO or COPY FROM stdin data found.[/yellow]")
        return 1
    for tname, rows in tables.items():
        cols = list(rows[0].keys()) if rows else []
        console.print(f"[cyan]{tname}[/cyan]: {len(rows)} rows | columns={cols}")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="mospi-validate",
        description="PLFS Data Validation Agent (Excel vs MoSPI MCP / REST API / SQL dump)",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    val = sub.add_parser("validate", help="Validate an Excel file or folder of Excel files.")
    val.add_argument("excel_path", help="Path to a .xlsx file or directory of .xlsx files.")
    val.add_argument("--tolerance", type=float, default=0.1, help="Allowed numeric diff (default: 0.1).")
    val.add_argument("--indicator-code", type=int, default=None, help="Override PLFS indicator_code.")
    val.add_argument("--frequency-code", type=int, default=None, help="Override PLFS frequency_code (1=Annual,2=Quarterly,3=Monthly).")
    val.add_argument("--rest", dest="use_mcp", action="store_false", help="Use REST API instead of MCP.")
    val.set_defaults(use_mcp=True)
    val.add_argument("--sql-dump", default=None, help="Validate Excel against a local PostgreSQL .sql dump file.")
    val.add_argument("--sql-table", default=None, help="Table name inside --sql-dump (auto-selects largest table if omitted).")
    val.add_argument("--three-way", action="store_true", help="Cross-check Excel vs SQL dump vs MoSPI MCP simultaneously.")
    val.add_argument("--no-reverse", action="store_true", help="Skip reverse completeness check for extra rows in target.")
    val.add_argument("--json-out", default=None, help="Output JSON audit report path.")
    val.add_argument("--excel-out", default=None, help="Output Excel audit report path.")
    val.add_argument("--html-out", default=None, help="Output interactive HTML dashboard path.")
    val.set_defaults(func=_cmd_validate)

    mcp_cmd = sub.add_parser("inspect-mcp", help="Inspect PLFS indicators and metadata via MoSPI MCP.")
    mcp_cmd.add_argument("--frequency-code", type=int, default=None)
    mcp_cmd.add_argument("--indicator-code", type=int, default=None)
    mcp_cmd.set_defaults(func=_cmd_inspect_mcp)

    sql_cmd = sub.add_parser("inspect-sql", help="List tables and columns inside a .sql dump.")
    sql_cmd.add_argument("sql_dump")
    sql_cmd.set_defaults(func=_cmd_inspect_sql)

    return parser


def main(argv: Optional[list[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
