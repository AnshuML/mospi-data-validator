"""Excel parser for MoSPI PLFS statistical statements (single and nested headers)."""

from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Optional

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from mospi_validator.models import PLFSRecord, norm_text

MONTH_MAP = {
    "jan": "January",
    "january": "January",
    "feb": "February",
    "february": "February",
    "mar": "March",
    "march": "March",
    "apr": "April",
    "april": "April",
    "may": "May",
    "jun": "June",
    "june": "June",
    "jul": "July",
    "july": "July",
    "aug": "August",
    "august": "August",
    "sep": "September",
    "sept": "September",
    "september": "September",
    "oct": "October",
    "october": "October",
    "nov": "November",
    "november": "November",
    "dec": "December",
    "december": "December",
}

INDICATOR_PATTERNS: list[tuple[re.Pattern[str], int, str]] = [
    (re.compile(r"\b(lfpr|labour\s*force\s*participation)\b", re.I), 1, "LFPR"),
    (re.compile(r"\b(wpr|worker\s*population\s*ratio)\b", re.I), 2, "WPR"),
    (re.compile(r"\b(unemployment\s*rate|\bur\b)\b", re.I), 3, "UR"),
    (re.compile(r"percentage\s*distribution\s*of\s*workers", re.I), 4, "Worker Distribution"),
    (re.compile(r"employment\s*conditions?\s*of\s*regular\s*wage", re.I), 5, "Employment Conditions"),
    (re.compile(r"(regular\s*wage/salaried|preceding\s*calendar\s*month).*earnings?", re.I), 6, "Salaried Wage Earnings"),
    (re.compile(r"casual\s*labour.*earnings?", re.I), 7, "Casual Wage Earnings"),
    (re.compile(r"(gross\s*earnings?|self[-\s]?employment).*earnings?", re.I), 8, "Self-Employment Earnings"),
]

SUPPRESSED_MARKERS = {"-", "--", "---", "na", "n/a", "*", "**", "nil"}

HEADER_KEYWORDS = {
    "month",
    "year",
    "plfs year",
    "survey year",
    "period",
    "time period",
    "quarter",
    "state",
    "state/ut",
    "state / ut",
    "states/uts",
    "state/uts",
    "name of state/ut",
    "state name",
    "sector",
    "age group",
    "age_group",
    "age",
    "male",
    "males",
    "female",
    "females",
    "person",
    "persons",
    "total",
    "gender",
    "sex",
    "weekly status",
    "approach",
    "religion",
    "social group",
    "education",
    "general education",
    "rural",
    "urban",
    "rural + urban",
    "cws",
    "ps+ss",
}

VALUE_PIVOT_TOKENS: dict[str, tuple[str, str]] = {
    "male": ("gender", "male"),
    "males": ("gender", "male"),
    "female": ("gender", "female"),
    "females": ("gender", "female"),
    "person": ("gender", "person"),
    "persons": ("gender", "person"),
    "total": ("gender", "person"),
    "rural": ("sector", "rural"),
    "urban": ("sector", "urban"),
    "rural + urban": ("sector", "rural + urban"),
    "cws": ("weekly_status", "CWS"),
    "ps+ss": ("weekly_status", "PS+SS"),
    "ps + ss": ("weekly_status", "PS+SS"),
    "15-29 years": ("age_group", "15-29 years"),
    "15 years and above": ("age_group", "15 years and above"),
    "15-59 years": ("age_group", "15-59 years"),
    "all ages": ("age_group", "All ages"),
}


@dataclass
class ParsedSheet:
    file_path: str
    sheet_name: str
    statement_title: str
    indicator_code: Optional[int]
    frequency_code: Optional[int]
    records: list[PLFSRecord]


def infer_indicator_from_title(title: str) -> tuple[Optional[int], str]:
    for pattern, code, label in INDICATOR_PATTERNS:
        if pattern.search(title):
            return code, label
    return None, ""


def infer_weekly_status_from_title(title: str) -> str:
    if re.search(r"\b(cws|current\s*weekly\s*status)\b", title, re.I):
        return "CWS"
    if re.search(r"(ps\s*\+\s*ss|usual\s*(principal\s*and\s*subsidiary\s*)?status)", title, re.I):
        return "PS+SS"
    return ""


def parse_month_year(raw: Any) -> tuple[str, str]:
    """Convert Excel date/string like `Apr-25` or `date(2025,4,1)` -> (`2025`, `April`)."""
    if isinstance(raw, (dt.datetime, dt.date)):
        return str(raw.year), MONTH_MAP[raw.strftime("%b").lower()]

    text = str(raw or "").strip()
    m = re.match(r"^([A-Za-z]{3,9})[-/\s]+(\d{2}|\d{4})$", text)
    if m:
        mon_key = m.group(1).lower()
        yr_raw = m.group(2)
        year = f"20{yr_raw}" if len(yr_raw) == 2 else yr_raw
        month = MONTH_MAP.get(mon_key, m.group(1).capitalize())
        return year, month

    return "", text


def _parse_numeric_or_suppressed(raw: Any) -> tuple[Optional[float], bool]:
    """Return `(numeric_value, is_suppressed)` for an Excel cell."""
    if raw is None:
        return None, False
    if isinstance(raw, (int, float)):
        return float(raw), False
    text = str(raw).strip()
    if not text:
        return None, False
    if text.lower() in SUPPRESSED_MARKERS:
        return None, True
    try:
        return float(text.replace(",", "")), False
    except ValueError:
        return None, False


def _build_merged_lookup(ws: Worksheet) -> dict[tuple[int, int], Any]:
    lookup: dict[tuple[int, int], Any] = {}
    for merged_range in ws.merged_cells.ranges:
        top_left_val = ws.cell(merged_range.min_row, merged_range.min_col).value
        for row in range(merged_range.min_row, merged_range.max_row + 1):
            for col in range(merged_range.min_col, merged_range.max_col + 1):
                lookup[(row, col)] = top_left_val
    return lookup


def _cell_val(ws: Worksheet, merged: dict[tuple[int, int], Any], row: int, col: int) -> Any:
    val = ws.cell(row, col).value
    if val is None and (row, col) in merged:
        return merged[(row, col)]
    return val


def _find_header_row(
    ws: Worksheet, merged: dict[tuple[int, int], Any], scan_rows: int = 25
) -> Optional[int]:
    best_row: Optional[int] = None
    best_score = 0
    max_r = min(ws.max_row or 0, scan_rows)
    max_c = ws.max_column or 0

    for r in range(1, max_r + 1):
        score = 0
        for c in range(1, max_c + 1):
            val = norm_text(_cell_val(ws, merged, r, c))
            if val in HEADER_KEYWORDS:
                score += 1
        if score > best_score and score >= 2:
            best_score = score
            best_row = r
    return best_row


def _canonical_col_role(header: str) -> str:
    h = norm_text(header)
    if h in {"month"}:
        return "month"
    if h in {"year", "plfs year", "survey year", "period", "time period"}:
        return "year"
    if h in {"quarter"}:
        return "quarter"
    if h in {"state", "state/ut", "states/uts", "state/uts", "state name", "state / ut", "name of state/ut"}:
        return "state"
    if h in {"sector"}:
        return "sector"
    if h in {"age group", "age_group", "age"}:
        return "age_group"
    if h in {"weekly status", "weekly_status", "status", "approach"}:
        return "weekly_status"
    if h in {"religion"}:
        return "religion"
    if h in {"social group", "social_group"}:
        return "social_group"
    if h in {"education", "general education", "education level"}:
        return "education"
    if h in {"gender", "sex"}:
        return "gender"
    if h in {"value", "estimate", "ratio", "rate"}:
        return "value"
    return ""


def _row_has_pivot_headers(
    ws: Worksheet, merged: dict[tuple[int, int], Any], row_idx: int
) -> bool:
    if row_idx > (ws.max_row or 0):
        return False
    hits = 0
    for c in range(1, (ws.max_column or 0) + 1):
        raw = _cell_val(ws, merged, row_idx, c)
        if isinstance(raw, (int, float, dt.datetime, dt.date)):
            return False
        num_val, _ = _parse_numeric_or_suppressed(raw)
        if num_val is not None:
            return False
        val = norm_text(raw)
        if val in VALUE_PIVOT_TOKENS:
            hits += 1
    return hits >= 2


def parse_worksheet(
    ws: Worksheet,
    file_path: str,
    indicator_override: Optional[int] = None,
    frequency_override: Optional[int] = None,
) -> ParsedSheet:
    merged = _build_merged_lookup(ws)
    header_row = _find_header_row(ws, merged)
    if header_row is None:
        return ParsedSheet(
            file_path=file_path,
            sheet_name=ws.title,
            statement_title="",
            indicator_code=indicator_override,
            frequency_code=frequency_override,
            records=[],
        )

    has_sub_header = _row_has_pivot_headers(ws, merged, header_row + 1)
    data_start_row = header_row + 2 if has_sub_header else header_row + 1
    header_rows = [header_row, header_row + 1] if has_sub_header else [header_row]

    title_parts: list[str] = []
    for r in range(1, header_row):
        row_texts = [
            str(_cell_val(ws, merged, r, c)).strip()
            for c in range(1, (ws.max_column or 0) + 1)
            if _cell_val(ws, merged, r, c) is not None
        ]
        if row_texts:
            title_parts.append(" ".join(dict.fromkeys(row_texts)))
    statement_title = " | ".join(title_parts)

    col_roles: dict[int, str] = {}
    pivot_cols: dict[int, dict[str, str]] = {}

    for c in range(1, (ws.max_column or 0) + 1):
        col_pivot: dict[str, str] = {}
        assigned_role = ""
        for hr in header_rows:
            raw_hdr = str(_cell_val(ws, merged, hr, c) or "").strip()
            if not raw_hdr:
                continue
            norm_hdr = norm_text(raw_hdr)
            if norm_hdr in VALUE_PIVOT_TOKENS:
                dim_key, dim_val = VALUE_PIVOT_TOKENS[norm_hdr]
                col_pivot[dim_key] = dim_val
            else:
                role = _canonical_col_role(raw_hdr)
                if role:
                    assigned_role = role

        if col_pivot:
            pivot_cols[c] = col_pivot
        elif assigned_role:
            col_roles[c] = assigned_role

    roles_present = set(col_roles.values())
    if frequency_override is not None:
        freq_code = frequency_override
        freq_name = {1: "Annually", 2: "Quarterly", 3: "Monthly"}.get(freq_code, "Monthly")
    elif "month" in roles_present:
        freq_code, freq_name = 3, "Monthly"
    elif "quarter" in roles_present:
        freq_code, freq_name = 2, "Quarterly"
    else:
        freq_code, freq_name = 1, "Annually"

    inferred_ind, ind_label = infer_indicator_from_title(statement_title)
    ind_code = indicator_override if indicator_override is not None else inferred_ind
    title_weekly_status = infer_weekly_status_from_title(statement_title) if freq_code == 1 else ""

    records: list[PLFSRecord] = []
    last_dims: dict[str, str] = {}
    max_r = ws.max_row or 0
    active_cols = set(col_roles) | set(pivot_cols)

    for r in range(data_start_row, max_r + 1):
        raw_row = {c: _cell_val(ws, merged, r, c) for c in active_cols}
        if all(v is None or str(v).strip() == "" for v in raw_row.values()):
            continue

        first_val = str(raw_row.get(1) or "").strip().lower()
        if first_val.startswith(("note", "source:", "*")):
            continue

        dims: dict[str, str] = {}
        year_val = ""
        month_val = ""

        for c, role in col_roles.items():
            if role == "value":
                continue
            cell = raw_row.get(c)
            if role == "month" and cell is not None and str(cell).strip() != "":
                parsed_y, parsed_m = parse_month_year(cell)
                if parsed_y:
                    year_val = parsed_y
                month_val = parsed_m
                last_dims["month"] = month_val
                if year_val:
                    last_dims["year"] = year_val
            elif cell is not None and str(cell).strip() != "":
                dims[role] = str(cell).strip()
                last_dims[role] = dims[role]
            elif role in last_dims and role in {"state", "year", "month", "quarter", "sector"}:
                if role == "month":
                    month_val = last_dims["month"]
                else:
                    dims[role] = last_dims[role]

        if not year_val:
            year_val = dims.get("year") or last_dims.get("year", "")

        base_dims = {
            "state": dims.get("state") or "All India",
            "sector": dims.get("sector", ""),
            "age_group": dims.get("age_group", ""),
            "quarter": dims.get("quarter", ""),
            "weekly_status": dims.get("weekly_status") or title_weekly_status,
            "religion": dims.get("religion", ""),
            "social_group": dims.get("social_group", ""),
            "education": dims.get("education", ""),
            "gender": dims.get("gender", ""),
        }

        if pivot_cols:
            for col_idx, col_overrides in pivot_cols.items():
                raw_cell = raw_row.get(col_idx)
                num_val, is_suppressed = _parse_numeric_or_suppressed(raw_cell)
                if num_val is None and not is_suppressed:
                    continue
                merged_dims = {**base_dims, **col_overrides}
                ref = f"{ws.title}!{get_column_letter(col_idx)}{r}"
                records.append(
                    PLFSRecord(
                        indicator=ind_label or statement_title,
                        frequency=freq_name,
                        year=year_val,
                        month=month_val,
                        quarter=merged_dims["quarter"],
                        state=merged_dims["state"],
                        sector=merged_dims["sector"],
                        age_group=merged_dims["age_group"],
                        gender=merged_dims["gender"],
                        weekly_status=merged_dims["weekly_status"],
                        religion=merged_dims["religion"],
                        social_group=merged_dims["social_group"],
                        education=merged_dims["education"],
                        value=num_val,
                        is_suppressed=is_suppressed,
                        raw_value=str(raw_cell),
                        source_ref=ref,
                    )
                )
        else:
            val_cols = [c for c, role in col_roles.items() if role == "value"]
            if val_cols:
                col_idx = val_cols[0]
                raw_cell = raw_row.get(col_idx)
                num_val, is_suppressed = _parse_numeric_or_suppressed(raw_cell)
                if num_val is not None or is_suppressed:
                    ref = f"{ws.title}!{get_column_letter(col_idx)}{r}"
                    records.append(
                        PLFSRecord(
                            indicator=ind_label or statement_title,
                            frequency=freq_name,
                            year=year_val,
                            month=month_val,
                            quarter=base_dims["quarter"],
                            state=base_dims["state"],
                            sector=base_dims["sector"],
                            age_group=base_dims["age_group"],
                            gender=base_dims["gender"],
                            weekly_status=base_dims["weekly_status"],
                            religion=base_dims["religion"],
                            social_group=base_dims["social_group"],
                            education=base_dims["education"],
                            value=num_val,
                            is_suppressed=is_suppressed,
                            raw_value=str(raw_cell),
                            source_ref=ref,
                        )
                    )

    return ParsedSheet(
        file_path=file_path,
        sheet_name=ws.title,
        statement_title=statement_title,
        indicator_code=ind_code,
        frequency_code=freq_code,
        records=records,
    )


def parse_excel_workbook(
    file_path: str | Path,
    indicator_override: Optional[int] = None,
    frequency_override: Optional[int] = None,
) -> list[ParsedSheet]:
    """Parse all worksheets in an Excel workbook containing PLFS data."""
    path = Path(file_path)
    wb = load_workbook(path, data_only=True)
    try:
        parsed: list[ParsedSheet] = []
        for ws in wb.worksheets:
            sheet_data = parse_worksheet(
                ws,
                file_path=str(path),
                indicator_override=indicator_override,
                frequency_override=frequency_override,
            )
            if sheet_data.records:
                parsed.append(sheet_data)
        return parsed
    finally:
        wb.close()
