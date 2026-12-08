"""PostgreSQL `.sql` dump parser for validating ingested PLFS data offline."""

from __future__ import annotations

import csv
import io
import re
from pathlib import Path
from typing import Any, Optional

from mospi_validator.models import PLFSRecord

INSERT_RE = re.compile(
    r"INSERT\s+INTO\s+([A-Za-z0-9_.\"`]+)\s*\(([^)]+)\)\s*VALUES\s*(.+?);",
    re.IGNORECASE | re.DOTALL,
)
COPY_RE = re.compile(
    r"^COPY\s+([A-Za-z0-9_.\"`]+)\s*\(([^)]+)\)\s*FROM\s+stdin;\s*$",
    re.IGNORECASE,
)


def _clean_ident(name: str) -> str:
    return name.strip().strip('"').strip("`").split(".")[-1].lower()


def _split_sql_tuples(values_block: str) -> list[list[Any]]:
    """Parse `(a, b), (c, d)` SQL VALUES clauses respecting quoted strings."""
    rows: list[list[Any]] = []
    i = 0
    n = len(values_block)
    while i < n:
        if values_block[i] != "(":
            i += 1
            continue
        i += 1
        row_tokens: list[str] = []
        buf: list[str] = []
        in_quote = False
        while i < n:
            ch = values_block[i]
            if in_quote:
                if ch == "'" and i + 1 < n and values_block[i + 1] == "'":
                    buf.append("'")
                    i += 2
                    continue
                if ch == "'":
                    in_quote = False
                    buf.append(ch)
                    i += 1
                    continue
                buf.append(ch)
                i += 1
                continue

            if ch == "'":
                in_quote = True
                buf.append(ch)
            elif ch == ",":
                row_tokens.append("".join(buf).strip())
                buf = []
            elif ch == ")":
                row_tokens.append("".join(buf).strip())
                rows.append([_decode_sql_literal(tok) for tok in row_tokens])
                i += 1
                break
            else:
                buf.append(ch)
            i += 1
    return rows


def _decode_sql_literal(token: str) -> Any:
    if token.upper() == "NULL":
        return None
    if len(token) >= 2 and token[0] == "'" and token[-1] == "'":
        return token[1:-1]
    try:
        if "." in token:
            return float(token)
        return int(token)
    except ValueError:
        return token


def parse_sql_dump(sql_path: str | Path) -> dict[str, list[dict[str, Any]]]:
    """Extract tables from a PostgreSQL `.sql` dump (`INSERT INTO` and `COPY ... FROM stdin`)."""
    text = Path(sql_path).read_text(encoding="utf-8", errors="replace")
    tables: dict[str, list[dict[str, Any]]] = {}

    for match in INSERT_RE.finditer(text):
        table_name = _clean_ident(match.group(1))
        cols = [_clean_ident(c) for c in match.group(2).split(",")]
        tuples = _split_sql_tuples(match.group(3))
        bucket = tables.setdefault(table_name, [])
        for vals in tuples:
            if len(vals) == len(cols):
                bucket.append(dict(zip(cols, vals)))

    lines = text.splitlines()
    idx = 0
    while idx < len(lines):
        m = COPY_RE.match(lines[idx].strip())
        if not m:
            idx += 1
            continue
        table_name = _clean_ident(m.group(1))
        cols = [_clean_ident(c) for c in m.group(2).split(",")]
        bucket = tables.setdefault(table_name, [])
        idx += 1
        while idx < len(lines) and lines[idx].strip() != r"\.":
            raw_line = lines[idx]
            idx += 1
            if not raw_line.strip():
                continue
            reader = csv.reader(io.StringIO(raw_line), delimiter="\t")
            parts = next(reader, [])
            decoded = [None if p == r"\N" else p for p in parts]
            if len(decoded) == len(cols):
                bucket.append(dict(zip(cols, decoded)))
        idx += 1

    return tables


def _pick(row: dict[str, Any], candidates: list[str], default: str = "") -> str:
    for key in candidates:
        if key in row and row[key] is not None:
            return str(row[key]).strip()
    return default


def _parse_float(raw: Any) -> Optional[float]:
    if raw is None:
        return None
    try:
        return float(str(raw).strip().replace(",", ""))
    except ValueError:
        return None


def sql_rows_to_plfs_records(
    rows: list[dict[str, Any]],
    state_lookup: Optional[dict[str, str]] = None,
    frequency_default: str = "Monthly",
    source_name: str = "SQL Dump",
) -> list[PLFSRecord]:
    """Map parsed SQL rows into canonical `PLFSRecord` objects."""
    records: list[PLFSRecord] = []
    for i, row in enumerate(rows, start=1):
        state_val = _pick(row, ["state", "state_name", "statename"])
        if not state_val:
            st_code = _pick(row, ["state_code", "state_id"])
            if st_code and state_lookup and st_code in state_lookup:
                state_val = state_lookup[st_code]
            elif st_code:
                state_val = st_code
            else:
                state_val = "All India"

        val_raw = None
        for key in ["value", "indicator_value", "val", "estimate", "ratio", "rate"]:
            if key in row and row[key] is not None:
                val_raw = row[key]
                break

        records.append(
            PLFSRecord(
                indicator=_pick(row, ["indicator", "indicator_name", "indicator_code"]),
                frequency=_pick(row, ["frequency", "frequency_name"], frequency_default),
                year=_pick(row, ["year", "plfs_year", "survey_year"]),
                month=_pick(row, ["month", "month_name"]),
                quarter=_pick(row, ["quarter", "quarter_name"]),
                state=state_val,
                sector=_pick(row, ["sector", "sector_name"]),
                age_group=_pick(row, ["agegroup", "age_group", "age"]),
                gender=_pick(row, ["gender", "sex"]),
                weekly_status=_pick(row, ["weekly_status", "status"]),
                religion=_pick(row, ["religion"]),
                social_group=_pick(row, ["socialgroup", "social_group"]),
                education=_pick(row, ["general_education", "education"]),
                value=_parse_float(val_raw),
                raw_value="" if val_raw is None else str(val_raw),
                source_ref=f"{source_name} row {i}",
            )
        )
    return records
