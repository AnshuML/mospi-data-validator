"""Core validation engine: bidirectional checks, duplicates, suppressed parity, swaps, and 3-way reconciliation."""

from __future__ import annotations

from collections import defaultdict
from typing import Callable, Iterable, Optional

from mospi_validator.excel_parser import ParsedSheet
from mospi_validator.models import (
    DimensionSwapSuspect,
    IssueType,
    PLFSRecord,
    SheetValidationReport,
    ValidationIssue,
    norm_state,
    norm_text,
)


def _core_key(rec: PLFSRecord) -> tuple[str, ...]:
    """Key using the core dimensions common across monthly/quarterly/annual sheets."""
    return (
        norm_text(rec.frequency),
        norm_text(rec.year),
        norm_text(rec.month),
        norm_text(rec.quarter),
        norm_state(rec.state),
        norm_text(rec.sector),
        norm_text(rec.age_group),
        norm_text(rec.gender),
    )


def _scope_key(rec: PLFSRecord) -> tuple[str, ...]:
    """Period + State + WeeklyStatus scope covered by a worksheet."""
    return (
        norm_text(rec.frequency),
        norm_text(rec.year),
        norm_text(rec.month),
        norm_text(rec.quarter),
        norm_state(rec.state),
    )


def _build_target_index(
    target_records: Iterable[PLFSRecord],
) -> tuple[
    dict[tuple[str, ...], PLFSRecord],
    dict[tuple[str, ...], list[PLFSRecord]],
    dict[tuple[str, ...], list[PLFSRecord]],
]:
    full_index: dict[tuple[str, ...], PLFSRecord] = {}
    duplicates: dict[tuple[str, ...], list[PLFSRecord]] = defaultdict(list)
    core_index: dict[tuple[str, ...], list[PLFSRecord]] = defaultdict(list)

    for rec in target_records:
        mk = rec.match_key()
        duplicates[mk].append(rec)
        full_index.setdefault(mk, rec)
        core_index[_core_key(rec)].append(rec)

    return full_index, core_index, duplicates


def _lookup_target(
    excel_rec: PLFSRecord,
    full_index: dict[tuple[str, ...], PLFSRecord],
    core_index: dict[tuple[str, ...], list[PLFSRecord]],
) -> PLFSRecord | None:
    exact = full_index.get(excel_rec.match_key())
    if exact is not None:
        return exact

    candidates = core_index.get(_core_key(excel_rec), [])
    if not candidates:
        return None

    # Narrow by weekly_status when Excel explicitly provides it (e.g. CWS vs PS+SS).
    if excel_rec.weekly_status:
        ws_norm = norm_text(excel_rec.weekly_status)
        ws_matches = [c for c in candidates if norm_text(c.weekly_status) == ws_norm]
        if ws_matches:
            candidates = ws_matches

    overall = [
        c
        for c in candidates
        if not c.religion and not c.social_group and not c.education
    ]
    if overall:
        return overall[0]
    return candidates[0]


def _make_issue(
    issue_type: IssueType,
    sheet_name: str,
    rec: PLFSRecord,
    target_value: Optional[float] = None,
    mcp_value: Optional[float] = None,
    diff: Optional[float] = None,
    message: str = "",
) -> ValidationIssue:
    return ValidationIssue(
        issue_type=issue_type,
        sheet_name=sheet_name,
        source_ref=rec.source_ref,
        year=rec.year,
        month=rec.month,
        quarter=rec.quarter,
        state=rec.state,
        sector=rec.sector,
        age_group=rec.age_group,
        gender=rec.gender,
        excel_value=rec.value,
        target_value=target_value,
        mcp_value=mcp_value,
        diff=diff,
        message=message,
    )


SWAP_DIMENSION_EXTRACTORS: dict[str, tuple[Callable[[PLFSRecord], str], Callable[[PLFSRecord], str]]] = {
    "state": (lambda r: norm_state(r.state), lambda r: r.state),
    "sector": (lambda r: norm_text(r.sector), lambda r: r.sector),
    "gender": (lambda r: norm_text(r.gender), lambda r: r.gender),
    "age_group": (lambda r: norm_text(r.age_group), lambda r: r.age_group),
}


def _key_excluding_dimension(rec: PLFSRecord, dimension: str) -> tuple[str, ...]:
    parts = {
        "frequency": norm_text(rec.frequency),
        "year": norm_text(rec.year),
        "month": norm_text(rec.month),
        "quarter": norm_text(rec.quarter),
        "state": norm_state(rec.state),
        "sector": norm_text(rec.sector),
        "age_group": norm_text(rec.age_group),
        "gender": norm_text(rec.gender),
        "weekly_status": norm_text(rec.weekly_status),
        "religion": norm_text(rec.religion),
        "social_group": norm_text(rec.social_group),
        "education": norm_text(rec.education),
    }
    return tuple(v for k, v in parts.items() if k != dimension)


def detect_dimension_swaps(
    dimension: str,
    excel_records: list[PLFSRecord],
    target_records: list[PLFSRecord],
    mismatched_labels: set[str],
    tolerance: float,
    min_points: int = 3,
    min_confidence: float = 0.75,
) -> list[DimensionSwapSuspect]:
    """Detect whether mismatched labels for a dimension match another label's values in target."""
    if not mismatched_labels or dimension not in SWAP_DIMENSION_EXTRACTORS:
        return []

    norm_fn, raw_fn = SWAP_DIMENSION_EXTRACTORS[dimension]
    by_target: dict[str, dict[tuple[str, ...], float]] = defaultdict(dict)
    target_display: dict[str, str] = {}

    for rec in target_records:
        if rec.value is None:
            continue
        lbl = norm_fn(rec)
        if not lbl:
            continue
        target_display.setdefault(lbl, raw_fn(rec))
        by_target[lbl][_key_excluding_dimension(rec, dimension)] = rec.value

    by_excel: dict[str, list[PLFSRecord]] = defaultdict(list)
    excel_display: dict[str, str] = {}
    for rec in excel_records:
        lbl = norm_fn(rec)
        if lbl in mismatched_labels and rec.value is not None:
            excel_display.setdefault(lbl, raw_fn(rec))
            by_excel[lbl].append(rec)

    suspects: list[DimensionSwapSuspect] = []
    for ex_lbl, ex_recs in by_excel.items():
        best_target: Optional[str] = None
        best_matched = 0
        best_compared = 0
        best_conf = 0.0

        for tgt_lbl, tgt_map in by_target.items():
            if tgt_lbl == ex_lbl:
                continue
            compared = 0
            matched = 0
            for rec in ex_recs:
                k = _key_excluding_dimension(rec, dimension)
                if k in tgt_map:
                    compared += 1
                    if abs(rec.value - tgt_map[k]) <= tolerance + 1e-9:  # type: ignore[operator]
                        matched += 1
            if compared >= min_points:
                conf = matched / compared
                if conf >= min_confidence and (
                    conf > best_conf or (conf == best_conf and matched > best_matched)
                ):
                    best_target = target_display[tgt_lbl]
                    best_matched = matched
                    best_compared = compared
                    best_conf = conf

        if best_target is not None:
            suspects.append(
                DimensionSwapSuspect(
                    dimension=dimension,
                    excel_label=excel_display[ex_lbl],
                    suspected_target_label=best_target,
                    compared_points=best_compared,
                    matched_in_suspected=best_matched,
                    confidence=round(best_conf, 4),
                )
            )

    return suspects


def validate_sheet(
    sheet: ParsedSheet,
    target_records: list[PLFSRecord],
    target_source: str,
    tolerance: float = 0.1,
    sample_limit: int = 15,
    check_reverse: bool = True,
    mcp_records: Optional[list[PLFSRecord]] = None,
) -> SheetValidationReport:
    """Validate Excel sheet bidirectionally against target records (and optional MCP baseline)."""
    full_index, core_index, dup_map = _build_target_index(target_records)
    mcp_full, mcp_core, _ = _build_target_index(mcp_records or [])

    report = SheetValidationReport(
        file_path=sheet.file_path,
        sheet_name=sheet.sheet_name,
        statement_title=sheet.statement_title,
        indicator_code=sheet.indicator_code,
        frequency_code=sheet.frequency_code,
        target_source=target_source,
        tolerance=tolerance,
    )

    mismatched_by_dim: dict[str, set[str]] = defaultdict(set)
    states_seen: dict[str, None] = {}
    years_seen: dict[str, None] = {}
    active_scopes: set[tuple[str, ...]] = set()
    matched_target_keys: set[tuple[str, ...]] = set()

    has_rel = any(r.religion for r in sheet.records)
    has_soc = any(r.social_group for r in sheet.records)
    has_edu = any(r.education for r in sheet.records)
    excel_weekly_statuses = {norm_text(r.weekly_status) for r in sheet.records if r.weekly_status}

    for ex_rec in sheet.records:
        if ex_rec.state:
            states_seen[ex_rec.state] = None
        if ex_rec.year:
            years_seen[ex_rec.year] = None
        active_scopes.add(_scope_key(ex_rec))

        tgt_rec = _lookup_target(ex_rec, full_index, core_index)
        if tgt_rec is not None:
            matched_target_keys.add(tgt_rec.match_key())

        if ex_rec.is_suppressed:
            report.total_cells_checked += 1
            if tgt_rec is not None and tgt_rec.value is not None:
                report.suppressed_mismatches += 1
                report.issues.append(
                    _make_issue(
                        IssueType.SUPPRESSED_MISMATCH,
                        sheet.sheet_name,
                        ex_rec,
                        target_value=tgt_rec.value,
                        message=(
                            f"Excel shows suppressed marker '{ex_rec.raw_value}' "
                            f"but target has numeric value {tgt_rec.value}."
                        ),
                    )
                )
            else:
                report.exact_matches += 1
            continue

        if ex_rec.value is None:
            continue

        report.total_cells_checked += 1

        if tgt_rec is None or tgt_rec.value is None:
            report.missing_in_target += 1
            mcp_rec = _lookup_target(ex_rec, mcp_full, mcp_core) if mcp_records is not None else None
            report.issues.append(
                _make_issue(
                    IssueType.MISSING_IN_TARGET,
                    sheet.sheet_name,
                    ex_rec,
                    mcp_value=mcp_rec.value if mcp_rec else None,
                    message="No matching record found in target dataset.",
                )
            )
            continue

        diff = abs(ex_rec.value - tgt_rec.value)
        mcp_rec = _lookup_target(ex_rec, mcp_full, mcp_core) if mcp_records is not None else None
        mcp_val = mcp_rec.value if mcp_rec else None

        if diff <= 1e-6:
            report.exact_matches += 1
            if len(report.sample_matches) < sample_limit:
                report.sample_matches.append(
                    _make_issue(
                        IssueType.MATCH,
                        sheet.sheet_name,
                        ex_rec,
                        target_value=tgt_rec.value,
                        mcp_value=mcp_val,
                        diff=0.0,
                        message="Exact match",
                    )
                )
        elif diff <= tolerance + 1e-9:
            report.within_tolerance += 1
            if len(report.sample_matches) < sample_limit:
                report.sample_matches.append(
                    _make_issue(
                        IssueType.MATCH,
                        sheet.sheet_name,
                        ex_rec,
                        target_value=tgt_rec.value,
                        mcp_value=mcp_val,
                        diff=round(diff, 4),
                        message=f"Matched within tolerance (±{tolerance})",
                    )
                )
        else:
            report.mismatches += 1
            for dim, (norm_fn, _) in SWAP_DIMENSION_EXTRACTORS.items():
                lbl = norm_fn(ex_rec)
                if lbl:
                    mismatched_by_dim[dim].add(lbl)

            is_three_way_sql_bug = (
                mcp_val is not None and abs(ex_rec.value - mcp_val) <= tolerance + 1e-9
            )
            issue_type = (
                IssueType.THREE_WAY_SQL_MISMATCH if is_three_way_sql_bug else IssueType.MISMATCH
            )
            msg = (
                f"Confirmed SQL/ETL bug (Excel & MCP agree at {ex_rec.value}, SQL={tgt_rec.value})"
                if is_three_way_sql_bug
                else f"Value mismatch beyond tolerance ({tolerance}): Excel={ex_rec.value} vs Target={tgt_rec.value}"
            )
            report.issues.append(
                _make_issue(
                    issue_type,
                    sheet.sheet_name,
                    ex_rec,
                    target_value=tgt_rec.value,
                    mcp_value=mcp_val,
                    diff=round(diff, 4),
                    message=msg,
                )
            )

    # Duplicate key detection inside the active scopes of the target dataset.
    for mk, recs in dup_map.items():
        if len(recs) > 1 and _scope_key(recs[0]) in active_scopes:
            report.duplicates_in_target += len(recs) - 1
            report.issues.append(
                _make_issue(
                    IssueType.DUPLICATE_IN_TARGET,
                    sheet.sheet_name,
                    recs[0],
                    target_value=recs[0].value,
                    message=f"Duplicate key in target dataset ({len(recs)} rows for same dimensions).",
                )
            )

    # Reverse completeness check: detect extra target rows within Excel's exact scopes.
    if check_reverse and active_scopes:
        for tgt_rec in target_records:
            if tgt_rec.value is None:
                continue
            if _scope_key(tgt_rec) not in active_scopes:
                continue
            if not has_rel and tgt_rec.religion:
                continue
            if not has_soc and tgt_rec.social_group:
                continue
            if not has_edu and tgt_rec.education:
                continue
            if excel_weekly_statuses and norm_text(tgt_rec.weekly_status) not in excel_weekly_statuses:
                continue
            if tgt_rec.match_key() not in matched_target_keys:
                report.extra_in_target += 1
                report.issues.append(
                    ValidationIssue(
                        issue_type=IssueType.EXTRA_IN_TARGET,
                        sheet_name=sheet.sheet_name,
                        source_ref=tgt_rec.source_ref,
                        year=tgt_rec.year,
                        month=tgt_rec.month,
                        quarter=tgt_rec.quarter,
                        state=tgt_rec.state,
                        sector=tgt_rec.sector,
                        age_group=tgt_rec.age_group,
                        gender=tgt_rec.gender,
                        target_value=tgt_rec.value,
                        message="Extra record present in target dataset within Excel scope but missing in Excel.",
                    )
                )

    report.states_checked = list(states_seen.keys())
    report.years_checked = list(years_seen.keys())

    # Run swap detection across state, sector, gender, and age_group.
    for dim in ("state", "sector", "gender", "age_group"):
        if mismatched_by_dim[dim]:
            report.swap_suspects.extend(
                detect_dimension_swaps(
                    dimension=dim,
                    excel_records=sheet.records,
                    target_records=target_records,
                    mismatched_labels=mismatched_by_dim[dim],
                    tolerance=tolerance,
                )
            )

    return report
