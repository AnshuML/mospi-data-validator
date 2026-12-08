"""Core validation engine and cross-state swap detector."""

from __future__ import annotations

from collections import defaultdict
from typing import Iterable

from mospi_validator.excel_parser import ParsedSheet
from mospi_validator.models import (
    IssueType,
    PLFSRecord,
    SheetValidationReport,
    StateSwapSuspect,
    ValidationIssue,
    norm_state,
    norm_text,
)


def _key_without_state(rec: PLFSRecord) -> tuple[str, ...]:
    return (
        norm_text(rec.frequency),
        norm_text(rec.year),
        norm_text(rec.month),
        norm_text(rec.quarter),
        norm_text(rec.sector),
        norm_text(rec.age_group),
        norm_text(rec.gender),
        norm_text(rec.weekly_status),
        norm_text(rec.religion),
        norm_text(rec.social_group),
        norm_text(rec.education),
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


def _build_target_index(
    target_records: Iterable[PLFSRecord],
) -> tuple[dict[tuple[str, ...], PLFSRecord], dict[tuple[str, ...], list[PLFSRecord]]]:
    full_index: dict[tuple[str, ...], PLFSRecord] = {}
    core_index: dict[tuple[str, ...], list[PLFSRecord]] = defaultdict(list)

    for rec in target_records:
        full_index[rec.match_key()] = rec
        core_index[_core_key(rec)].append(rec)

    return full_index, core_index


def _lookup_target(
    excel_rec: PLFSRecord,
    full_index: dict[tuple[str, ...], PLFSRecord],
    core_index: dict[tuple[str, ...], list[PLFSRecord]],
) -> PLFSRecord | None:
    exact = full_index.get(excel_rec.match_key())
    if exact is not None:
        return exact

    # Fallback when Excel omits optional breakdown columns (religion, socialGroup, education, weekly_status).
    candidates = core_index.get(_core_key(excel_rec), [])
    if not candidates:
        return None
    if len(candidates) == 1:
        return candidates[0]

    # Prefer rows where optional annual breakdown fields are empty (overall population).
    overall = [
        c
        for c in candidates
        if not c.religion and not c.social_group and not c.education
    ]
    if len(overall) == 1:
        return overall[0]
    if overall:
        return overall[0]
    return candidates[0]


def detect_state_swaps(
    excel_records: list[PLFSRecord],
    target_records: list[PLFSRecord],
    mismatched_states: set[str],
    tolerance: float,
    min_points: int = 3,
    min_confidence: float = 0.7,
) -> list[StateSwapSuspect]:
    """Check if mismatched Excel states match another state's values in target data."""
    if not mismatched_states:
        return []

    by_target_state: dict[str, dict[tuple[str, ...], float]] = defaultdict(dict)
    state_display_names: dict[str, str] = {}

    for rec in target_records:
        if rec.value is None:
            continue
        st_norm = norm_state(rec.state)
        state_display_names.setdefault(st_norm, rec.state)
        by_target_state[st_norm][_key_without_state(rec)] = rec.value

    by_excel_state: dict[str, list[PLFSRecord]] = defaultdict(list)
    excel_display_names: dict[str, str] = {}
    for rec in excel_records:
        st_norm = norm_state(rec.state)
        if st_norm in mismatched_states and rec.value is not None:
            excel_display_names.setdefault(st_norm, rec.state)
            by_excel_state[st_norm].append(rec)

    suspects: list[StateSwapSuspect] = []
    for ex_state_norm, ex_recs in by_excel_state.items():
        best_target: str | None = None
        best_matched = 0
        best_compared = 0
        best_conf = 0.0

        for tgt_state_norm, tgt_map in by_target_state.items():
            if tgt_state_norm == ex_state_norm:
                continue
            compared = 0
            matched = 0
            for rec in ex_recs:
                k = _key_without_state(rec)
                if k in tgt_map:
                    compared += 1
                    if abs(rec.value - tgt_map[k]) <= tolerance + 1e-9:  # type: ignore[operator]
                        matched += 1
            if compared >= min_points:
                conf = matched / compared
                if conf >= min_confidence and (
                    conf > best_conf or (conf == best_conf and matched > best_matched)
                ):
                    best_target = state_display_names[tgt_state_norm]
                    best_matched = matched
                    best_compared = compared
                    best_conf = conf

        if best_target is not None:
            suspects.append(
                StateSwapSuspect(
                    excel_state=excel_display_names[ex_state_norm],
                    suspected_target_state=best_target,
                    compared_points=best_compared,
                    matched_in_suspected_state=best_matched,
                    confidence=round(best_conf, 4),
                )
            )

    return suspects


def _make_issue(
    issue_type: IssueType,
    sheet_name: str,
    ex_rec: PLFSRecord,
    target_value: float | None = None,
    diff: float | None = None,
    message: str = "",
) -> ValidationIssue:
    return ValidationIssue(
        issue_type=issue_type,
        sheet_name=sheet_name,
        source_ref=ex_rec.source_ref,
        year=ex_rec.year,
        month=ex_rec.month,
        quarter=ex_rec.quarter,
        state=ex_rec.state,
        sector=ex_rec.sector,
        age_group=ex_rec.age_group,
        gender=ex_rec.gender,
        excel_value=ex_rec.value,
        target_value=target_value,
        diff=diff,
        message=message,
    )


def validate_sheet(
    sheet: ParsedSheet,
    target_records: list[PLFSRecord],
    target_source: str,
    tolerance: float = 0.1,
    sample_limit: int = 15,
) -> SheetValidationReport:
    """Validate one parsed Excel sheet against target records (MCP, REST API, or SQL)."""
    full_index, core_index = _build_target_index(target_records)
    report = SheetValidationReport(
        file_path=sheet.file_path,
        sheet_name=sheet.sheet_name,
        statement_title=sheet.statement_title,
        indicator_code=sheet.indicator_code,
        frequency_code=sheet.frequency_code,
        target_source=target_source,
        tolerance=tolerance,
    )

    mismatched_states: set[str] = set()
    states_seen: dict[str, None] = {}
    years_seen: dict[str, None] = {}

    for ex_rec in sheet.records:
        if ex_rec.value is None:
            continue
        report.total_cells_checked += 1
        if ex_rec.state:
            states_seen[ex_rec.state] = None
        if ex_rec.year:
            years_seen[ex_rec.year] = None

        tgt_rec = _lookup_target(ex_rec, full_index, core_index)
        if tgt_rec is None or tgt_rec.value is None:
            report.missing_in_target += 1
            report.issues.append(
                _make_issue(
                    IssueType.MISSING_IN_TARGET,
                    sheet.sheet_name,
                    ex_rec,
                    message="No matching record found in target dataset.",
                )
            )
            continue

        diff = abs(ex_rec.value - tgt_rec.value)
        if diff <= 1e-6:
            report.exact_matches += 1
            if len(report.sample_matches) < sample_limit:
                report.sample_matches.append(
                    _make_issue(
                        IssueType.MATCH,
                        sheet.sheet_name,
                        ex_rec,
                        target_value=tgt_rec.value,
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
                        diff=round(diff, 4),
                        message=f"Matched within tolerance (±{tolerance})",
                    )
                )
        else:
            report.mismatches += 1
            mismatched_states.add(norm_state(ex_rec.state))
            report.issues.append(
                _make_issue(
                    IssueType.MISMATCH,
                    sheet.sheet_name,
                    ex_rec,
                    target_value=tgt_rec.value,
                    diff=round(diff, 4),
                    message=(
                        f"Value mismatch beyond tolerance ({tolerance}): "
                        f"Excel={ex_rec.value} vs Target={tgt_rec.value}"
                    ),
                )
            )

    report.states_checked = list(states_seen.keys())
    report.years_checked = list(years_seen.keys())

    if mismatched_states:
        report.swap_suspects = detect_state_swaps(
            excel_records=sheet.records,
            target_records=target_records,
            mismatched_states=mismatched_states,
            tolerance=tolerance,
        )

    return report
