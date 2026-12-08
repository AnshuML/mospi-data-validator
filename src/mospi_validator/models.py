"""Canonical data models and normalization helpers for PLFS validation."""

from __future__ import annotations

import re
from enum import Enum
from typing import Optional

from pydantic import BaseModel, Field


def norm_text(value: str | None) -> str:
    """Normalize labels for case- and whitespace-insensitive matching."""
    if value is None:
        return ""
    text = str(value).strip().lower()
    text = re.sub(r"\s*\+\s*", " + ", text)
    text = re.sub(r"\s+", " ", text)
    return text


def norm_state(value: str | None) -> str:
    """Normalize state/UT names (e.g. 'All India', 'NCT of Delhi', '&' vs 'and')."""
    text = norm_text(value)
    if not text:
        return "all india"
    text = text.replace("&", " and ")
    text = re.sub(r"\s+", " ", text).strip()
    return text


class IssueType(str, Enum):
    MATCH = "MATCH"
    MISMATCH = "MISMATCH"
    MISSING_IN_TARGET = "MISSING_IN_TARGET"
    EXTRA_IN_TARGET = "EXTRA_IN_TARGET"
    DUPLICATE_IN_TARGET = "DUPLICATE_IN_TARGET"
    SUPPRESSED_MISMATCH = "SUPPRESSED_MISMATCH"
    THREE_WAY_SQL_MISMATCH = "THREE_WAY_SQL_MISMATCH"
    PARSE_ERROR = "PARSE_ERROR"


class PLFSRecord(BaseModel):
    """Normalized statistical observation across Excel, MCP/API, and SQL sources."""

    indicator: str = "WPR"
    frequency: str = "Monthly"  # Monthly | Quarterly | Annually
    year: str = ""
    month: str = ""
    quarter: str = ""
    state: str = "All India"
    sector: str = ""
    age_group: str = ""
    gender: str = ""
    weekly_status: str = ""
    religion: str = ""
    social_group: str = ""
    education: str = ""
    value: Optional[float] = None
    is_suppressed: bool = False
    raw_value: str = ""
    source_ref: str = ""

    def match_key(self) -> tuple[str, ...]:
        """Return canonical composite key across core PLFS dimensions."""
        return (
            norm_text(self.frequency),
            norm_text(self.year),
            norm_text(self.month),
            norm_text(self.quarter),
            norm_state(self.state),
            norm_text(self.sector),
            norm_text(self.age_group),
            norm_text(self.gender),
            norm_text(self.weekly_status),
            norm_text(self.religion),
            norm_text(self.social_group),
            norm_text(self.education),
        )


class DimensionSwapSuspect(BaseModel):
    """Detected likely code shuffle (state, sector, gender, or age_group)."""

    dimension: str = "state"
    excel_label: str
    suspected_target_label: str
    compared_points: int
    matched_in_suspected: int
    confidence: float


class ValidationIssue(BaseModel):
    """Single cell/row discrepancy discovered during validation."""

    issue_type: IssueType
    sheet_name: str
    source_ref: str
    year: str = ""
    month: str = ""
    quarter: str = ""
    state: str = ""
    sector: str = ""
    age_group: str = ""
    gender: str = ""
    excel_value: Optional[float] = None
    target_value: Optional[float] = None
    mcp_value: Optional[float] = None
    diff: Optional[float] = None
    message: str = ""


class SheetValidationReport(BaseModel):
    """Validation summary for one Excel worksheet."""

    file_path: str
    sheet_name: str
    statement_title: str = ""
    indicator_code: Optional[int] = None
    frequency_code: Optional[int] = None
    target_source: str = ""
    tolerance: float = 0.1
    total_cells_checked: int = 0
    exact_matches: int = 0
    within_tolerance: int = 0
    mismatches: int = 0
    missing_in_target: int = 0
    extra_in_target: int = 0
    duplicates_in_target: int = 0
    suppressed_mismatches: int = 0
    states_checked: list[str] = Field(default_factory=list)
    years_checked: list[str] = Field(default_factory=list)
    sample_matches: list[ValidationIssue] = Field(default_factory=list)
    issues: list[ValidationIssue] = Field(default_factory=list)
    swap_suspects: list[DimensionSwapSuspect] = Field(default_factory=list)

    @property
    def passed(self) -> bool:
        return (
            self.total_cells_checked > 0
            and self.mismatches == 0
            and self.missing_in_target == 0
            and self.extra_in_target == 0
            and self.duplicates_in_target == 0
            and self.suppressed_mismatches == 0
        )

    @property
    def match_rate(self) -> float:
        if self.total_cells_checked == 0:
            return 0.0
        return ((self.exact_matches + self.within_tolerance) / self.total_cells_checked) * 100.0


class BatchValidationReport(BaseModel):
    """Aggregated validation results across one or more Excel workbooks."""

    tolerance: float
    target_source: str
    sheets: list[SheetValidationReport] = Field(default_factory=list)

    @property
    def total_files(self) -> int:
        return len({s.file_path for s in self.sheets})

    @property
    def total_cells(self) -> int:
        return sum(s.total_cells_checked for s in self.sheets)

    @property
    def total_mismatches(self) -> int:
        return sum(s.mismatches for s in self.sheets)

    @property
    def total_missing(self) -> int:
        return sum(s.missing_in_target for s in self.sheets)

    @property
    def total_extra(self) -> int:
        return sum(s.extra_in_target for s in self.sheets)

    @property
    def total_duplicates(self) -> int:
        return sum(s.duplicates_in_target for s in self.sheets)
