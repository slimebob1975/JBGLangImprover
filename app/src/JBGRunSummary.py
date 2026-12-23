"""
Samlad sammanfattning av en körning.

RunSummary är datakällan för diagnostikfilen <fil>_run_summary.json och,
i en senare fas, för avsnittet "Om klarspråkningen" i resultatdokumentet.
"""

from __future__ import annotations

import json
from dataclasses import dataclass, field, asdict
from datetime import datetime, timezone
from typing import Any, Optional, TYPE_CHECKING

try:
    from app.src.JBGReviewOutcome import build_review_details
except ModuleNotFoundError:
    from JBGReviewOutcome import build_review_details

if TYPE_CHECKING:
    from app.src.JBGReviewFailures import ReviewFailure


@dataclass
class SuggestionCounts:
    raw: int = 0                 # objekt som modellen returnerade (efter dubblettrensning)
    validated: int = 0           # godkända av schema- och matchningskontroll
    accepted: int = 0            # godkända av kvalitetsfiltret
    planned: int = 0             # ändringsplaner som kunde byggas
    applied: int = 0             # faktiskt renderade i dokumentet
    failed: int = 0              # planer som inte kunde renderas
    comments_applied: int = 0
    planning_skipped: int = 0    # accepted proposals that could not become plans


@dataclass
class RunSummary:
    input_filename: str
    model: str
    docx_mode: str
    temperature: Optional[float] = None
    include_motivations: bool = False
    include_about_section: bool = True
    compute_readability: bool = True
    global_review: bool = False
    prompt_customized: Optional[bool] = None   # None = okänt (t.ex. CLI-körning)
    # Trusted server catalog metadata; no raw custom text or user-defined name.
    prompt_id: Optional[str] = None
    prompt_version: Optional[str] = None
    prompt_label: Optional[str] = None
    prompt_policy_version: Optional[str] = None
    # Programversionen som tog fram resultatet (VERSION och build_info.json)
    app_version: Optional[str] = None
    app_commit: Optional[str] = None
    app_environment: Optional[str] = None
    started_at: str = field(default_factory=lambda: _now())
    finished_at: Optional[str] = None
    succeeded: bool = False
    error: Optional[str] = None
    error_code: Optional[str] = None
    failure: Optional[dict[str, Any]] = None
    local_failures: list[dict[str, Any]] = field(default_factory=list)
    local_review: Optional[dict[str, int]] = None
    review_outcome: Optional[str] = None  # complete / partial / failed
    stopped_by: Optional[dict[str, Any]] = None

    local_suggestions: SuggestionCounts = field(default_factory=SuggestionCounts)
    usage: dict[str, Any] = field(default_factory=dict)
    readability: Optional[dict[str, Any]] = None
    word_level_diagnostics: Optional[dict[str, Any]] = None
    proposal_outcomes: Optional[list[dict[str, Any]]] = None
    about_section: Optional[dict[str, Any]] = None
    # Global granskning: parts, raw, accepted, rejected, by_category, errors,
    # comments_applied. None när den globala granskningen inte kördes.
    global_findings: Optional[dict[str, Any]] = None
    # LIX som kommentar vid titeln, när avsnittet Om klarspråkningen inte läggs till
    lix_comment: Optional[dict[str, Any]] = None

    # Selected level controls local prompts; priority is advisory, risk is gated.
    edit_level: Optional[int] = None
    edit_profile: Optional[str] = None
    edit_level_applied: bool = False
    model_assessments: Optional[dict[str, Any]] = None
    quality_guards: Optional[dict[str, Any]] = None
    independent_corrections: Optional[dict[str, Any]] = None

    def finish(self, succeeded: bool, failure: ReviewFailure | None = None) -> None:
        self.finished_at = _now()
        # Legacy succeeded means file delivery succeeded, including partial.
        self.succeeded = succeeded
        if not succeeded:
            self.review_outcome = "failed"
        elif self.review_outcome is None:
            self.review_outcome = "complete"
        self.error = failure.message if failure else None
        self.error_code = failure.code if failure else None
        self.failure = failure.to_dict() if failure else None

    def to_dict(self) -> dict:
        summary = asdict(self)
        summary["review_details"] = build_review_details(summary)
        return summary

    def save(self, path: str) -> str:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(self.to_dict(), f, indent=2, ensure_ascii=False)
        return path


def _now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")
