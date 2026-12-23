import json
import openai
import sys
import os
import re
from collections import defaultdict
from difflib import SequenceMatcher
import time
import logging
from dataclasses import asdict, dataclass, field, replace
from typing import Optional, Literal, Any

from concurrent.futures import ThreadPoolExecutor, wait, FIRST_COMPLETED

try:
    from app.src.JBGModelClient import (create_openai_client, max_parallel_model_calls,
                                     ReviewControl, ReviewParts, ReviewSkipped)
    from app.src.JBGReviewFailures import (ReviewFailed, ReviewFailure, as_review_failure,
                                               model_credentials_failure, response_text)
    from app.src.JBGDataRetention import loggable_text
    from app.src.JBGPromptPolicy import compose_cli_prompt, LOCAL_REVIEW_TOKEN_BUDGET
    from app.src.JBGEditLevel import build_local_prompt
    from app.src.JBGModelAssessment import ModelAssessment, parse_assessment, assessment_prompt
    from app.src.JBGQualityGuards import QualityGuards
    from app.src.JBGIndependentCorrections import independent_corrections
    from app.src.JBGTextAnchors import locate_span, unique_exact_span, unique_normalized_span
except ModuleNotFoundError:
    from JBGModelClient import (create_openai_client, max_parallel_model_calls,
                                     ReviewControl, ReviewParts, ReviewSkipped)
    from JBGReviewFailures import (ReviewFailed, ReviewFailure, as_review_failure,
                                               model_credentials_failure, response_text)
    from JBGDataRetention import loggable_text
    from JBGPromptPolicy import compose_cli_prompt, LOCAL_REVIEW_TOKEN_BUDGET
    from JBGEditLevel import build_local_prompt
    from JBGModelAssessment import ModelAssessment, parse_assessment, assessment_prompt
    from JBGQualityGuards import QualityGuards
    from JBGIndependentCorrections import independent_corrections
    from JBGTextAnchors import locate_span, unique_exact_span, unique_normalized_span

MAX_TOKEN_PER_CALL = LOCAL_REVIEW_TOKEN_BUDGET

# Elementtyper som aldrig granskas lokalt: platshållare för automatiskt
# genererat innehåll (innehållsförteckningar m.m.), som Word skriver över.
NON_REVIEWABLE_TYPES = {"generated"}


# ============================================================================
# Datamodeller
# ============================================================================

@dataclass
class SuggestedChange:
    element_type: str
    element_id: str
    footnote_id: Optional[str]
    old: str
    new: str
    motivation: Optional[str]
    match_status: Literal["exact", "normalized", "rejected"]
    safe_to_apply: bool = True
    safety_reason: Optional[str] = None
    model_assessment: Optional[ModelAssessment] = None
    assessment_status: str = "missing"


@dataclass
class SuggestionIssue:
    severity: Literal["warning", "error"]
    code: str
    message: str


@dataclass
class FilteredSuggestion:
    suggestion: SuggestedChange
    accepted: bool
    issues: list[SuggestionIssue] = field(default_factory=list)


# ============================================================================
# Kvalitetsfilter
# ============================================================================

class SuggestionQualityFilter:
    TODO_PATTERNS = [
        r"\bTODO\b",
        r"\bFIXME\b",
        r"\bTK\b",
        r"\bXXX\b",
    ]

    def __init__(
        self,
        logger,
        max_relative_growth=2.5,
        max_absolute_growth=220,
        max_old_length_for_locality_warning=350,
        max_sentence_count_warning=3,
        reject_todo_transformations=True,
        reject_large_functional_rewrites=True,
    ):
        self.logger = logger
        self.max_relative_growth = max_relative_growth
        self.max_absolute_growth = max_absolute_growth
        self.max_old_length_for_locality_warning = max_old_length_for_locality_warning
        self.max_sentence_count_warning = max_sentence_count_warning
        self.reject_todo_transformations = reject_todo_transformations
        self.reject_large_functional_rewrites = reject_large_functional_rewrites

    def filter(
        self,
        suggestions: list[SuggestedChange]
    ) -> tuple[list[SuggestedChange], list[FilteredSuggestion]]:
        accepted: list[SuggestedChange] = []
        reviewed: list[FilteredSuggestion] = []

        for suggestion in suggestions:
            result = self._review_single(suggestion)
            reviewed.append(result)

            if result.accepted:
                accepted.append(suggestion)
            else:
                self.logger.warning(
                    f"Rejected suggestion [{self._target_label(suggestion)}]: "
                    f"{'; '.join(issue.code for issue in result.issues if issue.severity == 'error')}"
                )

        return accepted, reviewed

    def _review_single(self, suggestion: SuggestedChange) -> FilteredSuggestion:
        issues: list[SuggestionIssue] = []

        self._check_internal_note_patterns(suggestion, issues)
        self._check_length_growth(suggestion, issues)
        self._check_locality(suggestion, issues)
        self._check_sentence_expansion(suggestion, issues)
        self._check_semantic_shift_markers(suggestion, issues)
        self._check_typography_consistency(suggestion, issues)
        self._check_element_specific_risk(suggestion, issues)

        accepted = not any(issue.severity == "error" for issue in issues)
        return FilteredSuggestion(
            suggestion=suggestion,
            accepted=accepted,
            issues=issues,
        )

    def _check_internal_note_patterns(self, s: SuggestedChange, issues: list[SuggestionIssue]):
        old = s.old or ""
        new = s.new

        for pattern in self.TODO_PATTERNS:
            if re.search(pattern, old, flags=re.IGNORECASE):
                issues.append(SuggestionIssue(
                    severity="error" if self.reject_todo_transformations else "warning",
                    code="internal_note_rewrite",
                    message="Förslaget verkar skriva om en intern arbetsnotering eller TODO-markör."
                ))
                break

        if not old:
            issues.append(SuggestionIssue(
                severity="error",
                code="empty_old",
                message="Old är tom."
            ))

        if new is None:
            issues.append(SuggestionIssue(
                severity="error",
                code="missing_new",
                message="New saknas."
            ))

    def _check_length_growth(self, s: SuggestedChange, issues: list[SuggestionIssue]):
        old_len = len(s.old.strip())
        new_len = len((s.new or "").strip())

        if old_len == 0:
            issues.append(SuggestionIssue(
                severity="error",
                code="zero_old_length",
                message="Old är tom."
            ))
            return

        relative_growth = new_len / max(old_len, 1)
        absolute_growth = new_len - old_len

        if relative_growth > self.max_relative_growth and absolute_growth > self.max_absolute_growth:
            issues.append(SuggestionIssue(
                severity="error" if self.reject_large_functional_rewrites else "warning",
                code="oversized_rewrite",
                message=(
                    f"Omskrivningen är mycket större än originalet "
                    f"(old={old_len}, new={new_len}, ratio={relative_growth:.2f})."
                )
            ))

    def _check_locality(self, s: SuggestedChange, issues: list[SuggestionIssue]):
        old_len = len(s.old.strip())
        if old_len > self.max_old_length_for_locality_warning:
            issues.append(SuggestionIssue(
                severity="warning",
                code="weak_locality",
                message=f"Old är långt ({old_len} tecken), vilket tyder på svag lokalitet."
            ))

    def _check_sentence_expansion(self, s: SuggestedChange, issues: list[SuggestionIssue]):
        old_sentences = self._sentence_count(s.old)
        new_sentences = self._sentence_count(s.new or "")

        if old_sentences >= self.max_sentence_count_warning or new_sentences >= self.max_sentence_count_warning:
            issues.append(SuggestionIssue(
                severity="warning",
                code="multi_sentence_rewrite",
                message=(
                    f"Förslaget omfattar flera meningar "
                    f"(old={old_sentences}, new={new_sentences})."
                )
            ))

    def _check_semantic_shift_markers(self, s: SuggestedChange, issues: list[SuggestionIssue]):
        old = s.old.lower()
        new = (s.new or "").lower()

        functional_shift_patterns = [
            (r"\btodo\b", r"\bta fram\b"),
            (r"\btodo\b", r"\bmed hjälp av\b"),
            (r"\butkast\b", r"\bfärdig\b"),
            (r"\barbetsanteckning\b", r"\bformell\b"),
        ]

        for old_pat, new_pat in functional_shift_patterns:
            if re.search(old_pat, old) and re.search(new_pat, new):
                issues.append(SuggestionIssue(
                    severity="error" if self.reject_large_functional_rewrites else "warning",
                    code="functional_shift",
                    message="Förslaget verkar ändra textens funktion, inte bara språket."
                ))
                break

        style_shift_pairs = [
            ("kvantifiera", "mäta"),
            ("kan antas", "bedöms"),
            ("siffran", "talet"),
        ]

        for a, b in style_shift_pairs:
            if a in old and b in new:
                issues.append(SuggestionIssue(
                    severity="warning",
                    code="stylistic_rewrite",
                    message=f"Stilistiskt byte ({a} → {b}), inte bara ren språkfelrättning."
                ))
                break

    def _check_typography_consistency(self, s: SuggestedChange, issues: list[SuggestionIssue]):
        old_has_typographic_quotes = any(ch in s.old for ch in ["”", "“", "’", "‘"])
        new_has_ascii_quotes = '"' in (s.new or "") or "'" in (s.new or "")

        if old_has_typographic_quotes and new_has_ascii_quotes:
            issues.append(SuggestionIssue(
                severity="warning",
                code="quote_style_shift",
                message="Förslaget byter från typografiska till raka citattecken."
            ))

    def _check_element_specific_risk(self, s: SuggestedChange, issues: list[SuggestionIssue]):
        element_type = s.element_type or ""
        old_len = len(s.old.strip())
        new_len = len((s.new or "").strip())

        if element_type in {"footnote", "table_cell", "textbox", "header", "footer"}:
            if new_len - old_len > 120:
                issues.append(SuggestionIssue(
                    severity="warning",
                    code="sensitive_element_growth",
                    message=f"Texten blir märkbart längre i känsligt element ({element_type})."
                ))

    def _sentence_count(self, text: str) -> int:
        text = text.strip()
        if not text:
            return 0
        parts = re.split(r"(?<=[.!?])\s+|\n+", text)
        parts = [p for p in parts if p.strip()]
        return len(parts)

    def _target_label(self, s: SuggestedChange) -> str:
        return f"{s.element_type}:{s.element_id}"


# ============================================================================
# Suggestor
# ============================================================================

class JBGLangImprovSuggestorAI:
    """
    Version med:
    - robust JSON-parse
    - schema-validering
    - matchningskontroll mot källstrukturen
    - kvalitetsfilter
    - filterrapport
    - minimering av ändringsspann
    - generell säkerhetsrensning av suggestions före planner
    - skydd mot överlapp med efterföljande kontext i elementtexten
    """

    WORD_CHAR_RE = re.compile(r"[\wÅÄÖåäöÀ-ÖØ-öø-ÿ-]", re.UNICODE)

    def __init__(
        self,
        api_key,
        model,
        prompt_policy,
        temperature,
        logger,
        progress_callback=None,
        strict_validation=True,
        allow_normalized_matches=True,
        quality_filter=None,
        usage_tracker=None,
        usage_phase="local",
        assess_changes=False,
        review_control=None,
    ):
        self.api_key = api_key
        self.model = model
        self.assess_changes = assess_changes
        self.policy_prompt = prompt_policy + assessment_prompt() if assess_changes else prompt_policy
        self.temperature = temperature
        self.logger = logger
        self.progress_callback = progress_callback

        self.strict_validation = strict_validation
        self.allow_normalized_matches = allow_normalized_matches

        self.file_path = None
        self.json_structured_document = None
        self.json_suggestions = None

        self.validated_suggestions: list[SuggestedChange] = []
        self.filtered_review: list[FilteredSuggestion] = []
        self.review_failures: list[ReviewFailure] = []
        self._owns_review_control = review_control is None
        self.review_control = review_control if review_control is not None else ReviewControl()
        self.review_parts = ReviewParts()

        self.quality_filter = quality_filter or SuggestionQualityFilter(logger=self.logger)

        # Valfri tokenräkning (UsageTracker). None = ingen räkning.
        self.usage_tracker = usage_tracker
        self.usage_phase = usage_phase

    def _report(self, message: str):
        self.logger.info(message)
        if self.progress_callback is not None:
            try:
                self.progress_callback(message)
            except Exception:
                self.logger.warning("Progress callback failed in JBGLangImprovSuggestorAI")

    def load_structure(self, filepath):
        self.file_path = filepath
        with open(filepath, "r", encoding="utf-8") as f:
            self.json_structured_document = json.load(f)

        if not self.json_structured_document:
            raise ValueError(f"Could not load JSON document from {filepath}")

        # Den lokala granskningen ser bara element som ska granskas, och inte
        # extraktorns lista över uteslutna id (den behövs inte av modellen).
        document = self.json_structured_document
        if isinstance(document, dict):
            document.pop("excluded", None)
            if isinstance(document.get("elements"), list):
                document["elements"] = [
                    e for e in document["elements"]
                    if not (isinstance(e, dict) and e.get("type") in NON_REVIEWABLE_TYPES)
                ]

    def save_as_json(self, output_path=None, use_validated=True):
        # Generera bara om granskningen aldrig har körts. Ett tomt resultat är
        # ett giltigt resultat; att köra om vid noll förslag dubblerade tidigare
        # både tid och tokenkostnad.
        if use_validated:
            if self.json_suggestions is None:
                self.suggest_changes_token_aware_batching()
            payload = [self._suggested_change_to_output_dict(s) for s in self.validated_suggestions]
        else:
            if self.json_suggestions is None:
                self.suggest_changes_token_aware_batching()
            payload = self.json_suggestions

        if not output_path:
            output_path = self.file_path + "_suggestions.json"

        try:
            with open(output_path, "w", encoding="utf-8") as f:
                json.dump(payload, f, indent=2, ensure_ascii=False)
            return output_path
        except Exception:
            self.logger.error("Error saving suggestions JSON")
            return None

    def save_filter_report(self, output_path=None):
        if output_path is None:
            output_path = self.file_path + "_suggestion_filter_report.json"

        payload = []
        for row in self.filtered_review:
            payload.append({
                "accepted": row.accepted,
                "suggestion": self._suggested_change_to_output_dict(row.suggestion),
                "issues": [
                    {
                        "severity": issue.severity,
                        "code": issue.code,
                        "message": issue.message,
                    }
                    for issue in row.issues
                ],
            })

        with open(output_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, indent=2, ensure_ascii=False)

        return output_path

    def _create_review_client(self):
        failure = model_credentials_failure(self.api_key, self.model, "local")
        if failure is not None:
            self.review_failures.append(failure)
            self.review_control.stop_on(failure)
            self.review_parts.skip_pending()
            failure.log(self.logger)
            raise ReviewFailed(failure)
        try:
            return create_openai_client(self.api_key)
        except Exception as exc:
            failure = as_review_failure(exc, "local", "client")
            self.review_failures.append(failure)
            self.review_control.stop_on(failure)
            self.review_parts.skip_pending()
            failure.log(self.logger)
            raise ReviewFailed(failure) from None

    def _reset_review(self):
        if self._owns_review_control:
            self.review_control = ReviewControl()
        self.review_parts = ReviewParts()
        self.review_failures = []
        self.json_suggestions = None
        self.validated_suggestions = []
        self.filtered_review = []

    def suggest_changes(self):
        self._ensure_structure_loaded()
        self._reset_review()
        self.logger.info("Prompt policy loaded (content omitted)")

        payload = self._reviewable_payload(self.json_structured_document.get("elements", []))
        if not payload:
            self.json_suggestions = []
            return
        self.review_parts = ReviewParts({1})
        if self.review_control.stopped_by is not None:
            self.review_parts.skip_pending()
            raise ReviewFailed(self.review_control.stopped_by)
        client = self._create_review_client()
        messages = [
            {"role": "system", "content": self.policy_prompt},
            {
                "role": "user",
                "content": f"Här är det dokument som ska granskas: {json.dumps(self._reviewable_payload(self.json_structured_document.get('elements', [])), ensure_ascii=False)}."
            },
        ]

        try:
            raw_text = self._call_model(client, messages, part=1)
        except ReviewSkipped as exc:
            self.review_parts.mark(1, "skipped")
            raise ReviewFailed(exc.failure) from None
        except Exception as exc:
            self.review_parts.mark(1, "failed")
            failure = as_review_failure(exc, "local", "request", 1)
            self.review_failures.append(failure)
            failure.log(self.logger)
            raise ReviewFailed(failure) from None
        try:
            parsed = self._parse_model_response(raw_text)
            validated = self._postprocess_suggestions(parsed)

            accepted, reviewed = self._filter_with_quality_guards(validated)

            self.json_suggestions = parsed
            self.validated_suggestions = accepted
            self.filtered_review = reviewed
            self.review_parts.mark(1, "completed")

        except Exception as exc:
            self.review_parts.mark(1, "failed")
            failure = as_review_failure(exc, "local", "response", 1)
            self.review_failures.append(failure)
            failure.log(self.logger)
            raise ReviewFailed(failure) from None

    def suggest_changes_token_aware_batching(self, max_tokens_per_call=MAX_TOKEN_PER_CALL):
        self._ensure_structure_loaded()
        self._reset_review()
        self._report("Promptpolicyn laddad. Förbereder API-anrop...")

        system_msg = {"role": "system", "content": self.policy_prompt}
        structure = self.json_structured_document

        if structure["type"] != "docx":
            raise ValueError("Unsupported document type. Only docx is supported.")

        elements = structure["elements"]
        chunks = self._chunk_elements(elements, max_tokens_per_call=max_tokens_per_call)
        num_chunks = len(chunks)
        self.review_parts = ReviewParts({
            i for i, chunk in enumerate(chunks, 1) if any((e.get("text") or "").strip() for e in chunk)
        })
        if not self.review_parts.planned:
            self.json_suggestions = []
            self._report("Inga textdelar behöver lokal språkgranskning.")
            return
        if self.review_control.stopped_by is not None:
            self.review_parts.skip_pending()
            self.json_suggestions = []
            return
        client = self._create_review_client()

        self._report(
            "Skickar dokumentet till språkmodellen i ett anrop."
            if num_chunks == 1 else
            f"Skickar dokumentet till språkmodellen i {num_chunks} anrop."
        )

        all_raw_suggestions: list[dict[str, Any]] = []
        all_validated: list[SuggestedChange] = []

        # 1. Run a bounded rolling set of futures, with shared admission and
        #    interruptible retries in JBGModelClient.
        raw_texts = self._call_model_for_chunks(client, system_msg, chunks)

        # 2. Svaren tolkas och valideras i delarnas ordning, i samma tråd som
        #    tidigare, så att förslagen kommer i samma ordning som vid anrop i följd.
        for i, raw_text in enumerate(raw_texts, start=1):
            if i not in self.review_parts.planned:
                continue   # empty chunks do not count as successful API reviews
            if raw_text is None:
                if i not in self.review_parts.outcomes:
                    self.review_parts.mark(i, "failed")
                    self.review_failures.append(ReviewFailure("model_response_invalid", "local", "response", i))
                continue
            try:
                parsed = self._parse_model_response(raw_text)
                validated = self._postprocess_suggestions(parsed)
                all_raw_suggestions.extend(parsed)
                all_validated.extend(validated)
                self.review_parts.mark(i, "completed")
            except Exception as exc:
                self.review_parts.mark(i, "failed")
                failure = as_review_failure(exc, "local", "response", i)
                self.review_failures.append(failure)
                failure.log(self.logger)
                self._report(f"Fel i svaret från API-anrop {i} av {num_chunks}: {failure.message}")

        self.json_suggestions = self._deduplicate_raw_suggestions(all_raw_suggestions)
        all_validated = self._deduplicate_validated_suggestions(all_validated)

        accepted, reviewed = self._filter_with_quality_guards(all_validated)
        self.validated_suggestions = accepted
        self.filtered_review = reviewed

        self.review_failures.sort(key=lambda failure: failure.part or 0)
        parts = self.review_parts.summary()
        if parts["failed"] or parts["skipped"]:
            self._report(f"Lokal granskning: {parts['completed']} av {parts['planned']} delar granskade; "
                         f"{parts['failed']} misslyckade och {parts['skipped']} inte granskade.")
        else:
            self._report("Alla AI-förslag är genererade, validerade och filtrerade.")

    def _filter_with_quality_guards(self, validated, *, recover=True):
        # Existing schema, span and safety checks retain precedence. Only
        # proposals accepted by the existing quality filter reach new guards.
        _, reviewed = self.quality_filter.filter(validated)
        guards = QualityGuards(self.json_structured_document.get("elements", []))

        def normalize_dates(text):
            # Reuse the existing recognized date formats, but preserve every
            # occurrence and its order for the numeric guard.
            return self._WRITTEN_DATE_RE.sub(
                lambda m: f"{m.group(3)}-{self._SWEDISH_MONTHS[m.group(2).lower()]:02d}-{int(m.group(1)):02d}", text)

        for row in reviewed:
            if not row.accepted:
                continue
            extra = guards.review(row.suggestion, self._find_span_or_normalized_span,
                                  normalize_dates, assess_changes=self.assess_changes)
            row.issues.extend(SuggestionIssue(i.severity, i.code, i.message) for i in extra)
            errors = [i.code for i in extra if i.severity == "error"]
            if errors:
                row.accepted = False
                self.logger.warning("Quality guard rejected [%s:%s]: %s",
                                    row.suggestion.element_type, row.suggestion.element_id,
                                    "; ".join(errors))
        if recover and self.assess_changes:
            self._recover_independent_corrections(reviewed)
        return [row.suggestion for row in reviewed if row.accepted], reviewed

    def _recover_independent_corrections(self, reviewed):
        # Never recover from an unassessed or elevated-risk parent, nor from
        # ambiguous/conflicting proposals for the same source element.
        counts = defaultdict(int)
        for row in reviewed:
            counts[row.suggestion.element_id] += 1
        for row in list(reviewed):
            parent = row.suggestion
            if (counts[parent.element_id] != 1 or parent.element_type != "paragraph"
                    or parent.match_status != "exact" or not parent.safe_to_apply
                    or parent.assessment_status != "valid" or parent.model_assessment is None
                    or parent.model_assessment.meaning_risk != "low"
                    or parent.model_assessment.confidence != "high"
                    or parent.model_assessment.category != "correctness"
                    or parent.model_assessment.requires_rewrite):
                continue
            # Only local modal/meaning-marker stops are eligible for recovery.
            # Existing safety errors and whole-source protections retain precedence.
            errors = {i.code for i in row.issues if i.severity == "error"}
            if errors - {"guard_modality", "guard_quantifier", "guard_negation", "guard_disjunction"}:
                continue
            source = self._get_element_text_for_suggestion(parent)
            candidates = independent_corrections(parent.old, parent.new, source)
            if not candidates:
                continue
            old, new, motivation = candidates[0]
            # No invented or inherited model priority: a deterministic repair
            # is separately identified in the filter report.
            raw = {"type": parent.element_type, "element_id": parent.element_id,
                   "old": old, "new": new, "motivation": motivation}
            # A bare deletion (e.g. "är " -> "") may lose its unique context
            # during minimization. Keep the rule's short, complete anchor
            # instead; apply the ordinary schema, stabilization and safety
            # checks to that actual replacement without an exemption.
            try:
                child = self._validate_docx_suggestion(raw)
            except ValueError:
                continue
            child = self._stabilize_span_with_element_context(child, source)
            if (not child.safe_to_apply or child.match_status != "exact"
                    or source.count(child.old) != 1 or not child.new.strip()):
                continue
            children = self._validate_and_clean_suggestions([child])
            if len(children) != 1:
                continue
            accepted, child_rows = self._filter_with_quality_guards(children, recover=False)
            if not accepted:
                continue
            # Replace, never supplement, the parent. Other edits are deliberately
            # discarded; their independence has not been established.
            row.accepted = False
            row.issues.append(SuggestionIssue("warning", "split_parent_replaced",
                "Ersätter det sammansatta förslaget med en självständig rättelse; övriga ändringar utelämnas."))
            child_rows[0].issues.append(SuggestionIssue("warning", "split_recovered",
                "Självständig rättelse från sammansatt förslag, kontrollerad på nytt."))
            reviewed.extend(child_rows)

    def _call_model_for_chunks(self, client, system_msg, chunks) -> list[Optional[str]]:
        """Keep at most one future per worker, never enqueue all document parts."""
        num_chunks = len(chunks)
        workers = min(max_parallel_model_calls(), num_chunks) or 1
        results: list[Optional[str]] = [None] * num_chunks
        pending = iter(enumerate(chunks))
        futures = {}
        finished = 0

        with ThreadPoolExecutor(max_workers=workers, thread_name_prefix="jbg-local-call") as pool:
            def fill_slots():
                nonlocal finished
                while len(futures) < workers and self.review_control.stopped_by is None:
                    try:
                        index, chunk = next(pending)
                    except StopIteration:
                        break
                    user_msg = self._build_user_message_for_chunk(chunk)
                    if user_msg is None:
                        results[index] = "[]"
                        finished += 1
                        self._report(f"Klar med {finished} av {num_chunks} anrop.")
                        continue
                    futures[pool.submit(self._call_model, client, [system_msg, user_msg],
                                        part=index + 1)] = index

            fill_slots()
            while futures:
                done, _ = wait(futures, return_when=FIRST_COMPLETED)
                # Process all known finished calls before admitting replacements.
                for future in sorted(done, key=lambda future: futures[future]):
                    index = futures.pop(future)
                    finished += 1
                    try:
                        results[index] = future.result()
                    except ReviewSkipped:
                        self.review_parts.mark(index + 1, "skipped")
                    except Exception as exc:
                        failure = as_review_failure(exc, "local", "request", index + 1)
                        self.review_control.stop_on(failure)
                        self.review_parts.mark(index + 1, "failed")
                        self.review_failures.append(failure)
                        failure.log(self.logger)
                        self._report(f"Fel i API-anrop {index + 1} av {num_chunks}: {failure.message}")
                    self._report(f"Klar med {finished} av {num_chunks} anrop.")
                fill_slots()

        # Parts not admitted after a permanent failure were never sent.
        for index, _ in pending:
            if index + 1 in self.review_parts.planned:
                self.review_parts.mark(index + 1, "skipped")
        return results

    # -------------------------------------------------------------------------
    # Modellanrop / parsing
    # -------------------------------------------------------------------------

    def _ensure_structure_loaded(self):
        if not self.json_structured_document:
            raise ValueError("No structure loaded. Call load_structure() first.")

    def _call_model(self, client, messages, *, part=None):
        try:
            response = self.review_control.call(
                lambda: client.chat.completions.create(
                    model=self.model, messages=messages, temperature=self.temperature,
                ), phase="local", logger=self.logger, part=part,
            )
        except ReviewSkipped:
            raise
        except Exception as exc:
            if self.usage_tracker is not None:
                self.usage_tracker.record_failure(self.usage_phase, self.model)
            raise ReviewFailed(as_review_failure(exc, "local", "request", part)) from None

        usage = getattr(response, "usage", None)
        if self.usage_tracker is not None:
            rec = self.usage_tracker.record(self.usage_phase, self.model, usage)
            self.logger.info(
                f"Token usage ({self.usage_phase}): prompt={rec.prompt_tokens}, "
                f"completion={rec.completion_tokens}, reasoning={rec.reasoning_tokens}"
            )
        return response_text(response, "local")

    @staticmethod
    def _compact_element(element: dict) -> dict:
        """
        Det modellen behöver för ett element (G1.6): typ, id och text, samt
        footnote_id för fotnoter (ska följa med i svaret) och heading_level för
        rubriker (policyn har särskilda regler för rubriker). Sökvägar, index,
        flaggor och formatmallar används inte av modellen och skickas inte.
        """
        compact = {
            "type": element.get("type"),
            "element_id": element.get("element_id"),
            "text": element.get("text") or "",
        }
        if element.get("type") == "footnote" and element.get("footnote_id") is not None:
            compact["footnote_id"] = element["footnote_id"]
        if element.get("heading_level") is not None:
            compact["heading_level"] = element["heading_level"]
        return compact

    def _reviewable_payload(self, chunk) -> list[dict]:
        """Komprimerade element med text; tomma element har inget att granska."""
        return [self._compact_element(e) for e in chunk if (e.get("text") or "").strip()]

    def _build_user_message_for_chunk(self, chunk):
        """
        Meddelandet för en del av dokumentet, eller None om delen saknar text.
        Delningen i anrop görs fortfarande på de fullständiga elementen, så att
        varje anrop innehåller samma text som tidigare; bara det som skickas
        är mindre.
        """
        payload = self._reviewable_payload(chunk)
        if not payload:
            return None
        return {
            "role": "user",
            "content": f"Här är en del av dokumentet som ska granskas: {json.dumps(payload, ensure_ascii=False)}",
        }

    def _parse_model_response(self, raw_text: str) -> list[dict[str, Any]]:
        cleaned = self._clean_json_response(raw_text)

        try:
            parsed = json.loads(cleaned)
        except json.JSONDecodeError as ex:
            raise ValueError(f"Model response was not valid JSON: {ex}") from ex

        if not isinstance(parsed, list):
            raise ValueError("Model response must be a JSON list.")

        normalized_items: list[dict[str, Any]] = []
        for idx, item in enumerate(parsed):
            if not isinstance(item, dict):
                self.logger.warning(
                    f"Skipping non-object suggestion at index {idx}: {loggable_text(str(item))}"
                )
                continue
            normalized_items.append(item)

        return normalized_items

    def _clean_json_response(self, raw_text):
        if raw_text.strip().startswith("```"):
            cleaned = re.sub(r"^```(?:json)?", "", raw_text.strip())
            cleaned = re.sub(r"```$", "", cleaned.strip())
            return cleaned.strip()
        return raw_text.strip()

    # -------------------------------------------------------------------------
    # Chunkning
    # -------------------------------------------------------------------------

    def _chunk_elements(self, elements, max_tokens_per_call=MAX_TOKEN_PER_CALL):
        chunks = []
        current_chunk = []
        current_char_count = len(self.policy_prompt)

        for elem in elements:
            elem_text = json.dumps(elem, ensure_ascii=False)
            if current_chunk and current_char_count + len(elem_text) > max_tokens_per_call * 4:
                chunks.append(current_chunk)
                current_chunk = [elem]
                current_char_count = len(self.policy_prompt) + len(elem_text)
            else:
                current_chunk.append(elem)
                current_char_count += len(elem_text)

        if current_chunk:
            chunks.append(current_chunk)

        return chunks

    # -------------------------------------------------------------------------
    # Validering / normalisering
    # -------------------------------------------------------------------------

    def _postprocess_suggestions(self, suggestions: list[dict[str, Any]]) -> list[SuggestedChange]:
        structure_type = self.json_structured_document.get("type")
        validated: list[SuggestedChange] = []

        for idx, item in enumerate(suggestions):
            try:
                suggested = self._validate_single_suggestion(item, structure_type=structure_type)
            except ValueError:
                # Validation errors can contain arbitrary model-supplied values.
                self.logger.warning("Rejected suggestion at index %s: invalid schema or anchor", idx)
                continue

            if suggested.match_status == "rejected":
                self.logger.warning(
                    f"Rejected suggestion for unmatchable old-text: {self._safe_preview(item)}"
                )
                continue

            if suggested.match_status == "normalized" and not self.allow_normalized_matches:
                self.logger.warning(
                    f"Rejected normalized-only suggestion: {self._safe_preview(item)}"
                )
                continue

            minimized = self._minimize_and_filter_suggestion(suggested)
            if minimized is None:
                continue

            if not minimized.safe_to_apply:
                self.logger.warning(
                    f"Rejected unsafe suggestion: "
                    f"{minimized.element_type}:{minimized.element_id} "
                    f"reason={minimized.safety_reason}"
                )
                continue

            validated.append(minimized)

        validated = self._deduplicate_validated_suggestions(validated)
        validated = self._validate_and_clean_suggestions(validated)

        self.logger.info(f"Validated suggestions after safety-cleaning: {len(validated)}")
        return validated

    def _validate_single_suggestion(self, item: dict[str, Any], structure_type: str) -> SuggestedChange:
        if structure_type != "docx":
            raise ValueError(f"Unsupported structure type: {structure_type}")
        return self._validate_docx_suggestion(item)

    def _validate_docx_suggestion(self, item: dict[str, Any]) -> SuggestedChange:
        element_type = self._require_str(item, "type")
        element_id = self._require_str(item, "element_id")
        old = self._require_nonempty_str(item, "old")
        new = self._require_str(item, "new")
        motivation = self._optional_str(item.get("motivation"))
        footnote_id = self._optional_str(item.get("footnote_id"))

        if old == new:
            raise ValueError(f"Suggestion has identical old/new for element {element_id}")

        element = self._get_docx_element_by_id(element_id)
        if element is None:
            raise ValueError(f"Unknown element_id: {element_id}")

        if element.get("type") != element_type:
            raise ValueError(
                f"type mismatch for {element_id}: expected {element.get('type')}, got {element_type}"
            )

        if element_type == "footnote":
            expected_footnote_id = self._optional_str(element.get("footnote_id"))
            if expected_footnote_id != footnote_id:
                raise ValueError(
                    f"footnote_id mismatch for {element_id}: expected {expected_footnote_id}, got {footnote_id}"
                )

        element_text = element.get("text", "") or ""
        match_status = self._match_old_against_text(old, element_text)

        if self.strict_validation and match_status == "rejected":
            raise ValueError(f"'old' text has no unique, complete anchor in source element {element_id}")

        assessment, status = parse_assessment(item) if self.assess_changes else (None, "missing")
        return SuggestedChange(
            model_assessment=assessment,
            assessment_status=status,
            element_type=element_type,
            element_id=element_id,
            footnote_id=footnote_id,
            old=old,
            new=new,
            motivation=motivation,
            match_status=match_status,
        )

    # -------------------------------------------------------------------------
    # Minimering av ändringsspann
    # -------------------------------------------------------------------------

    def _minimize_and_filter_suggestion(self, suggestion: SuggestedChange) -> Optional[SuggestedChange]:
        element_text = self._get_element_text_for_suggestion(suggestion)
        original_span = locate_span(suggestion.old, element_text)
        if original_span is None:
            return replace(suggestion, safe_to_apply=False,
                           safety_reason="ambiguous_or_partial_source_anchor")
        start, end = original_span
        if suggestion.old != element_text[start:end]:
            # Keep the actual source whitespace and the complete anchor.
            # Never minimize against a normalized representation.
            if not self.allow_normalized_matches:
                return replace(suggestion, safe_to_apply=False,
                               safety_reason="normalized_match_disabled")
            suggestion = replace(suggestion, old=element_text[start:end])
            minimized = suggestion
        else:
            minimized = self._minimize_change_span(suggestion)
        if minimized is None:
            return None

        if minimized.old.strip() == "" and minimized.new.strip() == "":
            self.logger.info(
                f"Ignoring whitespace-only suggestion for "
                f"{minimized.element_type}:{minimized.element_id}"
            )
            return None

        # A minimized string is a valid anchor only if it is unique, lies
        # inside the original span, and produces exactly the same full text.
        candidate_span = unique_exact_span(minimized.old, element_text)
        expected = element_text[:start] + suggestion.new + element_text[end:]
        if candidate_span is not None:
            a, b = candidate_span
            actual = element_text[:a] + minimized.new + element_text[b:]
        if (candidate_span is None or not (start <= a <= b <= end)
                or actual != expected):
            # Retain the original context rather than guessing a position.
            minimized = suggestion
        stabilized = self._stabilize_span_with_element_context(minimized, element_text)

        if not stabilized.safe_to_apply:
            self.logger.warning(
                f"Marked suggestion unsafe [{stabilized.element_type}:{stabilized.element_id}] "
                f"{stabilized.safety_reason}: old={loggable_text(stabilized.old)}, "
                f"new={loggable_text(stabilized.new)}"
            )

        return stabilized

    def _minimize_change_span(self, suggestion: SuggestedChange) -> Optional[SuggestedChange]:
        """
        Reducerar old/new till minsta faktiska diff.
        Konservativ hållning:
        - rena trailing-whitespace-ändringar ignoreras
        - om minimeringen skulle ge old == "" expanderas spannet till ett
          närliggande ord-/frasspann i stället för att skapa ren insertion
        """
        old = suggestion.old
        new = suggestion.new

        if old == new:
            return None

        # 1. Ignorera rena trailing-whitespace-fall helt
        if old.rstrip() == new.rstrip() and old != new:
            trailing_old = old[len(old.rstrip()):]
            trailing_new = new[len(new.rstrip()):]

            if trailing_old and trailing_old.isspace() and trailing_new == "":
                self.logger.info(
                    f"Ignoring trailing-whitespace-only suggestion for "
                    f"{suggestion.element_type}:{suggestion.element_id}"
                )
                return None

        # 1b. Förslag som bara lägger till blanksteg ignoreras; de skulle bara ge
        #     dubbla mellanslag (t.ex. "6 d §" -> "6 d § ").
        if old.split() == new.split() and len(new) > len(old):
            self.logger.info(
                f"Ignoring whitespace-only addition for "
                f"{suggestion.element_type}:{suggestion.element_id}"
            )
            return None

        # 2. Trimma gemensam början, men aldrig mitt i ett ord på någon av sidorna.
        #    Tecken för tecken skulle "bl.a." -> "bland annat" annars bli
        #    ".a." -> "and annat", och "ha diagranm%" -> "har diagram" bli
        #    " diagranm%" -> "r diagram".
        prefix_len = 0
        max_prefix = min(len(old), len(new))
        while prefix_len < max_prefix and old[prefix_len] == new[prefix_len]:
            prefix_len += 1
        while prefix_len > 0 and (
            self._cut_inside_word(old, prefix_len) or self._cut_inside_word(new, prefix_len)
        ):
            prefix_len -= 1

        old_rem = old[prefix_len:]
        new_rem = new[prefix_len:]

        # 3. Trimma gemensamt slut på samma sätt
        suffix_len = 0
        max_suffix = min(len(old_rem), len(new_rem))
        while (
            suffix_len < max_suffix
            and old_rem[-(suffix_len + 1)] == new_rem[-(suffix_len + 1)]
        ):
            suffix_len += 1
        while suffix_len > 0 and (
            self._cut_inside_word(old_rem, len(old_rem) - suffix_len)
            or self._cut_inside_word(new_rem, len(new_rem) - suffix_len)
        ):
            suffix_len -= 1

        if suffix_len > 0:
            old_rem = old_rem[:-suffix_len]
            new_rem = new_rem[:-suffix_len]

        if old_rem == new_rem:
            return None

        # 4. Konservativ fallback: om old blir tomt, expandera till ord-/frasspann
        if old_rem == "":
            expanded = self._expand_empty_old_minimization(old, new)
            if expanded is None:
                return suggestion
            old_rem, new_rem = expanded

        # 5. Säkerhetsnät: old måste finnas
        if old_rem == "":
            return suggestion

        return SuggestedChange(
            model_assessment=suggestion.model_assessment,
            assessment_status=suggestion.assessment_status,
            element_type=suggestion.element_type,
            element_id=suggestion.element_id,
            footnote_id=suggestion.footnote_id,
            old=old_rem,
            new=new_rem,
            motivation=suggestion.motivation,
            match_status=suggestion.match_status,
        )

    def _cut_inside_word(self, text: str, index: int) -> bool:
        """
        True om en delning före position index hamnar inne i ett ord, dvs.
        med ett ordtecken på båda sidor. Punkter inne i förkortningar
        ("bl.a.", "t.ex.") räknas också som en del av ordet.
        """
        if index <= 0 or index >= len(text):
            return False
        left, right = text[index - 1], text[index]
        if self._is_word_char(left) and self._is_word_char(right):
            return True
        # Punkt mellan två ordtecken eller i slutet av en förkortning: "bl|.a.", "bl.|a."
        if right == "." and self._is_word_char(left) and index + 1 < len(text) and self._is_word_char(text[index + 1]):
            return True
        if left == "." and self._is_word_char(right) and index >= 2 and self._is_word_char(text[index - 2]):
            return True
        return False

    def _expand_empty_old_minimization(self, old: str, new: str) -> Optional[tuple[str, str]]:
        """
        Om teckenmässig minimering skulle ge old == "", expandera till ett
        stabilt ord-/frasspann. Exempel:
            old="... senare"
            new="... senare i processen"
        -> ("senare", "senare i processen")
        """
        start = 0
        max_len = min(len(old), len(new))
        while start < max_len and old[start] == new[start]:
            start += 1

        left = self._scan_left_to_word_boundary(old, start)

        old_tail = old[left:]
        new_tail = new[left:]

        suffix_len = 0
        max_suffix = min(len(old_tail), len(new_tail))
        while (
            suffix_len < max_suffix
            and old_tail[-(suffix_len + 1)] == new_tail[-(suffix_len + 1)]
        ):
            suffix_len += 1

        if suffix_len > 0:
            old_tail = old_tail[:-suffix_len]
            new_tail = new_tail[:-suffix_len]

        if old_tail == "":
            return None

        return old_tail, new_tail

    def _scan_left_to_word_boundary(self, text: str, idx: int) -> int:
        """
        Flyttar vänster till början av ordet som föregår skillnaden.
        Om vi står mitt i eller precis efter ett ord används ordstart som ankare.
        """
        if idx <= 0:
            return 0

        i = idx

        while i > 0 and not self._is_word_char(text[i - 1]):
            i -= 1

        while i > 0 and self._is_word_char(text[i - 1]):
            i -= 1

        return i

    def _find_exact_span_in_element_text(self, old_text: str, element_text: str) -> Optional[tuple[int, int]]:
        return unique_exact_span(old_text, element_text)

    def _find_normalized_span_in_element_text(self, old_text: str, element_text: str) -> Optional[tuple[int, int]]:
        return unique_normalized_span(old_text, element_text)

    def _find_span_or_normalized_span(self, old_text: str, element_text: str) -> Optional[tuple[int, int]]:
        return locate_span(old_text, element_text)

    def _is_word_char(self, ch: str) -> bool:
        return bool(self.WORD_CHAR_RE.match(ch))

    def _span_splits_a_word(self, element_text: str, start: int, end: int) -> bool:
        """True om spannet börjar eller slutar inne i ett ord i elementets text."""
        return self._cut_inside_word(element_text, start) or self._cut_inside_word(element_text, end)

    def _causes_obvious_duplication(
        self,
        element_text: str,
        start: int,
        end: int,
        replacement: str,
    ) -> bool:
        before = element_text[:start]
        after = element_text[end:]
        candidate = before + replacement + after

        words = candidate.split()

        for i in range(len(words) - 1):
            if words[i] == words[i + 1] and len(words[i]) > 2:
                return True

        left_char = before[-1] if before else ""
        first_new = replacement[0] if replacement else ""
        last_new = replacement[-1] if replacement else ""
        right_char = after[0] if after else ""

        if replacement:
            if left_char and first_new and self._is_word_char(left_char) and self._is_word_char(first_new):
                return True
            if last_new and right_char and self._is_word_char(last_new) and self._is_word_char(right_char):
                return True

        return False

    def _new_overlaps_following_context(
        self,
        element_text: str,
        start: int,
        end: int,
        old: str,
        new: str,
    ) -> bool:
        """
        Returnerar True om slutet av new överlappar början av texten direkt efter old-spannet.
        Exempel:
            old="upptäckte"
            new="upptäckte och återkrävde"
            after=" och återkrävde ..."
        """
        if not new.strip():
            return False

        trailing_context = element_text[end:end + 80]
        if not trailing_context:
            return False

        new_norm = self._normalize_text(new)
        trailing_norm = self._normalize_text(trailing_context)

        if not new_norm or not trailing_norm:
            return False

        max_check = min(len(new_norm), len(trailing_norm), 40)

        for k in range(max_check, 4, -1):
            if new_norm[-k:] == trailing_norm[:k]:
                return True

        return False

    def _stabilize_span_with_element_context(
        self,
        suggestion: SuggestedChange,
        element_text: str,
    ) -> SuggestedChange:
        """
        Kontrollera ett entydigt ankare utan att flytta eller reparera det.
        """
        span = self._find_span_or_normalized_span(suggestion.old, element_text)
        if span is None:
            return SuggestedChange(
                model_assessment=suggestion.model_assessment,
                assessment_status=suggestion.assessment_status,
                element_type=suggestion.element_type,
                element_id=suggestion.element_id,
                footnote_id=suggestion.footnote_id,
                old=suggestion.old,
                new=suggestion.new,
                motivation=suggestion.motivation,
                match_status=suggestion.match_status,
                safe_to_apply=False,
                safety_reason="ambiguous_or_partial_source_anchor",
            )

        start, end = span
        old = suggestion.old
        new = suggestion.new

        safe = True
        reason = None

        # Ett fragment avgörs av var spannet ligger i texten, inte av hur det
        # ser ut: korta ord som "dock" och förkortningar som "IAF" och "bl.a."
        # är hela ord. Ett nytt textstycke som klistras ihop med ett grannord
        # fångas av dubbleringskontrollen nedan.
        if self._span_splits_a_word(element_text, start, end):
            safe = False
            reason = "old_looks_truncated"
        elif self._causes_obvious_duplication(element_text, start, end, new):
            safe = False
            reason = "replacement_causes_obvious_duplication"
        elif self._new_overlaps_following_context(element_text, start, end, old, new):
            safe = False
            reason = "new_overlaps_following_context"

        return SuggestedChange(
            model_assessment=suggestion.model_assessment,
            assessment_status=suggestion.assessment_status,
            element_type=suggestion.element_type,
            element_id=suggestion.element_id,
            footnote_id=suggestion.footnote_id,
            old=old,
            new=new,
            motivation=suggestion.motivation,
            match_status=suggestion.match_status,
            safe_to_apply=safe,
            safety_reason=reason,
        )

    # -------------------------------------------------------------------------
    # Generell säkerhetsrensning före planner
    # -------------------------------------------------------------------------

    def _validate_and_clean_suggestions(
        self,
        suggestions: list[SuggestedChange],
    ) -> list[SuggestedChange]:
        suggestions = self._deduplicate_conflicting_same_old(suggestions)

        cleaned: list[SuggestedChange] = []

        for s in suggestions:
            verdict = self._assess_suggestion_safety(s)

            if verdict["reject"]:
                self.logger.warning(
                    f"Rejected unsafe suggestion "
                    f"[{s.element_type}:{s.element_id}] "
                    f"reason={verdict['reason']} "
                    f"old={loggable_text(s.old)} new={loggable_text(s.new)}"
                )
                continue

            cleaned.append(
                SuggestedChange(
                    model_assessment=s.model_assessment,
                    assessment_status=s.assessment_status,
                    element_type=s.element_type,
                    element_id=s.element_id,
                    footnote_id=s.footnote_id,
                    old=s.old,
                    new=s.new,
                    motivation=s.motivation,
                    match_status=s.match_status,
                    safe_to_apply=True,
                    safety_reason=None,
                )
            )

        return cleaned

    def _deduplicate_conflicting_same_old(
        self,
        suggestions: list[SuggestedChange],
    ) -> list[SuggestedChange]:
        grouped: dict[tuple, list[SuggestedChange]] = defaultdict(list)

        for s in suggestions:
            key = (s.element_type, s.element_id, s.footnote_id, s.old)
            grouped[key].append(s)

        resolved: list[SuggestedChange] = []

        for _, group in grouped.items():
            if len(group) == 1:
                resolved.append(group[0])
                continue

            best = self._choose_best_conflicting_suggestion(group)

            self.logger.warning(
                f"Resolved conflicting suggestions for "
                f"{best.element_type}:{best.element_id} old={best.old!r} "
                f"by keeping new={best.new!r} and dropping {len(group) - 1} alternatives"
            )

            resolved.append(best)

        return resolved

    def _choose_best_conflicting_suggestion(
        self,
        group: list[SuggestedChange],
    ) -> SuggestedChange:
        scored = []

        for s in group:
            score = 0.0

            if not self._looks_like_corrupted_text(s.new):
                score += 3.0

            score += self._similarity_ratio(s.old, s.new)

            old_nonword = len(re.findall(r"[^\w\s]", s.old))
            new_nonword = len(re.findall(r"[^\w\s]", s.new))
            if new_nonword <= old_nonword + 1:
                score += 0.5

            length_delta = abs(len(s.new.strip()) - len(s.old.strip()))
            score -= min(length_delta / 50.0, 1.0)

            scored.append((score, s))

        scored.sort(key=lambda x: x[0], reverse=True)
        return scored[0][1]

    def _assess_suggestion_safety(self, s: SuggestedChange) -> dict:
        old = (s.old or "").strip()
        new = (s.new or "").strip()

        if not old:
            return {"reject": True, "reason": "empty_old"}

        source = self._get_element_text_for_suggestion(s)
        if not s.safe_to_apply or s.match_status == "rejected" or locate_span(s.old, source) is None:
            return {"reject": True, "reason": "ambiguous_or_partial_source_anchor"}

        if old == new:
            return {"reject": True, "reason": "old_equals_new"}

        if old.strip() == new.strip() and old != new:
            return {"reject": True, "reason": "whitespace_only_change"}

        if self._looks_like_corrupted_text(new):
            return {"reject": True, "reason": "corrupted_new_text"}

        if self._looks_like_corrupted_text(old):
            return {"reject": True, "reason": "corrupted_old_span"}

        # Dokumentkontext kontrolleras mot hela KÄLLELEMENTET, inte mot den
        # minimerade diffen. Därmed kan inte ett litet ordbyte i en bibliografisk
        # post eller ett mallstycke kringgå skyddet.
        protected_reason = self._protected_source_reason(s)
        if protected_reason:
            return {"reject": True, "reason": protected_reason}

        # Ett lokalt AI-förslag får inte byta stavning eller versalisering i
        # identifierbara flerdelade egennamn från originalstycket. Kontrollen
        # utgår från originalet så även minimerade ordbyten fångas.
        if self._changes_proper_name(s):
            return {"reject": True, "reason": "protected_proper_name_changed"}

        # Lagrumshänvisningar ("6 c §", "1 kap. 6 §", "(1997:238)") får aldrig
        # ändras av ett språkförslag. Kontrolleras före undantagen från
        # likhetsreglerna, så att t.ex. "c" -> "b" i "6 c §" inte godkänns som
        # ett kort ordbyte.
        if self._changes_legal_reference(s):
            return {"reject": True, "reason": "legal_reference_changed"}

        # Likhetsreglerna jämför tecken, inte betydelse. Två väldefinierade slag
        # av korrekta omskrivningar ser olika ut men är säkra (se
        # _is_equivalent_rewrite) och undantas därför från båda reglerna.
        equivalent = self._is_equivalent_rewrite(old, new) or self._removes_final_heading_punctuation(s, old, new)

        if not equivalent and self._too_low_overlap(old, new, s.element_type):
            return {"reject": True, "reason": "low_similarity"}

        if self._self_overlap_or_merge_risk(old, new):
            return {"reject": True, "reason": "self_overlap_or_merge_risk"}

        if self._looks_like_bad_casing_change(old, new):
            return {"reject": True, "reason": "bad_casing_change"}

        if self._looks_like_spelling_degradation(old, new):
            return {"reject": True, "reason": "spelling_degradation"}

        if not equivalent and s.element_type in {"textbox", "footnote"} and self._similarity_ratio(old, new) < 0.45:
            return {"reject": True, "reason": "low_similarity_sensitive_element"}

        element_text = self._get_element_text_for_suggestion(s)
        span = self._find_span_or_normalized_span(s.old, element_text)
        if span is not None:
            start, end = span
            if self._new_overlaps_following_context(element_text, start, end, old, new):
                return {"reject": True, "reason": "new_overlaps_following_context"}

        return {"reject": False, "reason": None}

    # Deterministiska och medvetet konservativa skydd. De används även när
    # användaren har ändrat standardprompten. Identifieringen utgår enbart från
    # extraktorns strukturerade data, inte från modellens motivering.
    _SOURCE_HEADINGS = {"källor", "referenser", "källförteckning", "litteraturförteckning"}
    _TEMPLATE_PHRASES = (
        "börja skriva här", "kort instruktion till dig som skriver",
        "du kan radera denna ruta", "välj en av texterna nedan",
        "radera hela avsnittet", "lathund till rapportmall",
    )
    _TEMPLATE_PLACEHOLDER_RE = re.compile(
        r"\[[^\]\n]{4,}\]|\bDD\s+månad\b|\b20xx:x\b|"
        r"\b(?:XX|DD)\s+(?:månad|20XX|202[0-9])\b",
        flags=re.IGNORECASE,
    )
    _REFERENCE_START_RE = re.compile(
        r"^\s*(?:(?:se\s+(?:även\s+)?(?:till\s+exempel\s+)?)?"
        r"(?:IAF\s+20\d{2}:\d+|JO[ -]?(?:beslut|protokoll)|"
        r"Justitieombudsmannens\s+(?:protokoll|beslut)|"
        r"Arbetsförmedlingens\s+(?:handläggarstöd|handbok|yttrande|"
        r"rättsliga ställningstagande|svar|skriftliga svar)|"
        r"(?:Prop\.|Proposition|SOU|Ds)\s+\d{4}|"
        r"\d+\s*(?:kap\.\s*\d+\s*)?§§?\s+|"
        r"(?:Förordning|Förvaltningslag|Lag)\s*\(\d{4}:\d+\)))",
        flags=re.IGNORECASE,
    )

    def _protected_source_reason(self, s: SuggestedChange) -> Optional[str]:
        element = self._get_docx_element_by_id(s.element_id)
        if element is None:
            return None
        source = (element.get("text") or "").strip()
        if not source:
            return None
        if self._is_in_source_section(element):
            return "protected_bibliography_section"
        if any(phrase in source.casefold() for phrase in self._TEMPLATE_PHRASES):
            return "protected_template_text"
        if self._TEMPLATE_PLACEHOLDER_RE.search(source):
            return "protected_template_placeholder"
        if s.element_type == "footnote" and self._REFERENCE_START_RE.search(source):
            return "protected_reference_footnote"
        return None

    def _is_in_source_section(self, element: dict) -> bool:
        order = element.get("doc_order")
        if not isinstance(order, int):
            return False
        # Huvuddokumentets doc_order är den stabila läsordningen, även när
        # förteckningen innehåller tabeller eller sidbrytningar. En rubrik på
        # samma/högre nivå avslutar förteckningen.
        active_level = None
        for item in sorted(
            self.json_structured_document.get("elements", []),
            key=lambda entry: entry.get("doc_order") if isinstance(entry.get("doc_order"), int) else float("inf"),
        ):
            item_order = item.get("doc_order")
            if not isinstance(item_order, int) or item_order > order:
                break
            level = item.get("heading_level")
            if isinstance(level, int):
                if item.get("text", "").strip().casefold().rstrip(":") in self._SOURCE_HEADINGS:
                    active_level = level
                elif active_level is not None and level <= active_level:
                    active_level = None
        return active_level is not None

    # Två eller fler intilliggande versalinitiala ord är en försiktig signal
    # om ett namn, t.ex. "Sveriges Arbetares" eller "Högsta Förvaltningsdomstolen".
    # Enskilda versalord i löptext ("Arbetsförmedlingen") spärras inte
    # generellt; det skulle hindra legitima syftningsförbättringar.
    _MULTIWORD_NAME_RE = re.compile(
        r"(?<![\w-])[A-ZÅÄÖ][a-zåäöA-ZÅÄÖ]+"
        r"(?:[ \t]+[A-ZÅÄÖ][a-zåäöA-ZÅÄÖ]+)+(?![\w-])"
    )

    def _changes_proper_name(self, s: SuggestedChange) -> bool:
        """Reject changes intersecting an existing multiword proper name.

        Reject only if the exact original name is absent from the proposed
        paragraph. The test is on the original source, not the minimized old
        substring, which can be just the second word of a name.
        """
        source = self._get_element_text_for_suggestion(s)
        if not source:
            return False
        span = self._find_span_or_normalized_span(s.old, source)
        if span is None:
            return False
        start, end = span
        proposed = source[:start] + s.new + source[end:]
        for match in self._MULTIWORD_NAME_RE.finditer(source):
            if match.start() < end and match.end() > start:
                name = match.group(0)
                if proposed.count(name) < source.count(name):
                    return True
        return False

    def _similarity_ratio(self, old: str, new: str) -> float:
        # Character sequences longer than 200 characters trigger
        # SequenceMatcher's autojunk heuristic.  Natural-language text has a
        # small alphabet, so almost every character then becomes "popular"
        # and legitimate long rewrites can receive a near-zero score.
        return SequenceMatcher(None, old, new, autojunk=False).ratio()

    _SWEDISH_MONTHS = {
        name: number for number, name in enumerate(
            ("januari", "februari", "mars", "april", "maj", "juni", "juli",
             "augusti", "september", "oktober", "november", "december"), start=1)
    }
    _ISO_DATE_RE = re.compile(r"\b(\d{4})-(\d{2})-(\d{2})\b")
    _WRITTEN_DATE_RE = re.compile(
        r"\b(?:den\s+)?(\d{1,2})\s+(januari|februari|mars|april|maj|juni|juli|augusti|"
        r"september|oktober|november|december)\s+(\d{4})\b",
        re.IGNORECASE,
    )
    # Ord som vänder betydelsen; ett kort ordbyte som lägger till eller tar bort
    # ett sådant ord räknas aldrig som en säker omskrivning.
    _NEGATION_WORDS = {"inte", "ej", "icke", "aldrig", "ingen", "inget", "inga", "utan"}
    _SHORT_WORDS_RE = re.compile(r"^[A-Za-zÅÄÖåäöÉéÜü]+(?:[ -][A-Za-zÅÄÖåäöÉéÜü]+){0,2}$")

    # En lagrumshänvisning: "6 §", "6 c §", "6 a–c §§", "1 kap. 6 §", eller ett
    # SFS-nummer som "1997:238".
    _LEGAL_REFERENCE_RE = re.compile(
        r"(?:\d+\s*kap\.\s*)?\d+\s*[a-zåäö]?(?:\s*[–−-]\s*\d*\s*[a-zåäö]?)?\s*§§?"
        r"|\b\d{4}:\d{1,4}\b",
        re.IGNORECASE,
    )

    def _changes_legal_reference(self, s: SuggestedChange) -> bool:
        """
        True om förslaget berör en lagrumshänvisning som inte finns kvar
        oförändrad i texten efter ändringen, eller tar bort ett "§".
        """
        old, new = s.old or "", s.new or ""
        if old.count("§") > new.count("§"):
            return True
        element = self._get_docx_element_by_id(s.element_id) or {}
        text = element.get("text") or ""
        span = locate_span(old, text)
        if span is None:
            return False
        start, end = span
        result = text[:start] + new + text[end:]

        def normalized(value: str) -> str:
            return re.sub(r"\s+", " ", value.replace("−", "–")).strip()

        normalized_result = normalized(result)
        for match in self._LEGAL_REFERENCE_RE.finditer(text):
            if match.start() < end and start < match.end():
                if normalized(match.group(0)) not in normalized_result:
                    return True
        return False

    def _removes_final_heading_punctuation(self, s: SuggestedChange, old: str, new: str) -> bool:
        """
        Policyn säger att rubriker aldrig avslutas med punkt. Att ta bort en
        avslutande punkt eller ett avslutande kolon i en rubrik har likhet 0 men
        är korrekt. Gäller bara när tecknet finns en gång i rubriken, så att det
        inte kan vara ett annat tecken som avses.
        """
        if old not in {".", ":"} or new != "":
            return False
        element = self._get_docx_element_by_id(s.element_id) or {}
        if element.get("heading_level") is None:
            return False
        text = (element.get("text") or "").rstrip()
        return text.endswith(old) and text.count(old) == 1

    def _dates_and_rest(self, text: str) -> tuple[set, str]:
        dates = set()
        for year, month, day in self._ISO_DATE_RE.findall(text):
            dates.add((int(year), int(month), int(day)))
        for day, month, year in self._WRITTEN_DATE_RE.findall(text):
            dates.add((int(year), self._SWEDISH_MONTHS[month.lower()], int(day)))
        rest = self._WRITTEN_DATE_RE.sub(" ", self._ISO_DATE_RE.sub(" ", text))
        return dates, " ".join(rest.split())

    def _is_equivalent_rewrite(self, old: str, new: str) -> bool:
        """
        Omskrivningar som ser olika ut tecken för tecken men är säkra:
        1. samma datum i ett annat skrivsätt, t.ex. "2024-09-24" -> "den 24
           september 2024", utan några andra ändringar
        2. ett kort ordbyte (1-3 ord, bara bokstäver, rimligt längdförhållande),
           t.ex. "skedde" -> "gjordes" eller "rättslig grund" -> "lagstöd", som
           inte lägger till eller tar bort en negation
        """
        old, new = old.strip(), new.strip()
        if not old or not new:
            return False

        old_dates, old_rest = self._dates_and_rest(old)
        if old_dates:
            new_dates, new_rest = self._dates_and_rest(new)
            return old_dates == new_dates and old_rest == new_rest

        if self._SHORT_WORDS_RE.match(old) and self._SHORT_WORDS_RE.match(new):
            old_words = set(old.lower().replace("-", " ").split())
            new_words = set(new.lower().replace("-", " ").split())
            if (old_words & self._NEGATION_WORDS) != (new_words & self._NEGATION_WORDS):
                return False
            return 1 / 3 <= len(new) / len(old) <= 3

        return False

    # Ren skiljeteckensändring, t.ex. ett kommatecken som tas bort eller byts
    # mot semikolon. Har likhet 0 men är en vanlig och korrekt ändring.
    PUNCTUATION_EDIT_MARKS = {",", ";"}

    def _too_low_overlap(self, old: str, new: str, element_type: str) -> bool:
        if old.strip() in self.PUNCTUATION_EDIT_MARKS and new.strip() in self.PUNCTUATION_EDIT_MARKS | {"", ":"}:
            return False
        ratio = self._similarity_ratio(old, new)
        short_local = max(len(old), len(new)) <= 25

        if short_local and ratio < 0.35:
            return True

        if element_type in {"table_cell", "textbox", "footnote"} and ratio < 0.30:
            return True

        return False

    # Giltiga former med skiljetecken mellan bokstäver, som tas bort innan
    # texten kontrolleras: genitiv efter förkortning (IAF:s, ST:s), förkortningar
    # med punkt (t.ex., bl.a., fr.o.m.) när de följs av blanksteg eller
    # skiljetecken, samt webb- och e-postadresser.
    _VALID_PUNCTUATED_FORMS = re.compile(
        r"\b[A-ZÅÄÖ0-9]{2,}:[a-zåäö]+\b"
        r"|\b(?:[a-zåäö]{1,3}\.){1,3}(?:[a-zåäö]{1,3}\.?)?(?=[\s,;:)]|$)"
        r"|\b[\w.+-]+@[\w-]+(?:\.[\w-]+)+\b"
        r"|\b(?:www\.)?[a-z0-9-]+(?:\.[a-z0-9-]+)*\.(?:se|nu|com|org|net|eu|gov|int)\b",
        re.IGNORECASE,
    )

    def _looks_like_corrupted_text(self, text: str) -> bool:
        """
        Upptäcker uppenbart trasig text. Bygger på mönster som sällan
        förekommer i korrekt text; giltiga former som "IAF:s", "t.ex." och
        "iaf.se" tas bort först, eftersom de annars matchar mönstret
        bokstav-skiljetecken-bokstav.
        """
        t = (text or "").strip()
        if not t:
            return False

        # Ihopskrivna ord med versal mitt i, t.ex. "kontrollernaVisar"
        if re.search(r"[a-zåäö]{2,}[A-ZÅÄÖ][a-zåäö]+", t):
            return True

        # Skiljetecken mellan bokstäver, t.ex. "ut.Nästa" eller "re,sultat"
        if re.search(r"[A-Za-zÅÄÖåäö][^\w\s-]+[A-Za-zÅÄÖåäö]", self._VALID_PUNCTUATED_FORMS.sub(" ", t)):
            return True

        # Samma tecken fyra gånger eller fler, t.ex. "!!!!"
        if re.search(r"(.)\1{3,}", t):
            return True

        return False

    def _self_overlap_or_merge_risk(self, old: str, new: str) -> bool:
        old_s = old.strip()
        new_s = new.strip()

        if not old_s or not new_s:
            return False

        if old_s.isalpha() and new_s.isalpha():
            if old_s in new_s and old_s != new_s:
                return True
            if new_s in old_s and new_s != old_s and len(new_s) <= len(old_s) - 2:
                return True

        if old_s.isalpha() and new_s.isalpha() and len(old_s) >= 6 and len(new_s) >= 4:
            if new_s.startswith(old_s[-4:]) or new_s.endswith(old_s[:4]):
                return True

        return False

    def _looks_like_bad_casing_change(self, old: str, new: str) -> bool:
        if old.lower() != new.lower():
            return False

        if old and new and old[0].islower() and new[0].isupper() and old[1:] == new[1:]:
            return False

        return old != new

    def _looks_like_spelling_degradation(self, old: str, new: str) -> bool:
        """Detect narrow, typo-like character loss in a single word.

        The previous vowel-count heuristic rejected many legitimate
        shortenings and terminology changes.  This guard now fires only when
        the proposed word is the original word with one or two internal
        characters deleted, for example ``rapporten`` -> ``raporten``.
        """
        old_s = old.strip().lower()
        new_s = new.strip().lower()

        word_pattern = r"[A-Za-zÅÄÖåäöÀ-ÖØ-öø-ÿ]+"
        if not re.fullmatch(word_pattern, old_s) or not re.fullmatch(word_pattern, new_s):
            return False

        if len(old_s) < 6 or len(new_s) < 5:
            return False

        removed_count = len(old_s) - len(new_s)
        if removed_count not in {1, 2}:
            return False

        # Suffix and inflection changes are not spelling degradation.
        if old_s[0] != new_s[0] or old_s[-1] != new_s[-1]:
            return False

        if self._similarity_ratio(old_s, new_s) < 0.84:
            return False

        deleted_count = 0
        for tag, old_start, old_end, _new_start, _new_end in SequenceMatcher(
            None,
            old_s,
            new_s,
        ).get_opcodes():
            if tag == "equal":
                continue
            if tag != "delete":
                return False
            deleted_count += old_end - old_start

        return deleted_count == removed_count

    # -------------------------------------------------------------------------
    # Matchning
    # -------------------------------------------------------------------------

    def _match_old_against_text(self, old: str, source_text: str) -> Literal["exact", "normalized", "rejected"]:
        span = locate_span(old, source_text)
        if span is None:
            return "rejected"
        return "exact" if source_text[slice(*span)] == old else "normalized"

    @staticmethod
    def _normalize_text(text: str) -> str:
        text = text.replace("\u00a0", " ")
        text = re.sub(r"\s+", " ", text)
        return text.strip()

    # -------------------------------------------------------------------------
    # Hjälpare för struktur
    # -------------------------------------------------------------------------

    def _get_docx_element_by_id(self, element_id: str) -> Optional[dict[str, Any]]:
        elements = self.json_structured_document.get("elements", [])
        for element in elements:
            if element.get("element_id") == element_id:
                return element
        return None

    def _get_element_text_for_suggestion(self, suggestion: SuggestedChange) -> str:
        element = self._get_docx_element_by_id(suggestion.element_id)
        if element is None:
            return ""
        return element.get("text", "") or ""

    # -------------------------------------------------------------------------
    # Deduplicering
    # -------------------------------------------------------------------------

    def _deduplicate_raw_suggestions(self, suggestions: list[dict[str, Any]]) -> list[dict[str, Any]]:
        seen = set()
        result = []

        for item in suggestions:
            key = self._raw_suggestion_key(item)
            if key in seen:
                continue
            seen.add(key)
            result.append(item)

        return result

    def _deduplicate_validated_suggestions(
        self, suggestions: list[SuggestedChange]
    ) -> list[SuggestedChange]:
        seen = set()
        result = []

        for item in suggestions:
            key = (
                item.element_type,
                item.element_id,
                item.footnote_id,
                item.old,
                item.new,
            )
            if key in seen:
                continue
            seen.add(key)
            result.append(item)

        return result

    def _raw_suggestion_key(self, item: dict[str, Any]):
        return (
            item.get("type"),
            item.get("element_id"),
            item.get("footnote_id"),
            item.get("old"),
            item.get("new"),
        )

    # -------------------------------------------------------------------------
    # Serialisering
    # -------------------------------------------------------------------------

    def _suggested_change_to_output_dict(self, s: SuggestedChange) -> dict[str, Any]:
        payload = {
            "type": s.element_type,
            "element_id": s.element_id,
            "old": s.old,
            "new": s.new,
        }
        if s.motivation:
            payload["motivation"] = s.motivation
        if s.footnote_id is not None:
            payload["footnote_id"] = s.footnote_id
        if not s.safe_to_apply:
            payload["safe_to_apply"] = False
            payload["safety_reason"] = s.safety_reason
        if self.assess_changes:
            payload["assessment_status"] = s.assessment_status
            if s.model_assessment is not None:
                payload["model_assessment"] = asdict(s.model_assessment)
        return payload

    # -------------------------------------------------------------------------
    # Typkontroller
    # -------------------------------------------------------------------------

    def _require_str(self, item: dict[str, Any], key: str) -> str:
        value = item.get(key)
        if not isinstance(value, str):
            raise ValueError(f"Missing or invalid string field: {key}")
        return value

    def _require_nonempty_str(self, item: dict[str, Any], key: str) -> str:
        value = self._require_str(item, key)
        if not value.strip():
            raise ValueError(f"Field {key} must not be empty")
        return value

    def _optional_str(self, value: Any) -> Optional[str]:
        if value is None:
            return None
        if isinstance(value, str):
            return value
        return str(value)

    def _safe_preview(self, item: dict[str, Any], max_len: int = 180) -> str:
        text = json.dumps(item, ensure_ascii=False)
        return loggable_text(text if len(text) <= max_len else text[:max_len] + "...")


def main():
    num_args = len(sys.argv)
    if num_args < 6 or num_args > 7:
        print(
            f"Usage: python {os.path.basename(__file__)} "
            "<structure_file.json> <api_key> <model> <temperature> "
            "<prompt_policy_file> <custom_addition_file>"
        )
        sys.exit(1)

    try:
        filepath = sys.argv[1]
        api_key = sys.argv[2]
        model = sys.argv[3]
        temperature = float(sys.argv[4])
        policy_path = sys.argv[5]
        custom_path = sys.argv[6] if num_args > 6 else None
    except Exception:
        print("Error on input arguments")
        sys.exit(1)

    try:
        full_prompt = compose_cli_prompt(policy_path, custom_path)
    except (OSError, ValueError):
        print("Kunde inte läsa eller validera promptinstruktionen.", file=sys.stderr)
        sys.exit(1)

    full_prompt = build_local_prompt(full_prompt, None)

    logger = logging.getLogger("ai-test")
    logger.setLevel(logging.INFO)
    handler = logging.StreamHandler(sys.stdout)
    handler.setFormatter(logging.Formatter("%(asctime)s - %(levelname)s - %(message)s"))
    logger.handlers.clear()
    logger.addHandler(handler)

    ai = JBGLangImprovSuggestorAI(
        api_key=api_key,
        model=model,
        prompt_policy=full_prompt,
        temperature=temperature,
        logger=logger,
        strict_validation=True,
        allow_normalized_matches=True,
    )
    ai.load_structure(filepath)
    try:
        ai.suggest_changes_token_aware_batching()
        if ai.review_failures or ai.review_parts.summary()["skipped"]:
            raise ReviewFailed(ai.review_control.stopped_by or ai.review_failures[0])
    except Exception as exc:
        as_review_failure(exc, "local", "pipeline").log(logger)
        sys.exit(1)
    suggestions_path = ai.save_as_json()
    report_path = ai.save_filter_report()

    print(f"Saved validated suggestions to: {suggestions_path}")
    print(f"Saved filter report to: {report_path}")


if __name__ == "__main__":
    main()
