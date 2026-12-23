from concurrent.futures import ThreadPoolExecutor
import os
import sys
import json
import logging

from app.src.JBGCommentsRenderer import CommentsRenderer
from app.src.JBGTokenDiffEngine import TokenDiffEngine

try:
    from app.src.JBGDocumentStructureExtractor import DocumentStructureExtractor
    from app.src.JBGLangImprovSuggestorAI import JBGLangImprovSuggestorAI
    from app.src.JBGChangePlanner import ChangePlanner
    from app.src.JBGDocxPackage import DocxPackage
    from app.src.JBGSimpleMarkupRenderer import SimpleMarkupRenderer
    from app.src.JBGTrackedChangesRenderer import TrackedChangesRenderer
    from app.src.JBGUsageTracker import UsageTracker
    from app.src.JBGRunSummary import RunSummary
    from app.src.JBGModelClient import ReviewControl
    from app.src.JBGReviewFailures import ReviewFailed, ReviewFailure, as_review_failure
    from app.src.JBGProposalDiagnostics import log_skipped_proposal
    from app.src.JBGEditLevel import get_edit_profile, build_local_prompt
    from app.src.JBGPromptPolicy import compose_cli_prompt
    from app.src.JBGModelAssessment import summarize_assessments
    from app.src.JBGQualityGuards import summarize_quality_guards
    from app.src.JBGBuildInfo import get_build_info
    from app.src.JBGAboutSectionRenderer import AboutSectionRenderer, build_about_section_blocks, partial_review_blocks
    from app.src.JBGGlobalAnalyzerAI import JBGGlobalAnalyzerAI
    from app.src.JBGGlobalFindingsRenderer import GlobalFindingsRenderer
    from app.src.JBGReadabilityCommentRenderer import ReadabilityCommentRenderer
    from app.src.JBGReadabilityMetrics import (
        compute_document_readability,
        compute_document_readability_from_files,
    )
except ModuleNotFoundError:
    from JBGDocumentStructureExtractor import DocumentStructureExtractor
    from JBGLangImprovSuggestorAI import JBGLangImprovSuggestorAI
    from JBGChangePlanner import ChangePlanner
    from JBGDocxPackage import DocxPackage
    from JBGSimpleMarkupRenderer import SimpleMarkupRenderer
    from JBGTrackedChangesRenderer import TrackedChangesRenderer
    from JBGUsageTracker import UsageTracker
    from JBGRunSummary import RunSummary
    from JBGModelClient import ReviewControl
    from JBGReviewFailures import ReviewFailed, ReviewFailure, as_review_failure
    from JBGProposalDiagnostics import log_skipped_proposal
    from JBGEditLevel import get_edit_profile, build_local_prompt
    from JBGPromptPolicy import compose_cli_prompt
    from JBGModelAssessment import summarize_assessments
    from JBGQualityGuards import summarize_quality_guards
    from JBGBuildInfo import get_build_info
    from JBGAboutSectionRenderer import AboutSectionRenderer, build_about_section_blocks, partial_review_blocks
    from JBGGlobalAnalyzerAI import JBGGlobalAnalyzerAI
    from JBGGlobalFindingsRenderer import GlobalFindingsRenderer
    from JBGReadabilityCommentRenderer import ReadabilityCommentRenderer
    from JBGReadabilityMetrics import (
        compute_document_readability,
        compute_document_readability_from_files,
    )


class JBGLanguageImprover:
    """
    Ny orchestration-klass för den ombyggda pipelinen.

    Ansvar:
    - extrahera dokumentstruktur
    - köra AI-suggestorn
    - bygga ChangePlan
    - applicera SimpleMarkupRenderer på DOCX
    - spara slutresultat

    Denna version är avsedd för test av den nya DOCX-kedjan.
    """

    def __init__(
        self,
        input_path,
        api_key,
        model,
        prompt_policy,
        temperature,
        include_motivations,
        logger,
        progress_callback=None,
        save_intermediate_json=True,
        docx_mode=None,
        include_about_section=True,
        prompt_customized=None,
        compute_readability=True,
        global_review=False,
        word_level_changes=True,
        edit_level=None,
        prompt_id=None,
        prompt_version=None,
        prompt_label=None,
        prompt_policy_version=None,
        **kwargs,
    ):
        self.input_path = input_path
        self.api_key = api_key
        self.model = model
        self.prompt_policy = build_local_prompt(prompt_policy, edit_level)
        self.temperature = temperature
        self.include_motivations = include_motivations
        self.logger = logger
        self.progress_callback = progress_callback
        self.save_intermediate_json = save_intermediate_json

        self.docx_mode = docx_mode or "simple"
        self.include_about_section = bool(include_about_section)
        self.compute_readability = bool(compute_readability)
        self.global_review = bool(global_review)
        self.word_level_changes = bool(word_level_changes)
        self.extra_kwargs = kwargs
        self.edit_level = edit_level
        self.edit_profile = get_edit_profile(edit_level)

        if self.docx_mode not in {"simple", "tracked"}:
            raise ValueError(f"Unsupported docx_mode: {self.docx_mode}")
        
        if kwargs:
            self.logger.warning(f"Unused JBGLanguageImprover kwargs: {list(kwargs.keys())}")

        self.structure_json = input_path.replace(
            os.path.splitext(input_path)[1], "_structure.json"
        )
        self.suggestions_json = input_path.replace(
            os.path.splitext(input_path)[1], "_suggestions.json"
        )
        self.filter_report_json = input_path.replace(
            os.path.splitext(input_path)[1], "_suggestion_filter_report.json"
        )
        self.run_summary_json = input_path.replace(
            os.path.splitext(input_path)[1], "_run_summary.json"
        )
        self.global_findings_json = input_path.replace(
            os.path.splitext(input_path)[1], "_global_findings.json"
        )
        self.global_result = None

        self.usage_tracker = UsageTracker()
        self.review_control = ReviewControl()
        self.run_summary = RunSummary(
            input_filename=os.path.basename(input_path),
            model=model,
            docx_mode=self.docx_mode,
            temperature=temperature,
            include_motivations=bool(include_motivations),
            include_about_section=self.include_about_section,
            prompt_customized=prompt_customized,
            prompt_id=prompt_id,
            prompt_version=prompt_version,
            prompt_label=prompt_label,
            prompt_policy_version=prompt_policy_version,
            compute_readability=self.compute_readability,
            global_review=self.global_review,
            edit_level=self.edit_level,
            edit_profile=self.edit_profile.key if self.edit_profile else None,
        )
        build = get_build_info()
        self.run_summary.app_version = build["version"]
        self.run_summary.app_commit = build["commit"] or None
        self.run_summary.app_environment = build["environment"]

        self.structure = None
        self.validated_suggestions = []
        self.change_plans = []
        self.render_results = []

    # ------------------------------------------------------------------
    # Publikt API
    # ------------------------------------------------------------------

    def run(self, output_path=None):
        ext = os.path.splitext(self.input_path)[1].lower()

        if ext != ".docx":
            raise ValueError(
                "Den här nya JBGLanguageImprover-versionen stödjer i detta skede bara .docx "
                "för test av den ombyggda Word-pipelinen."
            )

        global_pool = global_future = None
        try:
            self._report("Analyserar dokumentets struktur...")
            self.structure = self._extract_structure()

            # Den globala granskningen bygger bara på strukturen och körs därför
            # vid sidan av den lokala, i stället för efter den.
            if self.global_review:
                global_pool = ThreadPoolExecutor(max_workers=1, thread_name_prefix="jbg-global")
                global_future = global_pool.submit(self._run_global_review)

            self._report("Skickar dokumentet till språkmodellen för förslag...")
            self.validated_suggestions = self._generate_suggestions()

            if self.compute_readability:
                self._report("Beräknar läsbarhet (LIX) före och efter...")
                self._compute_readability()
            else:
                self.logger.info("LIX computation disabled by user")

            if global_future is not None:
                self._report("Väntar på granskningen av dokumentet som helhet...")
                global_future.result()   # fel hanteras i _run_global_review

            self._set_review_outcome()
            self._report("Bygger ändringsplan...")
            self.change_plans = self._build_change_plans()

            if self.docx_mode == "tracked":
                self._report("Applicerar spåra ändringar i Word-dokumentet...")
            else:
                self._report("Applicerar enkel markup i Word-dokumentet...")

            final_output_path = self._render_docx(output_path=output_path)
        except Exception as exc:
            failure = as_review_failure(exc, "job", "pipeline")
            failure.log(self.logger)
            self.run_summary.finish(succeeded=False, failure=failure)
            raise ReviewFailed(failure) from None
        else:
            self.run_summary.finish(succeeded=True)
        finally:
            if global_pool is not None:
                global_pool.shutdown(wait=True)
            if self.review_control.stopped_by is not None:
                self.run_summary.stopped_by = self.review_control.stopped_by.to_dict()
            self._save_run_summary()

        self._report("Delvis granskning klar." if self.run_summary.review_outcome == "partial" else "Klart.")
        return final_output_path

    def _set_review_outcome(self):
        # Both review phases have finished; include the stop reason in the
        # report before rendering, not only in the final diagnostic JSON.
        if self.review_control.stopped_by is not None:
            self.run_summary.stopped_by = self.review_control.stopped_by.to_dict()
        local = self.run_summary.local_review or {}
        global_summary = self.run_summary.global_findings or {}
        global_coverage = global_summary.get("coverage") or {}
        local_incomplete = local.get("completed", 0) < local.get("planned", 0)
        global_incomplete = self.global_review and (
            bool(global_summary.get("errors")) or
            global_coverage.get("completed", 0) < global_coverage.get("planned", 0)
        )
        if local_incomplete and not local.get("completed"):
            # A successful optional global call cannot replace the required
            # local review when no nonempty local part completed.
            raise ReviewFailed(self._first_review_failure())
        if global_incomplete and not local.get("completed") and not global_coverage.get("completed"):
            raise ReviewFailed(self._first_review_failure())
        self.run_summary.review_outcome = "partial" if local_incomplete or global_incomplete else "complete"

    def _first_review_failure(self):
        if self.review_control.stopped_by is not None:
            return self.review_control.stopped_by
        rows = self.run_summary.local_failures or (self.run_summary.global_findings or {}).get("failures", [])
        if rows:
            row = rows[0]
            return ReviewFailure(row["code"], row["phase"], row["stage"], row["part"])
        return ReviewFailure("review_failed", "job", "pipeline")

    def mark_delivery_failure(self, failure: ReviewFailure):
        """The HTTP worker could not publish the successfully rendered file."""
        self.run_summary.finish(succeeded=False, failure=failure)
        self._save_run_summary()

    # ------------------------------------------------------------------
    # Steg 1: Extraktion
    # ------------------------------------------------------------------

    def _extract_structure(self):
        extractor = DocumentStructureExtractor(self.input_path, self.logger)
        structure = extractor.extract()

        if self.save_intermediate_json:
            saved_path = extractor.save_as_json(self.structure_json)
            self.logger.info(f"Saved structure JSON: {saved_path}")

        return structure

    # ------------------------------------------------------------------
    # Steg 2: Suggestor
    # ------------------------------------------------------------------

    def _generate_suggestions(self):
        ai = JBGLangImprovSuggestorAI(
            api_key=self.api_key,
            model=self.model,
            prompt_policy=self.prompt_policy,
            temperature=self.temperature,
            logger=self.logger,
            progress_callback=self.progress_callback,
            strict_validation=True,
            allow_normalized_matches=True,
            usage_tracker=self.usage_tracker,
            usage_phase="local",
            assess_changes=self.edit_profile is not None,
            review_control=self.review_control,
        )

        # Suggestorn arbetar mot strukturfilen
        if not os.path.exists(self.structure_json):
            with open(self.structure_json, "w", encoding="utf-8") as f:
                json.dump(self.structure, f, indent=2, ensure_ascii=False)

        ai.load_structure(self.structure_json)
        try:
            ai.suggest_changes_token_aware_batching()
        finally:
            self.run_summary.local_failures = [failure.to_dict() for failure in ai.review_failures]
            self.run_summary.local_review = ai.review_parts.summary(self.review_control.attempts("local"))
        self.run_summary.edit_level_applied = (
            self.edit_profile is not None and self.run_summary.local_review["completed"] > 0
        )
        self.logger.info("Edit level: %s; profile: %s; applied: %s",
                         self.edit_level, self.run_summary.edit_profile,
                         self.run_summary.edit_level_applied)

        if self.save_intermediate_json:
            suggestions_path = ai.save_as_json(self.suggestions_json, use_validated=True)
            filter_report_path = ai.save_filter_report(self.filter_report_json)
            self.logger.info(f"Saved validated suggestions JSON: {suggestions_path}")
            self.logger.info(f"Saved suggestion filter report: {filter_report_path}")

        if self.edit_profile is not None:
            self.run_summary.model_assessments = summarize_assessments(
                ai.json_suggestions or [], ai.validated_suggestions, risk_filter_active=True
            )
            self.logger.info("Model assessments: %s", self.run_summary.model_assessments)

        self.run_summary.quality_guards = summarize_quality_guards(
            ai.filtered_review, self.edit_profile is not None
        )
        self.logger.info("Quality guards: %s", self.run_summary.quality_guards)

        self.run_summary.independent_corrections = {
            "mode": "active" if self.edit_profile is not None else "disabled",
            "parents_replaced": sum(any(i.code == "split_parent_replaced" for i in row.issues)
                                    for row in ai.filtered_review),
            "recovered": sum(any(i.code == "split_recovered" for i in row.issues)
                             for row in ai.filtered_review),
        }
        counts = self.run_summary.local_suggestions
        counts.raw = len(ai.json_suggestions or [])
        counts.validated = len(ai.filtered_review) - self.run_summary.independent_corrections["recovered"]
        counts.accepted = len(ai.validated_suggestions)

        self.logger.info(f"Validated suggestions count: {len(ai.validated_suggestions)}")
        self._accepted_suggestion_dicts = [
            ai._suggested_change_to_output_dict(s) for s in ai.validated_suggestions
        ]
        # An entirely failed nonempty local review cannot be presented as
        # a valid empty result. Partial successes survive to rendering, with
        # a mandatory warning and explicit outcome set after both phases.
        coverage = self.run_summary.local_review
        if coverage["planned"] and not coverage["completed"]:
            self.validated_suggestions = ai.validated_suggestions
            raise ReviewFailed(self._first_review_failure())
        return ai.validated_suggestions

    # ------------------------------------------------------------------
    # Steg 2b: Läsbarhet (LIX) - deterministiskt, enbart från JSON
    # ------------------------------------------------------------------

    def _compute_readability(self):
        """
        LIX före/efter beräknas från strukturfilen och förslagsfilen.
        Fel här får aldrig stoppa körningen.
        """
        try:
            if (
                self.save_intermediate_json
                and os.path.exists(self.structure_json)
                and os.path.exists(self.suggestions_json)
            ):
                report = compute_document_readability_from_files(
                    self.structure_json, self.suggestions_json
                )
            else:
                report = compute_document_readability(
                    self.structure, getattr(self, "_accepted_suggestion_dicts", [])
                )
        except Exception:
            self.logger.warning("Readability computation failed")
            return None

        data = report.to_dict()
        self.run_summary.readability = data
        self.logger.info(
            f"LIX before: {data['before']['lix']} ({data['before']['band']}), "
            f"LIX after: {data['after']['lix']} ({data['after']['band']}), "
            f"delta: {data['lix_delta']}"
        )
        return data

    # ------------------------------------------------------------------
    # Steg 3: Planning
    # ------------------------------------------------------------------

    def _build_change_plans(self):
        diff_engine = TokenDiffEngine(logger=self.logger)
        planner = ChangePlanner(
            structure=self.structure,
            diff_engine=diff_engine,
            logger=self.logger,
        )

        # Optional diagnostic middleware. Always pass ORIGINAL proposals to
        # the planner: no rendering, counting or motivation changes in shadow mode.
        if os.environ.get("JBG_SUGGESTION_SPLIT_SHADOW") == "1":
            try:
                try:
                    from app.src.JBGSuggestionSplitShadow import SuggestionSplitShadow
                except ModuleNotFoundError:
                    from JBGSuggestionSplitShadow import SuggestionSplitShadow
                shadow = SuggestionSplitShadow().analyze(self.validated_suggestions, self.structure)
                self.logger.info(
                    "Suggestion split shadow: %s/%s original proposals are candidates",
                    shadow["split_candidates"], shadow["original_proposals"],
                )
                if self.save_intermediate_json:
                    path = os.path.splitext(self.input_path)[0] + "_suggestion_split_shadow.json"
                    with open(path, "w", encoding="utf-8") as handle:
                        json.dump(shadow, handle, ensure_ascii=False, indent=2)
                    self.logger.info("Saved suggestion split shadow report: %s", path)
            except Exception:
                self.logger.warning("Suggestion split shadow analysis skipped")

        # Optional diagnostic probe: render *only* split candidates in fresh,
        # disposable packages. The real planner still receives original proposals.
        # This deliberately does not enable splitting in delivered DOCX files.
        if (os.environ.get("JBG_SUGGESTION_SPLIT_DRY_RUN") == "1"
                and self.docx_mode == "tracked" and self.word_level_changes):
            try:
                try:
                    from app.src.JBGSuggestionSplitDryRun import SuggestionSplitDryRun
                except ModuleNotFoundError:
                    from JBGSuggestionSplitDryRun import SuggestionSplitDryRun
                dry_run = SuggestionSplitDryRun().analyze(
                    self.validated_suggestions, self.structure, self.input_path, self.logger
                )
                self.logger.info(
                    "Suggestion split dry-run: %s candidate proposals, %s promoted (isolated)",
                    dry_run["probed_proposals"],
                    dry_run["candidate_outcomes"]["promoted_to_word_level"],
                )
                if self.save_intermediate_json:
                    path = os.path.splitext(self.input_path)[0] + "_suggestion_split_dry_run.json"
                    with open(path, "w", encoding="utf-8") as handle:
                        json.dump(dry_run, handle, ensure_ascii=False, indent=2)
                    self.logger.info("Saved suggestion split dry-run report: %s", path)
            except Exception:
                self.logger.warning("Suggestion split dry-run skipped")

        # Keep the actual list so even an interrupted planning step can be inspected.
        self.run_summary.proposal_outcomes = planner.proposal_outcomes
        plans = planner.build_plans(self.validated_suggestions)
        self.run_summary.local_suggestions.planned = len(plans)
        self.run_summary.local_suggestions.planning_skipped = sum(
            outcome["planning_status"] == "skipped"
            for outcome in planner.proposal_outcomes
        )

        self.logger.info(f"Built change plans: {len(plans)}")

        overlapping = [p for p in plans if "overlapping_change_conflict" in p.notes]
        if overlapping:
            self.logger.warning(
                f"Detected overlapping change plans: {len(overlapping)}"
            )

        return plans

    # ------------------------------------------------------------------
    # Steg 4: Rendering
    # ------------------------------------------------------------------

    def _render_docx(self, output_path=None):
        if output_path is None:
            base, ext = os.path.splitext(self.input_path)
            suffix = "_tracked_changes" if self.docx_mode == "tracked" else "_simple_markup"
            output_path = f"{base}{suffix}{ext}"

        with DocxPackage(self.input_path, self.logger) as pkg:
            if self.docx_mode == "tracked":
                renderer = TrackedChangesRenderer(pkg, self.logger, word_level_changes=self.word_level_changes)
            else:
                renderer = SimpleMarkupRenderer(pkg, self.logger)

            self.render_results = renderer.apply_plans(self.change_plans)
            self._record_render_outcomes()
            if self.docx_mode == "tracked" and self.word_level_changes:
                # Counts are based on successfully rendered suggestions, not
                # the number of OOXML revisions created for each suggestion.
                from collections import Counter
                successful = [r for r in self.render_results if r.applied]
                outcomes = Counter(r.word_level_status for r in successful)
                reasons = Counter(r.word_level_fallback_reason for r in successful
                                  if r.word_level_status == "span_fallback")
                # This counter is separate from span fallback: an unsafe
                # non-text run is deliberately NOT rewritten or commented on.
                unsafe = Counter()
                for result in self.render_results:
                    if not result.applied and result.reason_code == "unsafe_span_run_content":
                        for tag in result.unsafe_span_elements:
                            if tag:
                                unsafe[tag] += 1
                self.run_summary.word_level_diagnostics = {
                    "enabled": True,
                    "word_level": outcomes["word_level"],
                    "span_fallback": outcomes["span_fallback"],
                    "fallback_reasons": dict(sorted(reasons.items())),
                    "unsafe_span_skipped": sum(
                        not r.applied and r.reason_code == "unsafe_span_run_content"
                        for r in self.render_results
                    ),
                    "unsafe_span_elements": dict(sorted(unsafe.items())),
                }

            counts = self.run_summary.local_suggestions
            counts.applied = len([r for r in self.render_results if r.applied])
            counts.failed = len([r for r in self.render_results if not r.applied])

            self.comment_results = []
            if self.include_motivations and self.docx_mode == "tracked":
                comments_renderer = CommentsRenderer(pkg, self.logger)
                self.comment_results = comments_renderer.apply_comments_for_results(self.render_results)

                comment_applied = len([r for r in self.comment_results if r.applied])
                comment_failed = len([r for r in self.comment_results if not r.applied])
                self.logger.info(f"Comments applied: {comment_applied}")
                self.logger.info(f"Comments skipped/failed: {comment_failed}")

                for result in self.comment_results:
                    if not result.applied:
                        target = result.plan.target
                        label = f"{target.element_type}:{target.element_id}"
                        self.logger.warning(f"Comment skipped/failed for {label}: {result.message}")

            self.run_summary.local_suggestions.comments_applied = len(
                [r for r in self.comment_results if r.applied]
            )

            if self.global_result is not None and self.global_result.findings:
                self._render_global_findings(pkg)

            if not self.include_about_section and self.run_summary.readability:
                # Preserve the selected LIX presentation even with a forced partial notice.
                self._render_readability_comment(pkg)
            if self.include_about_section or self.run_summary.review_outcome == "partial":
                self._render_about_section(pkg)

            try:
                final_output_path = pkg.save(output_path)
            except Exception:
                raise ReviewFailed(ReviewFailure("result_write_failed", "job", "result")) from None

        applied_count = self.run_summary.local_suggestions.applied
        failed_count = self.run_summary.local_suggestions.failed

        self.logger.info(f"Render mode: {self.docx_mode}")
        self.logger.info(f"Render applied: {applied_count}")
        self.logger.info(f"Render skipped/failed: {failed_count}")

        return final_output_path

    def _record_render_outcomes(self):
        # Renderers group by target and execute right-to-left. Join by the
        # original accepted-list index, never by order or element_id alone.
        by_index = {
            row["proposal_index"]: row
            for row in (self.run_summary.proposal_outcomes or [])
        }
        for result in self.render_results:
            index = result.plan.proposal_index
            row = by_index.get(index)
            reason = None if result.applied else (result.reason_code or "unexpected_render_error")
            if row is not None:
                row["rendering_status"] = "applied" if result.applied else "skipped"
                row["rendering_reason"] = reason
                if reason == "unsafe_span_run_content":
                    row["unsafe_span_elements"] = list(result.unsafe_span_elements)
                if result.applied and getattr(result, "word_level_status", None):
                    row["word_level_status"] = result.word_level_status
                    row["word_level_fallback_reason"] = result.word_level_fallback_reason
            if not result.applied:
                log_skipped_proposal(
                    self.logger, index, row["element_type"] if row else None,
                    row["element_id"] if row else None, "rendering", reason,
                    footnote_id=row["footnote_id"] if row else None,
                    unsafe_elements=result.unsafe_span_elements,
                )

    # ------------------------------------------------------------------
    # Hjälpare
    # ------------------------------------------------------------------

    # ------------------------------------------------------------------
    # Steg 2c: Global granskning (dokumentnivå)
    # ------------------------------------------------------------------

    def _run_global_review(self):
        """Fel här får aldrig stoppa körningen; det lokala resultatet levereras ändå."""
        self._report("Granskar dokumentet som helhet...")
        try:
            analyzer = JBGGlobalAnalyzerAI(
                api_key=self.api_key,
                model=self.model,
                temperature=self.temperature,
                logger=self.logger,
                usage_tracker=self.usage_tracker,
                progress_callback=self.progress_callback,
                review_control=self.review_control,
            )
            self.global_result = analyzer.analyze(self.structure)
            self.run_summary.global_findings = self.global_result.summary()
            if self.save_intermediate_json:
                try:
                    path = self.global_result.save(self.global_findings_json)
                    self.logger.info(f"Saved global findings JSON: {path}")
                except Exception:
                    self.logger.warning("Could not save global findings JSON")
        except Exception as exc:
            failure = as_review_failure(exc, "global", "pipeline")
            failure.log(self.logger)
            self.global_result = None
            self.run_summary.global_findings = {
                "accepted": 0, "errors": [failure.message], "failures": [failure.to_dict()],
            }

    def _render_global_findings(self, pkg):
        self._report("Lägger till kommentarer från den globala granskningen...")
        try:
            results = GlobalFindingsRenderer(pkg, self.logger, self.structure).apply(
                self.global_result.findings
            )
            applied = len([r for r in results if r.applied])
        except Exception:
            self.logger.warning("Could not render global findings")
            applied = 0
        if self.run_summary.global_findings is not None:
            self.run_summary.global_findings["comments_applied"] = applied

    # ------------------------------------------------------------------
    # Steg 5: Avsnittet "Om klarspråkningen"
    # ------------------------------------------------------------------

    def _render_about_section(self, pkg):
        """The normal optional section is best effort; partial warning is mandatory."""
        self._report("Lägger till avsnittet Om klarspråkningen...")
        required = self.run_summary.review_outcome == "partial"
        try:
            self.run_summary.usage = self.usage_tracker.to_dict()
            if self.include_about_section:
                blocks = build_about_section_blocks(
                    self.run_summary.to_dict(), tracked=self.docx_mode == "tracked"
                )
            else:
                blocks = partial_review_blocks(self.run_summary.to_dict(), heading=True)
            result = AboutSectionRenderer(pkg, self.logger).apply(
                blocks, tracked=self.docx_mode == "tracked"
            )
            self.run_summary.about_section = {
                "applied": result.applied,
                "message": result.message,
                "heading_style_id": result.heading_style_id,
                "replaced_existing": result.replaced_existing,
                "partial_notice": required and result.applied,
            }
            if required and not result.applied:
                raise RuntimeError("Mandatory partial notice not applied")
        except Exception:
            message = "Kunde inte lägga till avsnittet Om klarspråkningen."
            self.logger.warning(message)
            self.run_summary.about_section = {"applied": False, "message": message}
            if required:
                raise ReviewFailed(ReviewFailure("partial_notice_failed", "job", "result")) from None

    def _render_readability_comment(self, pkg):
        """Fel här får aldrig stoppa körningen."""
        self._report("Lägger till LIX-värdet som kommentar vid titeln...")
        try:
            result = ReadabilityCommentRenderer(pkg, self.logger, self.structure).apply(
                self.run_summary.readability
            )
            self.run_summary.lix_comment = {
                "applied": result.applied, "message": result.message, "element_id": result.element_id,
            }
        except Exception:
            message = "Kunde inte lägga till LIX-kommentaren."
            self.logger.warning(message)
            self.run_summary.lix_comment = {"applied": False, "message": message}

    def _save_run_summary(self):
        self.run_summary.usage = self.usage_tracker.to_dict()
        total = self.run_summary.usage.get("total", {})
        self.logger.info(
            f"Token usage total: calls={total.get('calls', 0)}, "
            f"prompt={total.get('prompt_tokens', 0)}, "
            f"completion={total.get('completion_tokens', 0)}"
        )
        if not self.save_intermediate_json:
            return
        try:
            path = self.run_summary.save(self.run_summary_json)
            self.logger.info(f"Saved run summary JSON: {path}")
        except Exception:
            self.logger.warning("Could not save run summary")

    def _report(self, message: str):
        self.logger.info(message)
        if self.progress_callback is not None:
            try:
                self.progress_callback(message)
            except Exception:
                self.logger.warning("Progress callback failed")


def main():
    if len(sys.argv) not in (6, 7, 8):
        print(
            f"Usage: python {os.path.basename(__file__)} "
            "<document_path> <api_key> <model> <prompt_policy_file> <custom_addition_file> [docx_mode] [temperature]"
        )
        sys.exit(1)

    input_path = sys.argv[1]
    api_key = sys.argv[2]
    model = sys.argv[3]
    policy_path = sys.argv[4]
    custom_path = sys.argv[5]

    docx_mode = "simple"
    temperature = 0.3

    if len(sys.argv) >= 7:
        arg6 = sys.argv[6]
        if arg6 in {"simple", "tracked"}:
            docx_mode = arg6
        else:
            temperature = float(arg6)

    if len(sys.argv) == 8:
        temperature = float(sys.argv[7])

    try:
        full_prompt = compose_cli_prompt(policy_path, custom_path)
    except (OSError, ValueError):
        print("Kunde inte läsa eller validera promptinstruktionen.", file=sys.stderr)
        sys.exit(1)

    logger = logging.getLogger("jbg-language-improver")
    logger.setLevel(logging.INFO)
    handler = logging.StreamHandler(sys.stdout)
    handler.setFormatter(logging.Formatter("%(asctime)s - %(levelname)s - %(message)s"))
    logger.handlers.clear()
    logger.addHandler(handler)

    improver = JBGLanguageImprover(
        input_path=input_path,
        api_key=api_key,
        model=model,
        prompt_policy=full_prompt,
        temperature=temperature,
        include_motivations=False,
        logger=logger,
        progress_callback=None,
        save_intermediate_json=True,
        docx_mode=docx_mode,
    )

    try:
        final_path = improver.run()
        logger.info(f"Final output saved to: {final_path}")
    except Exception as exc:
        as_review_failure(exc, "job", "pipeline").log(logger)
        sys.exit(1)


if __name__ == "__main__":
    main()