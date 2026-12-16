"""Frozen, text-free outcome accounting; no language-model call is needed."""
import json
import logging
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document
from lxml import etree

from app.src.JBGChangePlanner import ChangePlanner
from app.src.JBGDataRetention import DEBUG_ENV_VAR
from app.src.JBGDocxPackage import DocxPackage, W_NS
from app.src.JBGLangImprovSuggestorAI import SuggestedChange
from app.src.JBGLanguageImprover import JBGLanguageImprover
from app.src.JBGSimpleMarkupRenderer import SimpleMarkupRenderer
from app.src.JBGTokenDiffEngine import TokenDiffEngine
from app.src.JBGTrackedChangesRenderer import TrackedChangesRenderer

W = f"{{{W_NS}}}"
NS = {"w": W_NS}
PRIVATE = "KÄNSLIG_TESTTEXT"
PRIVATE_NEW = "KÄNSLIG_NY_TESTTEXT"
PRIVATE_MOTIVATION = "KÄNSLIG_MOTIVERING"


def suggestion(element_id, old, new, kind="paragraph", footnote_id=None):
    return SuggestedChange(kind, element_id, footnote_id, old, new,
                           PRIVATE_MOTIVATION, "exact")


class ProposalDiagnosticsTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.source = self.root / "source.docx"
        self.logger = logging.getLogger(f"proposal-diagnostics-{id(self)}")
        self.logger.propagate = False
        self.logger.addHandler(logging.NullHandler())

    def run_frozen(self, proposals, mode, source=None, word_level=True):
        improver = JBGLanguageImprover(
            str(source or self.source), "", "unused", "", 0, False, self.logger,
            docx_mode=mode, word_level_changes=word_level,
            include_about_section=False, compute_readability=False,
            save_intermediate_json=True,
        )

        def freeze():
            improver.run_summary.local_suggestions.accepted = len(proposals)
            return proposals

        with patch.object(improver, "_generate_suggestions", side_effect=freeze), \
             patch.dict(os.environ, {DEBUG_ENV_VAR: ""}):
            with self.assertLogs(self.logger, level="INFO") as captured:
                output = improver.run(str(self.root / f"{mode}-{word_level}.docx"))
        summary = json.loads(Path(improver.run_summary_json).read_text(encoding="utf-8"))
        self.assertTrue(summary["succeeded"])
        self.assertTrue(Path(output).is_file())
        counts = summary["local_suggestions"]
        rows = summary["proposal_outcomes"]
        self.assertEqual(len(rows), len(proposals))
        self.assertEqual([r["proposal_index"] for r in rows], list(range(1, len(proposals) + 1)))
        self.assertEqual(counts["accepted"], counts["planned"] + counts["planning_skipped"])
        self.assertEqual(counts["planned"], counts["applied"] + counts["failed"])
        self.assertEqual(counts["applied"], sum(r["rendering_status"] == "applied" for r in rows))
        self.assertEqual(counts["failed"], sum(r["rendering_status"] == "skipped" for r in rows))
        self.assertEqual(counts["planning_skipped"], sum(r["planning_status"] == "skipped" for r in rows))
        combined = json.dumps(rows, ensure_ascii=False) + "\n".join(captured.output)
        for text in (PRIVATE, PRIVATE_NEW, PRIVATE_MOTIVATION):
            self.assertNotIn(text, combined)
        return improver, summary, "\n".join(captured.output), Path(output)

    def test_accounting_uses_original_index_in_both_modes(self):
        doc = Document()
        doc.add_paragraph("Vi granskar ansökningar och skriver beslut.")
        doc.add_paragraph("Vi läser texterna varje dag.")
        doc.save(self.source)
        proposals = [
            suggestion("paragraph_1", "granskar", "kontrollerar"),
            suggestion("paragraph_2", "läser texterna", "granskar texterna"),
            suggestion("paragraph_1", "beslut", "rapporter"),
            suggestion("paragraph_2", "texterna varje dag", "texterna dagligen"),
            suggestion("paragraph_1", PRIVATE, PRIVATE_NEW),
            suggestion(PRIVATE, "ord", "text"),
        ]
        for mode, word_level in (("tracked", True), ("tracked", False), ("simple", False)):
            with self.subTest(mode=mode, word_level=word_level):
                improver, summary, log, _ = self.run_frozen(proposals, mode, word_level=word_level)
                rows = summary["proposal_outcomes"]
                self.assertEqual([r["rendering_status"] for r in rows], [
                    "applied", "skipped", "applied", "skipped", "not_attempted", "not_attempted",
                ])
                self.assertEqual([r["rendering_reason"] for r in rows], [
                    None, "overlapping_change_conflict", None, "overlapping_change_conflict",
                    "planning_skipped", "planning_skipped",
                ])
                self.assertEqual(rows[4]["planning_reason"], "planning_anchor_unresolved")
                self.assertEqual(rows[5]["planning_reason"], "unknown_element_id")
                self.assertIsNone(rows[5]["element_id"])
                self.assertEqual(rows[0]["element_id"], "paragraph_1")
                self.assertEqual(rows[2]["element_id"], "paragraph_1")
                self.assertEqual([r.plan.proposal_index for r in improver.render_results[:2]], [3, 1])
                for index in (2, 4, 5, 6):
                    self.assertIn(f"proposal_index={index} ", log)
                self.assertIn("reason=planning_anchor_unresolved", log)
                self.assertIn("reason=overlapping_change_conflict", log)

    def test_cross_paragraph_footnote_is_diagnosed_in_both_modes(self):
        doc = Document()
        paragraph = doc.add_paragraph("En fotnot.")
        etree.SubElement(paragraph.add_run()._r, W + "footnoteReference").set(W + "id", "7")
        doc.save(self.source)
        enriched = self.root / "footnotes.docx"
        with DocxPackage(str(self.source), self.logger) as package:
            tree = package.read_footnotes_tree(create_if_missing=True)
            footnote = etree.SubElement(tree.getroot(), W + "footnote")
            footnote.set(W + "id", "7")
            for text in ("Första stycket innehåller ", "andra texten."):
                p = etree.SubElement(footnote, W + "p")
                etree.SubElement(etree.SubElement(p, W + "r"), W + "t").text = text
            package.write_footnotes_tree(tree)
            package.ensure_office_relationship("footnotes", "footnotes.xml")
            package.ensure_content_type_override(
                "/word/footnotes.xml",
                "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
            )
            package.save(str(enriched))
        proposals = [suggestion("footnote_1", "innehåller andra", "avser annan", "footnote", "7")]
        for mode, word_level in (("tracked", True), ("tracked", False), ("simple", False)):
            with self.subTest(mode=mode, word_level=word_level):
                _, summary, log, output = self.run_frozen(proposals, mode, enriched, word_level)
                row = summary["proposal_outcomes"][0]
                self.assertEqual(row["element_id"], "footnote_1")
                self.assertEqual(row["element_type"], "footnote")
                self.assertEqual(row["footnote_id"], "7")
                self.assertEqual(row["rendering_status"], "skipped")
                self.assertEqual(row["rendering_reason"], "footnote_anchor_not_editable")
                self.assertIn("footnote_id=7", log)
                with DocxPackage(str(output), self.logger) as package:
                    texts = package.read_footnotes_tree().xpath("//w:t/text()", namespaces=NS)
                self.assertEqual(texts, ["Första stycket innehåller ", "andra texten."])

    def test_opaque_footnote_reference_keeps_existing_guard_and_is_counted(self):
        doc = Document()
        run = doc.add_paragraph().add_run("En text om ett beslut.")
        etree.SubElement(run._r, W + "footnoteReference").set(W + "id", "9")
        doc.save(self.source)
        proposals = [suggestion("paragraph_1", "ett beslut", "flera beslut")]
        for enabled in (True, False):
            with self.subTest(word_level=enabled):
                _, summary, log, output = self.run_frozen(proposals, "tracked", word_level=enabled)
                row = summary["proposal_outcomes"][0]
                self.assertEqual(row["rendering_status"], "skipped")
                self.assertEqual(row["rendering_reason"], "unsafe_span_run_content")
                self.assertEqual(row["unsafe_span_elements"], ["footnoteReference"])
                self.assertIn("unsafe_span_elements=footnoteReference", log)
                if enabled:
                    self.assertEqual(summary["word_level_diagnostics"]["unsafe_span_skipped"], 1)
                    self.assertEqual(summary["word_level_diagnostics"]["unsafe_span_elements"],
                                     {"footnoteReference": 1})
                with DocxPackage(str(output), self.logger) as package:
                    tree = package.read_document_tree()
                    self.assertEqual(tree.xpath("//w:footnoteReference/@w:id", namespaces=NS), ["9"])
                    self.assertFalse(tree.xpath("//w:ins | //w:del", namespaces=NS))

    def test_stale_anchor_never_relocates_and_has_own_reason(self):
        doc = Document()
        doc.add_paragraph("Det aktuella beslutet gäller.")
        doc.save(self.source)
        stale = {"type": "docx", "elements": [{
            "element_id": "paragraph_1", "type": "paragraph",
            "text": "Ett tidigare beslut gäller.",
        }]}
        proposals = [suggestion("paragraph_1", "beslut", "avgörande")]
        for mode, word_level in (("tracked", True), ("tracked", False), ("simple", False)):
            with self.subTest(mode=mode, word_level=word_level), patch.object(
                    JBGLanguageImprover, "_extract_structure", return_value=stale):
                _, summary, _, output = self.run_frozen(proposals, mode, word_level=word_level)
                self.assertEqual(summary["proposal_outcomes"][0]["rendering_reason"],
                                 "anchor_prefix_mismatch")
                self.assertEqual(Document(output).paragraphs[0].text,
                                 "Det aktuella beslutet gäller.")

    def test_unexpected_render_errors_do_not_export_exception_text(self):
        doc = Document()
        doc.add_paragraph("En text om ett beslut.")
        doc.save(self.source)
        proposals = [suggestion("paragraph_1", "ett beslut", "flera beslut")]
        for mode, renderer in (("tracked", TrackedChangesRenderer), ("simple", SimpleMarkupRenderer)):
            with self.subTest(mode=mode), patch.object(
                    renderer, "_apply_document_plan", side_effect=ValueError(PRIVATE)):
                _, summary, log, _ = self.run_frozen(proposals, mode)
                row = summary["proposal_outcomes"][0]
                self.assertEqual(row["rendering_reason"], "unexpected_render_error")
                self.assertIn("reason=unexpected_render_error", log)

    def test_unknown_planning_error_is_classified_without_exception_text(self):
        planner = ChangePlanner({"elements": []}, TokenDiffEngine(), self.logger)
        with patch.object(planner, "_build_single_plan", side_effect=ValueError(PRIVATE)):
            with self.assertLogs(self.logger, level="WARNING") as captured:
                self.assertEqual(planner.build_plans([suggestion(PRIVATE, "a", "b")]), [])
        row = planner.proposal_outcomes[0]
        self.assertEqual(row["planning_reason"], "unexpected_planning_error")
        self.assertNotIn(PRIVATE, json.dumps(row) + "\n".join(captured.output))

    def test_zero_accepted_proposals_produces_empty_outcomes(self):
        doc = Document()
        doc.add_paragraph("En text.")
        doc.save(self.source)
        _, summary, _, _ = self.run_frozen([], "tracked")
        self.assertEqual(summary["proposal_outcomes"], [])
