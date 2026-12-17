"""Public coverage metadata and document reporting are independent of text payloads."""
import json
import unittest

from app.src.JBGReviewOutcome import build_review_details, sanitize_review_details
from app.src.JBGReviewFailures import FAILURES
from app.src.JBGRunSummary import RunSummary
from app.src.JBGAboutSectionRenderer import build_about_section_blocks, partial_review_blocks


PRIVATE = "PRIVATE-KEY-PROMPT-DOCUMENT-PAYLOAD"


def counts(planned=0, completed=0, failed=0, skipped=0, pending=0, attempts=0):
    return dict(planned=planned, completed=completed, failed=failed, skipped=skipped,
                pending=pending, attempts=attempts)


def reason(code, phase):
    return dict(code=code, phase=phase, message=PRIVATE, extra=PRIVATE)


def block_text(blocks):
    return "\n".join("".join(text for text, _ in block.runs) for block in blocks)


class ReviewOutcomeTests(unittest.TestCase):
    def test_empty_document_distinct_from_complete_review_with_zero_proposals(self):
        summary = RunSummary(PRIVATE, PRIVATE, "tracked", local_review=counts(), review_outcome="complete")
        result = summary.to_dict()["review_details"]
        self.assertEqual(result["local"]["state"], "no_text")
        self.assertEqual(result["global"]["state"], "not_requested")
        self.assertEqual(result["reasons"], [])
        self.assertNotIn(PRIVATE, json.dumps(result))
        summary.local_review = counts(2, 2, attempts=3)
        result = summary.to_dict()["review_details"]
        self.assertEqual(result["local"]["state"], "complete")
        self.assertEqual(result["local"]["coverage"]["attempts"], 3)
        self.assertEqual(sanitize_review_details(result, "complete"), result)

    def test_partial_deduplicates_reasons_and_uses_only_catalogue_text(self):
        summary = RunSummary(PRIVATE, PRIVATE, "simple", global_review=True,
                             review_outcome="partial", local_review=counts(4, 1, 1, 2, attempts=2),
                             global_findings={"coverage": counts(2, 0, 0, 2)},
                             local_failures=[reason("openai_quota", "local")] * 2,
                             stopped_by=reason("openai_quota", "local"))
        result = summary.to_dict()["review_details"]
        self.assertEqual(result["local"]["state"], "partial")
        self.assertEqual(result["global"]["state"], "skipped")
        self.assertEqual(result["reasons"], [{"code": "openai_quota", "phase": "local",
                                              "message": FAILURES["openai_quota"][1]}])
        self.assertEqual(sanitize_review_details(result, "partial"), result)
        self.assertNotIn(PRIVATE, json.dumps(result))
        report = block_text(partial_review_blocks(summary.to_dict(), heading=True))
        self.assertIn("DELVIS GRANSKAT", report)
        self.assertIn("1 av 4 delar granskade", report)
        self.assertIn("0 av 2 delar granskade", report)
        self.assertIn(FAILURES["openai_quota"][1], report)
        self.assertNotIn(PRIVATE, report)

    def test_global_pipeline_failure_with_unknown_coverage_is_not_zero_findings(self):
        summary = RunSummary("test.docx", "test", "tracked", global_review=True,
                             review_outcome="partial", local_review=counts(1, 1, attempts=1),
                             global_findings={"errors": [PRIVATE]})
        result = summary.to_dict()["review_details"]
        self.assertEqual(result["global"], {"state": "failed", "coverage": None})
        self.assertEqual(result["reasons"][0]["code"], "review_failed")
        self.assertNotIn(PRIVATE, json.dumps(result))

    def test_corrupted_public_metadata_cannot_invent_counts_or_leak_strings(self):
        summary = RunSummary("test.docx", "test", "simple", review_outcome="partial",
                             local_review=counts(2, 1, 1, attempts=2),
                             local_failures=[reason("openai_unavailable", "local")])
        details = summary.to_dict()["review_details"]
        details["reasons"].extend([reason(PRIVATE, "local"), reason("review_failed", PRIVATE)])
        details["reasons"][0]["message"] = PRIVATE
        details["secret"] = PRIVATE
        safe = sanitize_review_details(details, "partial")
        self.assertNotIn(PRIVATE, json.dumps(safe))
        self.assertEqual(safe["reasons"][0]["message"], FAILURES["openai_unavailable"][1])
        for bad in (False, -1, "1", 27):
            with self.subTest(bad=bad):
                malformed = json.loads(json.dumps(details))
                malformed["local"]["coverage"]["completed"] = bad
                self.assertIsNone(sanitize_review_details(malformed, "partial"))
        self.assertIsNone(sanitize_review_details(details, "complete"))

    def test_complete_report_mentions_optional_phase_and_counts(self):
        summary = RunSummary("test.docx", "test", "tracked", review_outcome="complete",
                             local_review=counts(2, 2, attempts=2))
        text = block_text(build_about_section_blocks(summary.to_dict(), tracked=True))
        self.assertIn("Fullständigt genomförd granskning", text)
        self.assertIn("2 av 2 delar granskade", text)
        self.assertIn("Inte vald", text)
        self.assertNotIn("DELVIS GRANSKAT", text)

    def test_failed_publication_is_failed_even_if_review_completed(self):
        from app.src.JBGReviewFailures import ReviewFailure
        summary = RunSummary("test.docx", "test", "tracked", review_outcome="complete",
                             local_review=counts(1, 1, attempts=1))
        summary.finish(False, ReviewFailure("result_write_failed", "job", "result"))
        details = summary.to_dict()["review_details"]
        self.assertEqual(details["outcome"], "failed")
        self.assertEqual(details["local"]["state"], "complete")
        self.assertEqual(details["reasons"][0]["code"], "result_write_failed")
        self.assertEqual(sanitize_review_details(details, "failed"), details)
