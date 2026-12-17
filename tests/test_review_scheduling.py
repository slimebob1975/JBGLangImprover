"""Deterministic request admission, retry and coverage tests (no API calls)."""
import logging
import os
import unittest
from threading import Barrier
from unittest import mock

import httpx
import openai

from app.src.JBGGlobalAnalyzerAI import JBGGlobalAnalyzerAI
from app.src.JBGLangImprovSuggestorAI import JBGLangImprovSuggestorAI
from app.src.JBGModelClient import ReviewControl, ReviewParts, ReviewSkipped, retry_delay_seconds
from app.src.JBGReviewFailures import ReviewFailed
from tests.runtime_isolation import safe_test_defaults
from tests.test_openai_preflight import api_error, REQUEST
from tests.test_review_failures import fake_client, response


class AdmissionTests(unittest.TestCase):
    def setUp(self):
        self.enterContext(safe_test_defaults())
        self.logger = logging.getLogger("test.scheduling")

    def call(self, control, operation, phase="local"):
        return control.call(operation, phase=phase, logger=self.logger, part=1)

    def test_permanent_failure_stops_both_phases_without_retry(self):
        for status, body_code, failure in (
            (401, None, "openai_key_rejected"),
            (403, None, "openai_model_unavailable"),
            (404, None, "openai_model_unavailable"),
            (429, "insufficient_quota", "openai_quota"),
        ):
            with self.subTest(status=status):
                control = ReviewControl()
                operation = mock.Mock(side_effect=api_error(status, body_code))
                with self.assertRaises(ReviewFailed) as ctx:
                    self.call(control, operation)
                self.assertEqual(ctx.exception.failure.code, failure)
                self.assertEqual(control.stopped_by.code, failure)
                operation.assert_called_once()
                with self.assertRaises(ReviewSkipped):
                    self.call(control, operation, "global")
                self.assertEqual(control.attempts("global"), 0)
                operation.assert_called_once()

    def test_transient_failures_are_retried_but_do_not_stop_job(self):
        for status in (408, 409, 429, 500, 503):
            with self.subTest(status=status):
                control = ReviewControl()
                operation = mock.Mock(side_effect=[api_error(status), "ok"])
                self.assertEqual(self.call(control, operation), "ok")
                self.assertEqual(control.attempts("local"), 2)
                self.assertIsNone(control.stopped_by)

    def test_retry_exhaustion_and_nonretryable_request_are_part_local(self):
        for status, attempts in ((429, 5), (503, 5), (400, 1), (422, 1)):
            with self.subTest(status=status):
                control = ReviewControl()
                operation = mock.Mock(side_effect=api_error(status))
                with self.assertRaises(ReviewFailed):
                    self.call(control, operation)
                self.assertEqual(operation.call_count, attempts)
                self.assertIsNone(control.stopped_by)
                self.assertEqual(self.call(control, lambda: "ok", "global"), "ok")

    def test_retry_after_and_no_retry_header(self):
        def error(headers):
            return openai.APIStatusError("private", response=httpx.Response(
                429, headers=headers, request=REQUEST), body={})
        for headers, delay in (
            ({"retry-after-ms": "1500"}, 1.5),
            ({"retry-after": "4"}, 4),
            ({"retry-after": "121"}, None),
            ({"x-should-retry": "false"}, None),
            ({"retry-after": "invalid"}, 0),
        ):
            with self.subTest(headers=headers):
                self.assertEqual(retry_delay_seconds(error(headers), 0), delay)
                if delay is None:
                    operation = mock.Mock(side_effect=error(headers))
                    with self.assertRaises(ReviewFailed):
                        self.call(ReviewControl(), operation)
                    operation.assert_called_once()

    def test_permanent_stop_during_transient_backoff_cancels_retry(self):
        control = ReviewControl()
        operation = mock.Mock(side_effect=api_error(503))

        def stop_during_wait(delay):
            with self.assertRaises(ReviewFailed):
                self.call(control, mock.Mock(side_effect=api_error(401)), "global")
            return True

        with mock.patch.object(control._stop, "wait", side_effect=stop_during_wait):
            with self.assertRaises(ReviewFailed) as ctx:
                self.call(control, operation)
        self.assertEqual(ctx.exception.failure.code, "openai_unavailable")
        self.assertEqual(control.stopped_by.code, "openai_key_rejected")
        operation.assert_called_once()

    def test_coverage_counts_exclude_unplanned_parts(self):
        coverage = ReviewParts({1, 2, 4})
        coverage.mark(1, "completed")
        coverage.mark(2, "failed")
        coverage.skip_pending()
        self.assertEqual(coverage.summary(3), dict(
            planned=3, completed=1, failed=1, skipped=1, pending=0, attempts=3))
        with self.assertRaises(ValueError):
            coverage.mark(3, "completed")


class SchedulingTests(unittest.TestCase):
    def setUp(self):
        self.enterContext(safe_test_defaults())
        self.logger = logging.getLogger("test.scheduling")
        self.control = ReviewControl()
        self.elements = [{"type": "paragraph", "element_id": f"paragraph_{i}",
                          "text": f"Mening nummer {i}."} for i in range(1, 7)]
        self.structure = {"type": "docx", "elements": self.elements}

    def local(self):
        ai = JBGLangImprovSuggestorAI("test-key", "test-model", "test-policy",
                                     1, self.logger, review_control=self.control)
        ai.json_structured_document = self.structure
        return ai

    def test_rolling_window_preserves_inflight_response_and_skips_rest(self):
        ai = self.local()
        barrier = Barrier(2, timeout=5)

        def create(**kwargs):
            barrier.wait()
            if '"paragraph_1"' in kwargs["messages"][1]["content"]:
                raise api_error(401)
            if not self.control._stop.wait(5):
                raise AssertionError("Permanent stop was not signalled")
            return response()

        call = mock.Mock(side_effect=create)
        with mock.patch("openai.OpenAI", return_value=fake_client(call)), \
             mock.patch.object(ai, "_chunk_elements", return_value=[[e] for e in self.elements]), \
             mock.patch.dict(os.environ, {"JBG_MAX_PARALLEL_MODEL_CALLS": "2"}):
            ai.suggest_changes_token_aware_batching()
        self.assertEqual(call.call_count, 2)
        self.assertEqual(ai.review_parts.summary(self.control.attempts("local")), dict(
            planned=6, completed=1, failed=1, skipped=4, pending=0, attempts=2))
        analyzer = JBGGlobalAnalyzerAI("test-key", "test-model", 1, self.logger,
                                       review_control=self.control)
        with mock.patch("openai.OpenAI") as factory:
            result = analyzer.analyze(self.structure)
        factory.assert_not_called()
        self.assertGreater(result.coverage["skipped"], 0)

    def test_blank_parts_do_not_hide_an_entirely_failed_review(self):
        ai = self.local()
        call = mock.Mock(side_effect=api_error(400))
        blank = {"type": "paragraph", "element_id": "paragraph_7", "text": " "}
        with mock.patch("openai.OpenAI", return_value=fake_client(call)), \
             mock.patch.object(ai, "_chunk_elements", return_value=[[blank], [self.elements[0]]]):
            ai.suggest_changes_token_aware_batching()
        self.assertEqual(ai.review_parts.summary(self.control.attempts("local")), dict(
            planned=1, completed=0, failed=1, skipped=0, pending=0, attempts=1))
        call.assert_called_once()

    def test_valid_empty_proposal_lists_count_as_completed_even_after_part_failure(self):
        ai = self.local()
        call = mock.Mock(side_effect=[api_error(400), response(), response()])
        with mock.patch("openai.OpenAI", return_value=fake_client(call)), \
             mock.patch.object(ai, "_chunk_elements", return_value=[[e] for e in self.elements[:3]]), \
             mock.patch.dict(os.environ, {"JBG_MAX_PARALLEL_MODEL_CALLS": "1"}):
            ai.suggest_changes_token_aware_batching()
        self.assertEqual(ai.review_parts.summary(self.control.attempts("local")), dict(
            planned=3, completed=2, failed=1, skipped=0, pending=0, attempts=3))
        self.assertEqual(ai.validated_suggestions, [])

    def test_global_stops_after_quota_and_preserves_completed_parts(self):
        analyzer = JBGGlobalAnalyzerAI("test-key", "test-model", 1, self.logger,
                                       review_control=self.control)
        call = mock.Mock(side_effect=[response(), api_error(429, "insufficient_quota")])
        with mock.patch("openai.OpenAI", return_value=fake_client(call)), \
             mock.patch("app.src.JBGGlobalAnalyzerAI.split_outline",
                        return_value=[[e] for e in self.elements[:3]]):
            result = analyzer.analyze(self.structure)
        self.assertEqual(call.call_count, 2)
        self.assertEqual(result.coverage, dict(
            planned=3, completed=1, failed=1, skipped=1, pending=0, attempts=2))
        self.assertEqual(self.control.stopped_by.code, "openai_quota")
