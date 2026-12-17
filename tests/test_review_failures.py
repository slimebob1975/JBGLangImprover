"""Runtime failure contracts; real orchestration with mocked model clients."""
import io
import json
import logging
import os
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

import openai
from docx import Document
from fastapi.testclient import TestClient

from app.src.JBGGlobalAnalyzerAI import JBGGlobalAnalyzerAI
from app.src.JBGLangImprovSuggestorAI import JBGLangImprovSuggestorAI
from app.src.JBGLanguageImprover import JBGLanguageImprover
from app.src.JBGReviewFailures import (
    FAILURES, ReviewFailed, ReviewFailure, classify_openai_failure,
)
from app.src.JBGUsageTracker import UsageTracker
from tests.runtime_isolation import isolated_app, safe_test_defaults
from tests.test_openai_preflight import api_error, mock_metadata_client, REQUEST, SECRET

PROMPT = "PRIVATE-CUSTOM-PROMPT"
DOCUMENT = "Privat testmening som inte ska visas vid API-fel."
MODEL = "test-model"


def fake_client(create):
    return SimpleNamespace(chat=SimpleNamespace(completions=SimpleNamespace(create=create)))


def response(content="[]", finish_reason="stop", refusal=None):
    return SimpleNamespace(choices=[SimpleNamespace(
        message=SimpleNamespace(content=content, refusal=refusal), finish_reason=finish_reason,
    )], usage=None)


class FailureClassificationTests(unittest.TestCase):
    def test_only_fixed_codes_for_sdk_status_and_unexpected_failures(self):
        for exc, code in (
            (api_error(401), "openai_key_rejected"),
            (api_error(403), "openai_model_unavailable"),
            (api_error(404), "openai_model_unavailable"),
            (api_error(429, "insufficient_quota"), "openai_quota"),
            (api_error(429, SECRET), "openai_rate_limit"),
            (api_error(400), "openai_request_rejected"),
            (api_error(422), "openai_request_rejected"),
            (api_error(408), "openai_connection"),
            (api_error(503), "openai_unavailable"),
            (openai.APIConnectionError(request=REQUEST), "openai_connection"),
            (openai.APITimeoutError(request=REQUEST), "openai_connection"),
            (TimeoutError(SECRET), "openai_connection"),
            (RuntimeError(SECRET), "openai_request_failed"),
        ):
            with self.subTest(code=code):
                self.assertEqual(classify_openai_failure(exc), code)
                failure = ReviewFailure(code, "local", "request", 2)
                self.assertEqual(failure.to_dict(), dict(code=code, message=FAILURES[code][1],
                                                       phase="local", stage="request", part=2))
                self.assertNotIn(SECRET, str(ReviewFailed(failure)))
        with self.assertRaises(ValueError):
            ReviewFailure(SECRET, "local", "request")
        with self.assertRaises(ValueError):
            ReviewFailure("review_failed", SECRET, "pipeline")


class ModelFailureTests(unittest.TestCase):
    def setUp(self):
        self.enterContext(safe_test_defaults())
        self.temp = self.enterContext(tempfile.TemporaryDirectory())
        self.root = Path(self.temp)
        self.logger = logging.getLogger("test.runtime.model")
        self.logs = self.enterContext(self.assertLogs(self.logger, level="INFO"))
        self.structure = {"type": "docx", "elements": [
            {"type": "paragraph", "element_id": "paragraph_1", "text": DOCUMENT},
            {"type": "paragraph", "element_id": "paragraph_2", "text": "Mening som granskas."},
        ]}
        path = self.root / "structure.json"
        path.write_text(json.dumps(self.structure), encoding="utf-8")
        self.tracker = UsageTracker()
        self.progress = []
        self.ai = JBGLangImprovSuggestorAI(
            SECRET, MODEL, PROMPT, 1, self.logger,
            progress_callback=self.progress.append, usage_tracker=self.tracker,
        )
        self.ai.load_structure(str(path))

    def assert_no_payload(self, *values):
        sample = json.dumps(values, ensure_ascii=False, default=str)
        for marker in (SECRET, PROMPT, DOCUMENT):
            self.assertNotIn(marker, sample)
        for marker in (SECRET, PROMPT, DOCUMENT):
            self.assertNotIn(marker, "\n".join(self.logs.output))

    def test_missing_credentials_never_fall_back_to_environment_key(self):
        self.ai.api_key = " "
        with mock.patch("openai.OpenAI") as factory:
            with self.assertRaises(ReviewFailed) as ctx:
                self.ai.suggest_changes_token_aware_batching()
            self.assertEqual(ctx.exception.failure.code, "openai_key_missing")
            analyzer = JBGGlobalAnalyzerAI("", MODEL, 1, self.logger)
            self.assertEqual(analyzer.analyze(self.structure).failures[0].code, "openai_key_missing")
            self.ai.api_key, self.ai.model = SECRET, ""
            with self.assertRaises(ReviewFailed) as ctx:
                self.ai.suggest_changes()
            self.assertEqual(ctx.exception.failure.code, "openai_model_missing")
            factory.assert_not_called()

    def test_client_construction_failure_is_classified_and_not_retried(self):
        with mock.patch("openai.OpenAI", side_effect=api_error(401)) as factory:
            with self.assertRaises(ReviewFailed) as ctx:
                self.ai.suggest_changes_token_aware_batching()
            self.assertEqual(ctx.exception.failure.stage, "client")
            self.assertEqual(ctx.exception.failure.code, "openai_key_rejected")
            factory.assert_called_once()
        self.assert_no_payload(self.ai.review_failures, ctx.exception, self.progress)

    def test_single_call_and_batched_failure_have_same_safe_contract(self):
        for call in (self.ai.suggest_changes, self.ai.suggest_changes_token_aware_batching):
            with self.subTest(call=call.__name__), mock.patch(
                "openai.OpenAI", return_value=fake_client(mock.Mock(side_effect=api_error(429, "insufficient_quota")))
            ):
                if call == self.ai.suggest_changes:
                    with self.assertRaises(ReviewFailed):
                        call()
                else:
                    call()
                failure, = self.ai.review_failures
                self.assertEqual((failure.code, failure.stage, failure.part),
                                 ("openai_quota", "request", 1))
                self.assertFalse(self.ai.validated_suggestions)
                self.assert_no_payload(self.progress, failure.to_dict())
        self.assertEqual(self.tracker.totals("local").failed_calls, 2)

    def test_empty_truncated_refused_and_malformed_responses_are_not_valid_empty_lists(self):
        for reply in (
            response(None), response(""), response("[]", "length"),
            response("[]", "content_filter"), response("[]", refusal=SECRET),
            response(SECRET), response("{}"), SimpleNamespace(choices=[]),
        ):
            with self.subTest(reply=type(reply).__name__), mock.patch(
                "openai.OpenAI", return_value=fake_client(lambda **kwargs: reply)
            ):
                self.ai.suggest_changes_token_aware_batching()
                self.assertEqual([f.code for f in self.ai.review_failures], ["model_response_invalid"])
        with mock.patch("openai.OpenAI", return_value=fake_client(lambda **kwargs: response())):
            self.ai.suggest_changes_token_aware_batching()
            self.assertEqual(self.ai.review_failures, [])
            self.assertEqual(self.ai.json_suggestions, [])
        self.assert_no_payload(self.progress)

    def test_successful_independent_proposals_survive_chunk_failure(self):
        # Both requests must be admitted before the permanent failure. The
        # second in-flight response still contributes its accepted proposal.
        from threading import Barrier
        admitted = Barrier(2, timeout=5)

        def create(**kwargs):
            admitted.wait()
            if '"paragraph_1"' in kwargs["messages"][1]["content"]:
                raise api_error(403)
            self.assertTrue(self.ai.review_control._stop.wait(5))
            return response(json.dumps([{"type": "paragraph", "element_id": "paragraph_2",
                                        "old": "Mening", "new": "En mening"}]))
        with mock.patch("openai.OpenAI", return_value=fake_client(create)), \
             mock.patch.object(self.ai, "_chunk_elements", return_value=[[e] for e in self.structure["elements"]]):
            self.ai.suggest_changes_token_aware_batching()
        self.assertEqual([f.code for f in self.ai.review_failures], ["openai_model_unavailable"])
        self.assertEqual([s.element_id for s in self.ai.validated_suggestions], ["paragraph_2"])
        self.assert_no_payload(self.progress)

    def test_global_report_never_serializes_upstream_error_payload(self):
        analyzer = JBGGlobalAnalyzerAI(SECRET, MODEL, 1, self.logger, policy=PROMPT)
        for create, code in (
            (mock.Mock(side_effect=api_error(503)), "openai_unavailable"),
            (lambda **kwargs: response(""), "model_response_invalid"),
            (lambda **kwargs: response("{}"), "model_response_invalid"),
            (lambda **kwargs: response(SECRET), "model_response_invalid"),
        ):
            with self.subTest(code=code), mock.patch("openai.OpenAI", return_value=fake_client(create)):
                result = analyzer.analyze(self.structure)
                self.assertEqual(result.failures[0].code, code)
                self.assertEqual(result.summary()["errors"], [FAILURES[code][1]])
                self.assertEqual(result.summary()["failures"][0]["phase"], "global")
                path = Path(self.temp) / "global.json"
                result.save(str(path))
                self.assert_no_payload(path.read_text(encoding="utf-8"))


class RuntimeHttpFailureTests(unittest.TestCase):
    def setUp(self):
        self.main = self.enterContext(isolated_app())
        self.client = self.enterContext(TestClient(self.main.app))
        self.metadata_factory = self.enterContext(mock.patch("openai.AsyncOpenAI"))
        self.metadata = mock_metadata_client(self.metadata_factory)
        document = Document()
        document.add_paragraph(DOCUMENT)
        buffer = io.BytesIO()
        document.save(buffer)
        self.docx = buffer.getvalue()

    def upload(self, create, *, debug="0", global_review=False):
        with mock.patch("openai.OpenAI", return_value=fake_client(create)), \
             mock.patch.dict(os.environ, {"JBG_KEEP_DEBUG_DATA": debug}):
            upload = self.client.post("/upload/", data={
                "api_key": SECRET, "model": MODEL, "editable_prompt": PROMPT,
                "global_review": str(global_review).lower(),
            }, files={"file": ("sample.docx", self.docx)})
        self.assertEqual(upload.status_code, 200, upload.text)
        job_id = upload.json()["job_id"]
        return job_id

    def summary(self, job_id):
        return json.loads((Path(self.main.UPLOAD_DIR) / f"{job_id}_sample_run_summary.json")
                          .read_text(encoding="utf-8"))

    def assert_safe(self, job_id, *values):
        log = (Path(self.main.LOG_DIR) / f"{job_id}.log").read_text(encoding="utf-8")
        payload = json.dumps(values, ensure_ascii=False, default=str)
        for marker in (SECRET, PROMPT, DOCUMENT):
            self.assertNotIn(marker, payload)
            self.assertNotIn(marker, log)

    def test_post_preflight_failures_are_terminal_safe_and_do_not_create_result(self):
        for error, code in (
            (api_error(401), "openai_key_rejected"),
            (api_error(403), "openai_model_unavailable"),
            (api_error(429, "insufficient_quota"), "openai_quota"),
            (api_error(429), "openai_rate_limit"),
            (openai.APIConnectionError(request=REQUEST), "openai_connection"),
            (api_error(503), "openai_unavailable"),
            (api_error(400), "openai_request_rejected"),
            (RuntimeError(SECRET), "openai_request_failed"),
        ):
            with self.subTest(code=code):
                job_id = self.upload(mock.Mock(side_effect=error), debug="1")
                status = self.client.get(f"/status/{job_id}")
                self.assertEqual(status.status_code, 500)
                public = status.json()
                details = public.pop("review_details")
                self.assertEqual(public, dict(done=True, outcome="failed", status=FAILURES[code][1],
                                              error=FAILURES[code][1], error_code=code))
                self.assertEqual(details["local"]["state"], "failed")
                self.assertEqual(details["local"]["coverage"]["completed"], 0)
                self.assertIn(code, [row["code"] for row in details["reasons"]])
                self.assertEqual(self.client.get(f"/download/{job_id}").status_code, 500)
                self.assertFalse((Path(self.main.RESULTS_DIR) / f"{job_id}.result.docx").exists())
                summary = self.summary(job_id)
                self.assertFalse(summary["succeeded"])
                self.assertEqual(summary["error_code"], code)
                self.assertEqual(summary["review_details"], details)
                self.assertEqual(summary["local_failures"][0]["code"], code)
                self.assert_safe(job_id, status.json(), summary)

    def test_valid_empty_local_review_is_success_and_failures_are_cleaned_by_default(self):
        failed_job = self.upload(lambda **kwargs: response(SECRET))
        self.assertEqual(self.client.get(f"/status/{failed_job}").json()["error_code"], "model_response_invalid")
        self.assertEqual(list(Path(self.main.UPLOAD_DIR).iterdir()), [])
        job_id = self.upload(lambda **kwargs: response())
        status = self.client.get(f"/status/{job_id}")
        self.assertEqual(status.status_code, 200)
        details = status.json()["review_details"]
        self.assertEqual(details["local"]["state"], "complete")
        self.assertEqual(details["local"]["coverage"]["completed"], 1)
        self.assertEqual(details["global"]["state"], "not_requested")
        self.assertEqual(details["reasons"], [])
        result = self.client.get(f"/download/{job_id}")
        self.assertEqual(result.status_code, 200)
        self.assertTrue(result.content.startswith(b"PK"))
        self.assertEqual(result.headers["X-JBG-Review-Outcome"], "complete")

    def test_global_failure_does_not_remove_successful_local_result(self):
        def create(**kwargs):
            if "dokumentnivå" in kwargs["messages"][0]["content"]:
                raise api_error(503)
            return response()
        job_id = self.upload(create, debug="1", global_review=True)
        status = self.client.get(f"/status/{job_id}")
        self.assertEqual(status.status_code, 200)
        summary = self.summary(job_id)
        self.assertTrue(summary["succeeded"])
        self.assertEqual(summary["local_failures"], [])
        self.assertEqual(status.json()["outcome"], "partial")
        self.assertEqual(summary["review_outcome"], "partial")
        self.assertEqual(summary["global_findings"]["failures"][0]["code"], "openai_unavailable")
        details = status.json()["review_details"]
        self.assertEqual(details, summary["review_details"])
        self.assertEqual(details["local"]["state"], "complete")
        self.assertEqual(details["global"]["state"], "failed")
        self.assertEqual(details["reasons"][0]["code"], "openai_unavailable")
        self.assert_safe(job_id, status.json(), summary)
        download = self.client.get(f"/download/{job_id}")
        self.assertTrue(download.content.startswith(b"PK"))
        self.assertEqual(download.headers["X-JBG-Review-Outcome"], "partial")

    def test_partial_local_results_are_not_published_as_complete(self):
        from app.src import JBGLangImprovSuggestorAI as suggestor_module
        from zipfile import ZipFile

        document = Document()
        document.add_paragraph("Mening som granskas.")
        document.add_paragraph(DOCUMENT)
        buffer = io.BytesIO()
        document.save(buffer)
        self.docx = buffer.getvalue()

        def create(**kwargs):
            if '"paragraph_2"' in kwargs["messages"][1]["content"]:
                raise api_error(401)
            return response(json.dumps([{"type": "paragraph", "element_id": "paragraph_1",
                                        "old": "Mening", "new": "En mening"}]))

        def chunks(suggestor, elements, **kwargs):
            return [[element] for element in elements]

        with mock.patch.object(suggestor_module.JBGLangImprovSuggestorAI, "_chunk_elements", chunks), \
             mock.patch.dict(os.environ, {"JBG_MAX_PARALLEL_MODEL_CALLS": "1"}):
            job_id = self.upload(create, debug="1")
        status = self.client.get(f"/status/{job_id}")
        self.assertEqual(status.status_code, 200)
        self.assertEqual(status.json()["outcome"], "partial")
        summary = self.summary(job_id)
        self.assertTrue(summary["succeeded"])
        self.assertEqual(summary["review_outcome"], "partial")
        self.assertEqual(summary["local_suggestions"]["accepted"], 1)
        self.assertEqual(summary["local_suggestions"]["applied"], 1)
        self.assertEqual(summary["local_review"]["completed"], 1)
        self.assertFalse((Path(self.main.RESULTS_DIR) / f"{job_id}.result.docx").exists())
        # State loss/restart must not turn a partial result into complete.
        details = status.json()["review_details"]
        self.assertEqual(details, summary["review_details"])
        self.assertEqual(details["local"]["state"], "partial")
        self.assertEqual(details["stopped_by"]["code"], "openai_key_rejected")
        self.assertEqual(details["local"]["coverage"]["completed"], 1)
        companion = Path(self.main.RESULTS_DIR) / f"{job_id}.review.json"
        self.assertEqual(json.loads(companion.read_text(encoding="utf-8")), details)
        self.assert_safe(job_id, details)
        self.main.jobs_lang.pop(job_id)
        self.assertEqual(self.client.get(f"/status/{job_id}").json(), status.json())
        download = self.client.get(f"/download/{job_id}")
        self.assertEqual(download.headers["X-JBG-Review-Outcome"], "partial")
        with ZipFile(io.BytesIO(download.content)) as archive:
            xml = archive.read("word/document.xml").decode()
        self.assertIn("DELVIS GRANSKAT", xml)
        self.assertIn("1 av 2 delar granskade", xml)
        self.assertIn(FAILURES["openai_key_rejected"][1], xml)
        self.assertIn("Redan påbörjade anrop fick avslutas", xml)
        self.assertNotIn(SECRET, xml)
        self.assertNotIn(PROMPT, xml)
        self.assertTrue(companion.exists())
        self.assertTrue((Path(self.main.RESULTS_DIR) / f"{job_id}.partial.result.docx").exists())
        self.assertEqual(self.client.get(f"/status/{job_id}").json(), status.json())
        repeated = self.client.get(f"/download/{job_id}")
        self.assertEqual(repeated.status_code, 200)
        self.assertEqual(repeated.headers["X-JBG-Review-Outcome"], "partial")
        self.assertEqual(repeated.content, download.content)

    def test_missing_or_corrupt_result_details_do_not_change_authoritative_outcome(self):
        def create(**kwargs):
            if "dokumentnivå" in kwargs["messages"][0]["content"]:
                raise api_error(400)
            return response()

        job_id = self.upload(create, global_review=True)
        self.main.jobs_lang.pop(job_id)
        companion = Path(self.main.RESULTS_DIR) / f"{job_id}.review.json"
        for data in (b"not-json", b"x" * 32769, b'{"outcome":"complete"}'):
            companion.write_bytes(data)
            status = self.client.get(f"/status/{job_id}")
            self.assertEqual(status.json()["outcome"], "partial")
            self.assertIsNone(status.json()["review_details"])
        companion.unlink()
        self.assertIsNone(self.client.get(f"/status/{job_id}").json()["review_details"])
        self.assertEqual(self.client.get(f"/download/{job_id}").headers["X-JBG-Review-Outcome"], "partial")

    def test_no_reviewable_text_is_not_a_failed_or_attempted_review(self):
        buffer = io.BytesIO()
        Document().save(buffer)
        self.docx = buffer.getvalue()
        create = mock.Mock(side_effect=AssertionError("Empty document must not invoke inference"))
        job_id = self.upload(create, global_review=True)
        create.assert_not_called()
        status = self.client.get(f"/status/{job_id}").json()
        self.assertEqual(status["outcome"], "complete")
        self.assertEqual(status["review_details"]["local"]["state"], "no_text")
        self.assertEqual(status["review_details"]["global"]["state"], "no_text")

    def test_document_rename_failure_removes_published_details(self):
        original_replace = self.main.os.replace

        def replace(src, dst):
            if str(dst).endswith(".result.docx"):
                raise OSError(SECRET)
            return original_replace(src, dst)

        with mock.patch.object(self.main.os, "replace", side_effect=replace):
            job_id = self.upload(lambda **kwargs: response(), debug="1")
        status = self.client.get(f"/status/{job_id}")
        self.assertEqual(status.status_code, 500)
        self.assertEqual(status.json()["error_code"], "result_write_failed")
        self.assertEqual(status.json()["review_details"]["local"]["state"], "complete")
        self.assertEqual(status.json()["review_details"], self.summary(job_id)["review_details"])
        self.assertEqual(list(Path(self.main.RESULTS_DIR).iterdir()), [])
        self.assert_safe(job_id, status.json())

    def test_details_write_failure_does_not_remove_a_valid_result(self):
        original_replace = self.main.os.replace

        def replace(src, dst):
            if str(dst).endswith(".review.json"):
                raise OSError(SECRET)
            return original_replace(src, dst)

        with mock.patch.object(self.main.os, "replace", side_effect=replace):
            job_id = self.upload(lambda **kwargs: response())
        status = self.client.get(f"/status/{job_id}")
        self.assertEqual(status.json()["outcome"], "complete")
        self.assertEqual(status.json()["review_details"]["local"]["state"], "complete")
        self.assert_safe(job_id, status.json())
        self.assertEqual(len(list(Path(self.main.RESULTS_DIR).iterdir())), 1)
        self.main.jobs_lang.pop(job_id)
        self.assertIsNone(self.client.get(f"/status/{job_id}").json()["review_details"])
        self.assertEqual(self.client.get(f"/download/{job_id}").status_code, 200)

    def test_partial_notice_write_failure_blocks_publication(self):
        from app.src.JBGAboutSectionRenderer import AboutSectionRenderer

        def create(**kwargs):
            if "dokumentnivå" in kwargs["messages"][0]["content"]:
                raise api_error(400)
            return response()

        with mock.patch.object(AboutSectionRenderer, "apply", side_effect=OSError(SECRET)):
            job_id = self.upload(create, debug="1", global_review=True)
        status = self.client.get(f"/status/{job_id}")
        self.assertEqual(status.status_code, 500)
        self.assertEqual(status.json()["error_code"], "partial_notice_failed")
        self.assertEqual(self.summary(job_id)["review_outcome"], "failed")
        self.assertEqual(self.client.get(f"/download/{job_id}").status_code, 500)
        self.assertEqual(list(Path(self.main.RESULTS_DIR).iterdir()), [])

    def test_successful_global_does_not_replace_entirely_failed_local_review(self):
        def create(**kwargs):
            if "dokumentnivå" in kwargs["messages"][0]["content"]:
                return response()
            raise api_error(400)

        job_id = self.upload(create, debug="1", global_review=True)
        self.assertEqual(self.client.get(f"/status/{job_id}").status_code, 500)
        summary = self.summary(job_id)
        self.assertEqual(summary["review_outcome"], "failed")
        self.assertEqual(summary["local_review"]["completed"], 0)
        self.assertEqual(summary["global_findings"]["coverage"]["completed"], 1)
        self.assertEqual(list(Path(self.main.RESULTS_DIR).iterdir()), [])

    def test_result_save_failure_removes_partial_output_by_default(self):
        from app.src.JBGDocxPackage import DocxPackage

        def fail_save(package, path):
            Path(path).write_bytes(b"partial output")
            raise OSError(SECRET)

        with mock.patch.object(DocxPackage, "save", fail_save):
            job_id = self.upload(lambda **kwargs: response())
        status = self.client.get(f"/status/{job_id}")
        self.assertEqual(status.json()["error_code"], "result_write_failed")
        self.assert_safe(job_id, status.json())
        self.assertEqual(list(Path(self.main.UPLOAD_DIR).iterdir()), [])
        self.assertEqual(list(Path(self.main.RESULTS_DIR).iterdir()), [])

    def test_result_move_failure_is_safe_in_status_and_run_summary(self):
        with mock.patch.object(self.main.shutil, "move", side_effect=OSError(SECRET)):
            job_id = self.upload(lambda **kwargs: response(), debug="1")
        status = self.client.get(f"/status/{job_id}")
        self.assertEqual(status.status_code, 500)
        self.assertEqual(status.json()["error_code"], "result_write_failed")
        summary = self.summary(job_id)
        self.assertFalse(summary["succeeded"])
        self.assertEqual(summary["error_code"], "result_write_failed")
        self.assert_safe(job_id, status.json(), summary)
        self.assertEqual(self.client.get(f"/download/{job_id}").status_code, 500)

    def test_legacy_or_failed_job_never_echoes_arbitrary_error_or_serves_stale_file(self):
        job_id = "7ea016a3-4f16-4769-92b4-9cb975d55c9c"  # legacy job *data*, canonical upload ID
        self.main.jobs_lang[job_id] = {"done": True, "error": SECRET, "status": SECRET}
        (Path(self.main.RESULTS_DIR) / f"{job_id}.result.docx").write_bytes(self.docx)
        for endpoint in ("status", "download"):
            resp = self.client.get(f"/{endpoint}/{job_id}")
            self.assertEqual(resp.status_code, 500)
            self.assertEqual(resp.json()["error_code"], "review_failed")
            self.assertNotIn(SECRET, resp.text)

    def test_upload_write_failure_is_safe_no_job_response(self):
        with mock.patch.object(self.main.shutil, "copyfileobj", side_effect=OSError(SECRET)):
            response = self.client.post("/upload/", data={"api_key": SECRET, "model": MODEL},
                                        files={"file": ("test.docx", self.docx)})
        self.assertEqual(response.status_code, 503)
        self.assertEqual(response.json()["detail"]["code"], "upload_unavailable")
        self.assertNotIn(SECRET, response.text)
        self.assertEqual(self.main.jobs_lang, {})
        self.assertEqual(list(Path(self.main.UPLOAD_DIR).iterdir()), [])
