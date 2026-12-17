"""Upload and metadata-only preflight regressions. No real API calls."""

import asyncio
import io
import logging
import unittest
from pathlib import Path
from unittest import mock
from zipfile import ZipFile

import httpx
import openai
from docx import Document
from fastapi.testclient import TestClient

from app.src import JBGOpenAIPreflight as preflight
from tests.runtime_isolation import isolated_app, safe_test_defaults

SECRET = "dummy-secret-never-return"
DOCUMENT_TEXT = "Privat testmening som aldrig ska skickas i förkontrollen."
REQUEST = httpx.Request("GET", "https://api.openai.com/v1/models/test-model")


def api_error(status, code=None):
    return openai.APIStatusError(
        f"upstream data {SECRET}", response=httpx.Response(status, request=REQUEST),
        body={"code": code, "message": SECRET},
    )


def mock_metadata_client(factory):
    client = factory.return_value.__aenter__.return_value
    client.models.retrieve = mock.AsyncMock()
    return client


class PreflightTests(unittest.IsolatedAsyncioTestCase):
    async def test_only_one_metadata_call_and_bounded_client_lifetime(self):
        with safe_test_defaults(), mock.patch("openai.AsyncOpenAI") as factory:
            client = mock_metadata_client(factory)
            self.assertIsNone(await preflight.check_openai_model(SECRET, "ft:test-model:org"))
            factory.assert_called_once_with(api_key=SECRET, timeout=10, max_retries=0)
            client.models.retrieve.assert_awaited_once_with("ft:test-model:org")
            factory.return_value.__aexit__.assert_awaited_once()
            self.assertEqual(client.mock_calls, [mock.call.models.retrieve("ft:test-model:org")])

    async def test_invalid_key_or_model_never_calls_sdk(self):
        with safe_test_defaults(), mock.patch("openai.AsyncOpenAI") as factory:
            for key, model, expected in (
                ("", "test-model", "openai_key_missing"),
                ("   ", "test-model", "openai_key_missing"),
                (SECRET, "", "openai_model_missing"),
                (SECRET, "model/../../something", "upload_settings_invalid"),
            ):
                with self.subTest(expected=expected):
                    self.assertEqual(await preflight.check_openai_model(key, model), expected)
            factory.assert_not_called()

    async def test_fixed_error_classification_and_no_retries(self):
        for error, expected in (
            (api_error(401), "openai_key_rejected"),
            (api_error(403), "openai_model_unavailable"),
            (api_error(404), "openai_model_unavailable"),
            (api_error(429, "insufficient_quota"), "openai_quota"),
            (api_error(429), "openai_rate_limit"),
            (api_error(408), "openai_connection"),
            (api_error(500), "openai_unavailable"),
            (api_error(503), "openai_unavailable"),
            (api_error(400), "openai_check_failed"),
            (openai.APIConnectionError(request=REQUEST), "openai_connection"),
            (openai.APITimeoutError(request=REQUEST), "openai_connection"),
            (RuntimeError(SECRET), "openai_check_failed"),
        ):
            with self.subTest(expected=expected), safe_test_defaults(), mock.patch("openai.AsyncOpenAI") as factory:
                client = mock_metadata_client(factory)
                client.models.retrieve.side_effect = error
                self.assertEqual(await preflight.check_openai_model(SECRET, "test-model"), expected)
                client.models.retrieve.assert_awaited_once_with("test-model")
                factory.return_value.__aexit__.assert_awaited_once()

    async def test_deadline_cancels_stalled_request_and_closes_client(self):
        with safe_test_defaults(), mock.patch("openai.AsyncOpenAI") as factory, \
             mock.patch.object(preflight, "PREFLIGHT_TIMEOUT_SECONDS", 0.01):
            client = mock_metadata_client(factory)
            cancelled = asyncio.Event()

            async def stall(model):
                try:
                    await asyncio.sleep(3600)
                finally:
                    cancelled.set()

            client.models.retrieve.side_effect = stall
            result = await preflight.check_openai_model(SECRET, "test-model")
            self.assertEqual(result, "openai_connection")
            self.assertTrue(cancelled.is_set())
            factory.return_value.__aexit__.assert_awaited_once()


class UploadPreflightTests(unittest.TestCase):
    def setUp(self):
        self.main = self.enterContext(isolated_app())
        self.client = self.enterContext(TestClient(self.main.app))
        self.factory = self.enterContext(mock.patch("openai.AsyncOpenAI"))
        self.metadata = mock_metadata_client(self.factory)
        self.improver = self.enterContext(mock.patch.object(self.main, "JBGLanguageImprover"))
        self.logger = self.enterContext(mock.patch.object(self.main, "setup_run_logger"))
        self.cleanup = self.enterContext(mock.patch.object(self.main, "run_cleanup"))
        # Old unrelated runtime data must not be deleted even on rejection.
        self.sentinel = Path(self.main.UPLOAD_DIR) / "old.docx"
        self.sentinel.write_bytes(b"untouched")
        self.main.jobs_lang["old-job"] = {"done": True, "created_at": 1}
        self.job_state = dict(self.main.jobs_lang)
        document = Document()
        document.add_paragraph(DOCUMENT_TEXT)
        buffer = io.BytesIO()
        document.save(buffer)
        self.docx = buffer.getvalue()

    def post(self, *, name="Granskning.docx", content=None, **data):
        fields = {"api_key": SECRET, "model": "test-model", "editable_prompt": "Testinstruktion"}
        fields.update(data)
        fields = {k: v for k, v in fields.items() if v is not None}
        return self.client.post("/upload/", data=fields, files={
            "file": (name, self.docx if content is None else content),
        })

    def assert_no_job_or_file(self):
        self.assertEqual(self.main.jobs_lang, self.job_state)
        self.assertEqual(list(Path(self.main.UPLOAD_DIR).iterdir()), [self.sentinel])
        self.assertEqual(self.sentinel.read_bytes(), b"untouched")
        self.assertEqual(list(Path(self.main.RESULTS_DIR).iterdir()), [])
        self.assertEqual(list(Path(self.main.LOG_DIR).iterdir()), [])
        self.improver.assert_not_called()
        self.logger.assert_not_called()
        self.cleanup.assert_not_called()

    def assert_rejection(self, response, code):
        status, message = preflight.FAILURES[code]
        self.assertEqual(response.status_code, status)
        self.assertEqual(response.json(), {"detail": {"code": code, "message": message}})
        self.assertNotIn(SECRET, response.text)
        self.assertNotIn(DOCUMENT_TEXT, response.text)
        self.assert_no_job_or_file()

    def test_request_validation_before_metadata_call(self):
        buffer = io.BytesIO()
        with ZipFile(buffer, "w") as archive:
            archive.writestr("not-a-document.txt", "test")
        for kwargs, expected in (
            ({"api_key": None}, "openai_key_missing"),
            ({"api_key": "  "}, "openai_key_missing"),
            ({"model": None}, "openai_model_missing"),
            ({"model": "wrong/model"}, "upload_settings_invalid"),
            ({"name": "../test.docx"}, "upload_file_invalid"),
            ({"name": "test.pdf"}, "upload_file_invalid"),
            ({"content": b""}, "upload_file_invalid"),
            ({"content": b"not a zip"}, "upload_file_invalid"),
            ({"content": buffer.getvalue()}, "upload_file_invalid"),
            ({"docx_mode": SECRET}, "upload_settings_invalid"),
            ({"temperature": "nan"}, "upload_settings_invalid"),
            ({"temperature": "1.1"}, "upload_settings_invalid"),
            ({"edit_level": SECRET}, "upload_form_invalid"),
            ({"temperature": SECRET}, "upload_form_invalid"),
            ({"editable_prompt": "<!-- START_LOCKED -->" + SECRET}, "upload_prompt_invalid"),
        ):
            with self.subTest(expected=expected, field=list(kwargs)):
                self.assert_rejection(self.post(**kwargs), expected)
        self.factory.assert_not_called()

    def test_upstream_errors_are_safe_and_leave_no_runtime_state(self):
        for error, expected in (
            (api_error(401), "openai_key_rejected"),
            (api_error(403), "openai_model_unavailable"),
            (api_error(404), "openai_model_unavailable"),
            (api_error(429, "insufficient_quota"), "openai_quota"),
            (api_error(429), "openai_rate_limit"),
            (api_error(503), "openai_unavailable"),
            (openai.APIConnectionError(request=REQUEST), "openai_connection"),
            (RuntimeError(SECRET), "openai_check_failed"),
        ):
            with self.subTest(expected=expected):
                self.factory.reset_mock()
                self.metadata.models.retrieve.side_effect = error
                with self.assertLogs("jbg.preflight", level=logging.WARNING) as logs:
                    response = self.post()
                self.assert_rejection(response, expected)
                self.assertIn(expected, "\n".join(logs.output))
                self.assertNotIn(SECRET, "\n".join(logs.output))
                self.assertNotIn(DOCUMENT_TEXT, "\n".join(logs.output))
                self.metadata.models.retrieve.assert_awaited_once_with("test-model")

    def test_success_only_then_saves_original_and_starts_job(self):
        async def verify_before_job(model):
            self.assert_no_job_or_file()
            return mock.Mock(id=model)

        self.metadata.models.retrieve.side_effect = verify_before_job
        result = Path.cwd() / "mock-output.docx"
        result.write_bytes(self.docx)
        received = {}

        def make_improver(**kwargs):
            received.update(kwargs)
            self.assertEqual(Path(kwargs["input_path"]).read_bytes(), self.docx)
            return mock.Mock(run=mock.Mock(return_value=str(result)),
                             run_summary=mock.Mock(review_outcome="complete"))

        self.improver.side_effect = make_improver
        response = self.post(api_key=" " + SECRET + " ", model=" test-model ")
        self.assertEqual(response.status_code, 200, response.text)
        self.metadata.models.retrieve.assert_awaited_once_with("test-model")
        self.factory.assert_called_once_with(api_key=SECRET, timeout=10, max_retries=0)
        self.assertEqual(received["api_key"], SECRET)
        self.assertEqual(received["model"], "test-model")
        self.assertIn("Testinstruktion", received["prompt_policy"])
        job_id = response.json()["job_id"]
        self.assertTrue(self.main.jobs_lang[job_id]["done"])
        self.assertTrue((Path(self.main.RESULTS_DIR) / f"{job_id}.result.docx").exists())
        self.assertEqual(list(Path(self.main.UPLOAD_DIR).iterdir()), [self.sentinel])
