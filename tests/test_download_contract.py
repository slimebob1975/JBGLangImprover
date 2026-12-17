"""Download integrity, fixed errors and unchanged one-shot retention in 13A."""
import io
from pathlib import Path
import unittest
from unittest import mock
import uuid
from zipfile import ZipFile, ZIP_STORED

from docx import Document
from fastapi.testclient import TestClient
from tests.runtime_isolation import isolated_app


SECRET = "private result detail must not be echoed"


class DownloadContractTests(unittest.TestCase):
    def setUp(self):
        self.main = self.enterContext(isolated_app())
        self.client = TestClient(self.main.app)
        self.addCleanup(self.client.close)
        document = Document()
        document.add_paragraph("Syntetiskt dokument för nedladdningskontroll.")
        buffer = io.BytesIO()
        document.save(buffer)
        self.docx = buffer.getvalue()

    def publish(self, outcome="complete", *, payload=None, remember=True):
        job_id = str(uuid.uuid4())
        complete, partial, _ = map(Path, self.main.result_paths(job_id))
        path = partial if outcome == "partial" else complete
        path.write_bytes(self.docx if payload is None else payload)
        details, _ = map(Path, self.main.detail_paths(job_id))
        details.write_text("{}", encoding="utf-8")
        if remember:
            self.main.jobs_lang[job_id] = {"done": True, "outcome": outcome}
        return job_id, path, details

    def get(self, job_id, **kwargs):
        return self.client.get(f"/download/{job_id}", **kwargs)

    def assert_error(self, response, status, code):
        self.assertEqual(response.status_code, status)
        self.assertEqual(response.json()["error_code"], code)
        self.assertEqual(response.headers["cache-control"], "no-store")
        self.assertEqual(response.headers["accept-ranges"], "none")
        self.assertNotIn("X-JBG-Result-Size", response.headers)
        self.assertNotIn("X-JBG-Review-Outcome", response.headers)
        self.assertNotIn(SECRET, response.text)

    def test_exact_full_responses_and_existing_deletion_policy(self):
        for outcome in ("complete", "partial"):
            for remember in (True, False):
                with self.subTest(outcome=outcome, remember=remember):
                    job, path, details = self.publish(outcome, remember=remember)
                    response = self.get(job)
                    self.assertEqual(response.status_code, 200)
                    self.assertEqual(response.content, self.docx)
                    self.assertEqual(response.headers["content-type"], self.main.DOCX_MEDIA_TYPE)
                    self.assertEqual(response.headers["X-JBG-Review-Outcome"], outcome)
                    self.assertEqual(int(response.headers["X-JBG-Result-Size"]), len(self.docx))
                    self.assertEqual(int(response.headers["content-length"]), len(self.docx))
                    self.assertEqual(response.headers["cache-control"], "no-store")
                    self.assertEqual(response.headers["accept-ranges"], "none")
                    self.assertNotIn("content-range", response.headers)
                    suffix = ".partial.docx" if outcome == "partial" else ".docx"
                    self.assertIn(job + suffix, response.headers["content-disposition"])
                    self.assertFalse(path.exists())
                    self.assertFalse(details.exists())
                    self.assert_error(self.get(job), 404, "download_result_unavailable")

    def test_range_rejected_before_path_or_file_access(self):
        for outcome in ("complete", "partial"):
            job, path, details = self.publish(outcome)
            for headers in ({"Range": "bytes=0-31"}, {"Range": "bytes=0-1,4-7"},
                            {"Range": "nonsense"}, {"Range": "bytes=0-", "If-Range": '"wrong"'},
                            {"Range": ""}, {"Range": "bytes=999999999-"}):
                with self.subTest(outcome=outcome, headers=headers), \
                     mock.patch.object(self.main, "result_paths", side_effect=AssertionError("Path accessed")):
                    self.assert_error(self.get(job, headers=headers), 400, "download_range_not_supported")
                self.assertEqual(path.read_bytes(), self.docx)
                self.assertTrue(details.exists())
            self.assertEqual(self.get(job).content, self.docx)
            self.assertFalse(path.exists())

    def test_missing_pending_and_conflicting_results_never_serve_a_file(self):
        self.assert_error(self.get(str(uuid.uuid4())), 404, "download_result_unavailable")
        job, path, details = self.publish()
        self.main.jobs_lang[job]["done"] = False
        self.assert_error(self.get(job), 202, "download_pending")
        self.assertTrue(path.exists())
        self.main.jobs_lang[job].update(done=True, outcome="partial")
        self.assert_error(self.get(job), 404, "download_result_unavailable")
        self.assertTrue(path.exists())
        partial = Path(self.main.result_paths(job)[1])
        partial.write_bytes(self.docx)
        self.main.jobs_lang.pop(job)
        self.assert_error(self.get(job), 404, "download_result_unavailable")
        self.assertTrue(path.exists() and partial.exists() and details.exists())

    def test_known_failure_wins_over_stale_result_even_without_error_string(self):
        job, path, details = self.publish()
        self.main.jobs_lang[job]["outcome"] = "failed"
        self.assert_error(self.get(job), 500, "review_failed")
        self.assertTrue(path.exists() and details.exists())
        self.main.jobs_lang[job]["error"] = SECRET
        self.assert_error(self.get(job), 500, "review_failed")

    def test_malformed_job_ids_never_reach_filesystem_even_on_windows(self):
        for value in ("old-job", "..%5Cprivate", str(uuid.uuid1()),
                      str(uuid.uuid4()).upper(), "0" * 32):
            with self.subTest(value=value), \
                 mock.patch.object(self.main, "result_paths", side_effect=AssertionError("Path accessed")):
                self.assert_error(self.get(value), 404, "download_result_unavailable")
                self.assertEqual(self.client.get(f"/status/{value}").status_code, 202)

    def test_non_word_or_truncated_packages_not_served_or_deleted(self):
        buffer = io.BytesIO()
        with ZipFile(buffer, "w") as archive:
            archive.writestr("file.txt", "not Word")
        for data in (b"", b"<!doctype html>", self.docx[:-60], buffer.getvalue()):
            with self.subTest(length=len(data)):
                job, path, details = self.publish(payload=data)
                self.assert_error(self.get(job), 500, "download_result_invalid")
                self.assertTrue(path.exists() and details.exists())

    def test_crc_failure_in_non_document_member_is_also_rejected(self):
        buffer = io.BytesIO()
        marker = b"unique synthetic CRC payload"
        with ZipFile(buffer, "w", compression=ZIP_STORED) as archive:
            archive.writestr("[Content_Types].xml", b"types")
            archive.writestr("_rels/.rels", b"relationships")
            archive.writestr("word/document.xml", b"document")
            archive.writestr("word/media/sample.bin", marker)
        corrupt = buffer.getvalue().replace(marker, b"!" + marker[1:])
        job, path, details = self.publish(payload=corrupt)
        self.assert_error(self.get(job), 500, "download_result_invalid")
        self.assertTrue(path.exists() and details.exists())

    def test_validation_io_failure_has_safe_response_and_no_deletion(self):
        job, path, details = self.publish()
        for exc, status, code in ((FileNotFoundError(SECRET), 404, "download_result_unavailable"),
                                  (OSError(SECRET), 500, "download_result_invalid")):
            with self.subTest(code=code), mock.patch.object(self.main, "validated_download_stat", side_effect=exc):
                self.assert_error(self.get(job), status, code)
                self.assertTrue(path.exists() and details.exists())


if __name__ == "__main__":
    unittest.main()
