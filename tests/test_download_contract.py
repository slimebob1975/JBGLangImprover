"""Download integrity, fixed errors and fixed publication-time retention in 13B."""
import io
import os
import time
import logging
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

    def test_exact_full_responses_and_repeat_policy(self):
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
                    timestamps = [p.stat().st_mtime_ns for p in (path, details)]
                    repeated = self.get(job)
                    self.assertEqual(repeated.status_code, 200)
                    self.assertEqual(response.content, repeated.content)
                    self.assertEqual(response.headers["X-JBG-Review-Outcome"], repeated.headers["X-JBG-Review-Outcome"])
                    self.assertEqual(timestamps, [p.stat().st_mtime_ns for p in (path, details)])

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
            self.assertTrue(path.exists() and details.exists())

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
        for value in ("old-job", "..%5Cprivate", "00000000-0000-1000-8000-000000000000",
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


    def stamp(self, path, when):
        os.utime(path, (when, when))

    def test_result_expiry_is_hard_even_before_cleanup_with_or_without_job_memory(self):
        main = self.main
        for outcome in ("complete", "partial"):
            for remember in (True, False):
                with self.subTest(outcome=outcome, remember=remember):
                    job, path, details = self.publish(outcome, remember=remember)
                    now = int(time.time())
                    self.stamp(path, now - main.RESULT_RETENTION_SECONDS + 120)
                    self.stamp(details, now)
                    stamp = path.stat().st_mtime_ns
                    self.assertEqual(self.client.get(f"/status/{job}").status_code, 200)
                    self.assertEqual(self.get(job).content, self.docx)
                    self.assertEqual(path.stat().st_mtime_ns, stamp)
                    # The exact boundary is inclusive, not a sliding lifetime.
                    self.stamp(path, now - main.RESULT_RETENTION_SECONDS)
                    self.assertTrue(main.result_expired(path.stat(), now=now))
                    self.assertFalse(main.result_expired(path.stat(), now=now - 0.001))
                    self.assert_error(self.get(job), 404, "download_result_unavailable")
                    status = self.client.get(f"/status/{job}")
                    self.assertEqual(status.status_code, 404)
                    self.assertEqual(status.json()["error_code"], "download_result_unavailable")
                    self.assertEqual(status.headers["cache-control"], "no-store")
                    self.assertNotIn("review_details", status.json())
                    self.assertTrue(path.exists() and details.exists())
                    main.clean_result_files(logging.getLogger("test-expiry"), now=now)
                    self.assertFalse(path.exists() or details.exists())
                    self.assert_error(self.get(job), 404, "download_result_unavailable")
                    self.assertNotEqual(self.client.get(f"/status/{job}").status_code, 200)

    def test_deadline_is_checked_again_after_zip_validation(self):
        job, path, details = self.publish()
        with mock.patch.object(self.main, "result_expired", side_effect=[False, True]) as expiry:
            self.assert_error(self.get(job), 404, "download_result_unavailable")
            self.assertEqual(expiry.call_count, 2)
        self.assertTrue(path.exists() and details.exists())

    def test_cleanup_separates_published_results_from_abandoned_artifacts(self):
        main = self.main
        now = int(time.time())
        for outcome in ("complete", "partial"):
            job, result, companion = self.publish(outcome, remember=False)
            self.stamp(result, now - 23 * 3600)
            # Even an old sanitized companion follows the result's deadline.
            self.stamp(companion, now - 25 * 3600)
            old_pending = Path(main.result_paths(job)[2])
            old_pending.write_bytes(b"unfinished")
            self.stamp(old_pending, now - 2 * 3600)
            companion_pending = Path(main.detail_paths(job)[1])
            companion_pending.write_bytes(b"unfinished")
            self.stamp(companion_pending, now - 2 * 3600)
            orphan = Path(main.detail_paths(str(uuid.uuid4()))[0])
            orphan.write_text("{}")
            self.stamp(orphan, now - 2 * 3600)
            fresh_pending = Path(main.result_paths(str(uuid.uuid4()))[2])
            fresh_pending.write_bytes(b"new")
            self.stamp(fresh_pending, now - 10)
            main.clean_result_files(logging.getLogger("test-artifacts"), now=now)
            self.assertTrue(result.exists() and companion.exists() and fresh_pending.exists())
            self.assertFalse(old_pending.exists() or companion_pending.exists() or orphan.exists())
            self.assertEqual(self.get(job).content, self.docx)

    def test_expired_result_cannot_be_downloaded_when_deletion_fails(self):
        now = int(time.time())
        job, path, details = self.publish(remember=False)
        self.stamp(path, now - self.main.RESULT_RETENTION_SECONDS - 1)
        with mock.patch.object(self.main, "delete_files", return_value=0):
            self.main.clean_result_files(logging.getLogger("test-failed-removal"), now=now)
        self.assertTrue(path.exists() and details.exists())
        self.assert_error(self.get(job), 404, "download_result_unavailable")
        self.main.clean_result_files(logging.getLogger("test-retry-removal"), now=now)
        self.assertFalse(path.exists() or details.exists())

    def test_cleanup_cannot_make_conflicting_unexpired_result_downloadable(self):
        main = self.main
        now = int(time.time())
        job, older, details = self.publish(remember=False)
        newer = Path(main.result_paths(job)[1])
        newer.write_bytes(self.docx)
        self.stamp(older, now - main.RESULT_RETENTION_SECONDS - 1)
        self.stamp(newer, now - 10)
        self.assert_error(self.get(job), 404, "download_result_unavailable")
        with mock.patch.object(main, "delete_files", return_value=0) as remove:
            main.clean_result_files(logging.getLogger("test-conflict"), now=now)
            remove.assert_called_once_with([str(newer)], mock.ANY)
        self.assertTrue(older.exists() and newer.exists())
        self.assert_error(self.get(job), 404, "download_result_unavailable")
        main.clean_result_files(logging.getLogger("test-conflict"), now=now)
        self.assertFalse(older.exists() or newer.exists() or details.exists())
        self.assert_error(self.get(job), 404, "download_result_unavailable")

    def test_parallel_downloads_leave_one_immutable_publication(self):
        from concurrent.futures import ThreadPoolExecutor

        job, path, details = self.publish("partial", remember=False)
        stamp = path.stat().st_mtime_ns

        def download(_):
            with TestClient(self.main.app) as client:
                response = client.get(f"/download/{job}")
                return response.status_code, response.content, response.headers["X-JBG-Review-Outcome"]

        with ThreadPoolExecutor(max_workers=4) as pool:
            outcomes = list(pool.map(download, range(4)))
        self.assertEqual(outcomes, [(200, self.docx, "partial")] * 4)
        self.assertTrue(details.exists())
        self.assertEqual(path.stat().st_mtime_ns, stamp)


if __name__ == "__main__":
    unittest.main()
