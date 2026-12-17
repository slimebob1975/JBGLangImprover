import io
import json
import logging
import os
import tempfile
import time
import unittest
import uuid
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

from docx import Document

from app.src import JBGLangImprovSuggestorAI as suggestor_module
from app.src.JBGDataRetention import DEBUG_ENV_VAR, loggable_text, run_file_paths
from app.src.JBGLangImprovSuggestorAI import JBGLangImprovSuggestorAI

from tests.runtime_isolation import ROOT, isolated_app

try:
    from fastapi.testclient import TestClient
    HAS_FASTAPI = True
except ImportError:  # pragma: no cover - beror på miljön
    HAS_FASTAPI = False


class LoggedTextTests(unittest.TestCase):
    """Dokumenttext hamnar bara i loggarna när felsökningsdata uttryckligen ska sparas."""

    def test_only_length_by_default(self):
        with mock.patch.dict(os.environ, {DEBUG_ENV_VAR: ""}):
            self.assertEqual(loggable_text("hemlig mening"), "<13 tecken>")
        with mock.patch.dict(os.environ, {DEBUG_ENV_VAR: "1"}):
            self.assertEqual(loggable_text("hemlig mening"), "'hemlig mening'")

    def test_rejected_proposals_are_logged_without_document_text(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "s.json"
            path.write_text(json.dumps({"type": "docx", "elements": [{
                "type": "paragraph", "element_id": "paragraph_1",
                "text": "Kassan fattade ett hemligt beslut om ersättning."}]}, ensure_ascii=False), encoding="utf-8")
            logger = logging.getLogger(f"retention-{id(self)}")
            logger.propagate = False
            suggestor = JBGLangImprovSuggestorAI(api_key="k", model="m", prompt_policy="p", temperature=1, logger=logger)
            suggestor.load_structure(str(path))
            # "hemligt" -> "x": avvisas som för olikt originalet
            suggestion = {"type": "paragraph", "element_id": "paragraph_1", "old": "hemligt", "new": "x"}
            for value, should_contain in (("", False), ("1", True)):
                with self.subTest(debug=value), mock.patch.dict(os.environ, {DEBUG_ENV_VAR: value}), \
                     self.assertLogs(logger, level="WARNING") as captured:
                    suggestor._postprocess_suggestions([suggestion])
                text = "\n".join(captured.output)
                self.assertIn("reason=", text)
                self.assertEqual("hemligt" in text, should_contain)

    def test_run_file_paths(self):
        self.assertEqual(run_file_paths("uploads/abc_Rapport.docx"), [
            "uploads/abc_Rapport.docx", "uploads/abc_Rapport_structure.json", "uploads/abc_Rapport_suggestions.json",
            "uploads/abc_Rapport_suggestion_filter_report.json", "uploads/abc_Rapport_global_findings.json",
            "uploads/abc_Rapport_run_summary.json",
        ])


@unittest.skipUnless(HAS_FASTAPI, "fastapi saknas i miljön")
class AppRetentionTests(unittest.TestCase):
    """Hela flödet genom appen: uppladdning, körning, nedladdning och städning."""

    def setUp(self):
        self.main = self.enterContext(isolated_app())
        self.client = TestClient(self.main.app)
        self.addCleanup(self.client.close)

    def run_job(self, debug=""):
        main = self.main
        document = Document()
        document.add_paragraph("Inledning", style="Heading 1")
        document.add_paragraph("Myndigheten har genomfört en granskning av ärendet.")
        buffer = io.BytesIO()
        document.save(buffer)
        editable, _, _ = main.load_prompt_parts(str(ROOT / "policy" / "prompt_policy.md"))
        client = SimpleNamespace(chat=SimpleNamespace(completions=SimpleNamespace(create=lambda **k: SimpleNamespace(
            choices=[SimpleNamespace(message=SimpleNamespace(content="[]"))], usage=None))))
        with mock.patch.object(suggestor_module.openai, "OpenAI", return_value=client), \
             mock.patch("app.src.JBGOpenAIPreflight.openai.AsyncOpenAI"), \
             mock.patch.dict(os.environ, {DEBUG_ENV_VAR: debug}):
            response = self.client.post("/upload/", data={
                "api_key": "sk-test", "model": "test-model", "editable_prompt": editable,
                "temperature": "1", "docx_mode": "simple",
            }, files={"file": ("Retention_test.docx", buffer.getvalue(),
                               "application/vnd.openxmlformats-officedocument.wordprocessingml.document")})
        self.assertEqual(response.status_code, 200)
        job_id = response.json()["job_id"]
        upload = os.path.join(main.UPLOAD_DIR, f"{job_id}_Retention_test.docx")
        result = os.path.join(main.RESULTS_DIR, f"{job_id}.result.docx")
        return job_id, upload, result

    def test_upload_and_diagnostics_are_deleted_after_the_run(self):
        job_id, upload, result = self.run_job()
        self.assertTrue(self.main.jobs_lang[job_id]["done"])
        self.assertIsNone(self.main.jobs_lang[job_id]["error"])
        status = self.client.get(f"/status/{job_id}")
        self.assertEqual(status.status_code, 200)
        self.assertTrue(status.json()["done"])
        self.assertTrue((Path(self.main.LOG_DIR) / f"{job_id}.log").is_file())
        self.assertEqual([p for p in run_file_paths(upload) if os.path.exists(p)], [])
        self.assertTrue(os.path.exists(result))

    def test_debug_setting_keeps_upload_and_diagnostics(self):
        _, upload, _ = self.run_job(debug="1")
        self.assertTrue(os.path.exists(upload))
        self.assertTrue(os.path.exists(os.path.splitext(upload)[0] + "_structure.json"))

    def test_result_and_companion_are_kept_after_download_and_job_pruning(self):
        job_id, _, result = self.run_job()
        response = self.client.get(f"/download/{job_id}")
        self.assertEqual(response.status_code, 200)
        self.assertTrue(response.content.startswith(b"PK"))
        companion, pending = map(Path, self.main.detail_paths(job_id))
        self.assertTrue(companion.is_file())
        self.assertFalse(pending.exists())
        self.assertTrue(os.path.exists(result))
        details = self.client.get(f"/status/{job_id}").json()
        timestamp = Path(result).stat().st_mtime_ns
        # The one-hour in-memory policy stays the same. A different worker
        # (or restarted process) can resolve exactly the same publication.
        self.main.prune_jobs(now=time.time() + 2 * 3600)
        self.assertNotIn(job_id, self.main.jobs_lang)
        self.assertEqual(self.client.get(f"/status/{job_id}").json(), details)
        second = self.client.get(f"/download/{job_id}")
        self.assertEqual(second.status_code, 200)
        self.assertEqual(second.content, response.content)
        self.assertEqual(Path(result).stat().st_mtime_ns, timestamp)
        self.assertTrue(companion.exists())

    def test_publication_stamps_pending_file_even_when_move_preserves_old_mtime(self):
        main = self.main
        move = main.shutil.move
        old = time.time() - 3 * 24 * 3600
        started = time.time()

        def move_old_mtime(src, dst):
            result = move(src, dst)
            os.utime(dst, (old, old))
            return result

        with mock.patch.object(main.shutil, "move", side_effect=move_old_mtime):
            job_id, _, result = self.run_job()
        self.assertGreaterEqual(Path(result).stat().st_mtime, started - 1)
        self.assertEqual(self.client.get(f"/download/{job_id}").status_code, 200)

    def test_publication_timestamp_failure_leaves_no_downloadable_artifact(self):
        # The expiry timestamp is required for publication, not best effort.
        with mock.patch.object(self.main.os, "utime", side_effect=OSError("internal detail")):
            job_id, _, _ = self.run_job()
        self.assertEqual(self.client.get(f"/status/{job_id}").json()["error_code"], "result_write_failed")
        self.assertEqual(self.client.get(f"/download/{job_id}").status_code, 500)
        self.assertEqual(list(Path(self.main.RESULTS_DIR).iterdir()), [])
        self.assertEqual(list(Path(self.main.UPLOAD_DIR).iterdir()), [])

    def test_cleanup_removes_old_files_and_prunes_jobs(self):
        main = self.main
        now = time.time()
        old = now - 2 * 3600
        very_old = now - 31 * 24 * 3600
        expired_job, retained_job = str(uuid.uuid4()), str(uuid.uuid4())
        expired_result = Path(main.result_paths(expired_job)[0])
        retained_result = Path(main.result_paths(retained_job)[1])
        expired_companion = Path(main.detail_paths(expired_job)[0])
        retained_companion = Path(main.detail_paths(retained_job)[0])
        expired = [
            (expired_result, now - 25 * 3600),
            (expired_companion, now),
            (Path(main.UPLOAD_DIR) / "old_upload.docx", old),
            (Path(main.RESULTS_DIR) / "old.result.docx", old),
            (Path(main.RESULTS_DIR) / "old.review.json", old),
            (Path(main.RESULTS_DIR) / "old.review.pending", old),
            (Path(main.LOG_DIR) / "old.log", very_old),
        ]
        retained = [
            (retained_result, old),
            (retained_companion, now - 25 * 3600),
            (Path(main.UPLOAD_DIR) / "new_upload.docx", now),
            (Path(main.RESULTS_DIR) / "new.result.docx", now),
            (Path(main.LOG_DIR) / "recent.log", old),
        ]
        for path, timestamp in expired + retained:
            path.write_bytes(b"x")
            os.utime(path, (timestamp, timestamp))
        main.jobs_lang.update({
            "old-done": {"done": True, "created_at": old},
            "old-running": {"done": False, "created_at": old},
            "expired-running": {"done": False, "created_at": very_old},
            "new-done": {"done": True, "created_at": now},
        })
        main.run_cleanup(logging.getLogger("cleanup-test"))
        self.assertFalse(any(path.exists() for path, _ in expired))
        self.assertTrue(all(path.read_bytes() == b"x" for path, _ in retained))
        self.assertEqual(set(main.jobs_lang), {"old-running", "new-done"})

    def test_nested_runtime_does_not_touch_unrelated_files_or_jobs(self):
        # The outer runtime is a disposable stand-in for an existing service.
        # Its old files would be deleted if either cleanup call escaped.
        outside = self.main
        old = time.time() - 31 * 24 * 3600
        sentinels = [
            Path(outside.UPLOAD_DIR) / "existing.docx",
            Path(outside.RESULTS_DIR) / "existing.result.docx",
            Path(outside.LOG_DIR) / "existing.log",
        ]
        for path in sentinels:
            path.write_bytes(b"existing service data")
            os.utime(path, (old, old))
        snapshots = [(path.read_bytes(), path.stat().st_mtime_ns) for path in sentinels]
        outside_jobs = outside.jobs_lang
        outside_jobs["existing"] = {"done": True, "created_at": old}
        expected_job = dict(outside_jobs["existing"])
        outside_dirs = (outside.UPLOAD_DIR, outside.RESULTS_DIR, outside.LOG_DIR)
        outside_cwd = Path.cwd()

        with isolated_app() as inner, TestClient(inner.app) as client:
            self.assertEqual(inner.jobs_lang, {})
            self.assertEqual(client.get("/status/existing").status_code, 202)
            response = client.get("/download/existing")
            self.assertEqual(response.status_code, 404)
            self.assertEqual(response.json()["error_code"], "download_result_unavailable")
            # The real upload endpoint calls the real cleanup function.
            with mock.patch.multiple(self, main=inner, client=client):
                job_id, _, result = self.run_job(debug="1")
            self.assertTrue(Path(result).is_file())
            self.assertIsNone(inner.jobs_lang[job_id]["error"])
            inner.run_cleanup(logging.getLogger("isolation-test"))

        self.assertIs(outside.jobs_lang, outside_jobs)
        self.assertEqual(outside_jobs, {"existing": expected_job})
        self.assertEqual((outside.UPLOAD_DIR, outside.RESULTS_DIR, outside.LOG_DIR), outside_dirs)
        self.assertEqual(Path.cwd(), outside_cwd)
        self.assertEqual([(p.read_bytes(), p.stat().st_mtime_ns) for p in sentinels], snapshots)

    def test_cleanup_runs_on_a_timer(self):
        main = self.main
        calls = []
        with mock.patch.object(main, "CLEANUP_INTERVAL_SECONDS", 0.05), \
             mock.patch.object(main, "run_cleanup", side_effect=lambda logger: calls.append(time.time())):
            with TestClient(main.app):          # startar appens lifespan
                deadline = time.time() + 2
                while len(calls) < 2 and time.time() < deadline:
                    time.sleep(0.05)
        self.assertGreaterEqual(len(calls), 2)


if __name__ == "__main__":
    unittest.main()
