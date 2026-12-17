import logging
import os
import subprocess
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import mock

from tests.runtime_isolation import ROOT, SAFE_ENV, isolated_app, safe_test_defaults

try:
    from fastapi.testclient import TestClient
    HAS_FASTAPI = True
except ImportError:
    HAS_FASTAPI = False


@unittest.skipUnless(HAS_FASTAPI, "fastapi/httpx saknas i miljön")
class RuntimeIsolationTests(unittest.TestCase):
    def test_web_test_collection_does_not_import_app_or_create_runtime_dirs(self):
        # A fresh interpreter detects accidental module-level app imports,
        # even if another test has already imported app.main in this process.
        code = """
import importlib
import importlib.util
import sys
from pathlib import Path

sys.path.insert(0, sys.argv[1])
modules = [
    "test_build_info", "test_data_retention", "test_default_prompt_protections",
    "test_gui_defaults", "test_user_display", "test_runtime_isolation", "test_openai_preflight", "test_review_failures",
]
if importlib.util.find_spec("pytest") is not None:
    modules.append("test_edit_level")
for name in modules:
    importlib.import_module("tests." + name)
assert "app.main" not in sys.modules
assert not any(Path(name).exists() for name in ("uploads", "results", "logs"))
"""
        with TemporaryDirectory() as tmp:
            result = subprocess.run([sys.executable, "-c", code, str(ROOT)],
                                    cwd=tmp, capture_output=True, text=True)
            self.assertEqual(result.returncode, 0, result.stdout + result.stderr)

    def test_teardown_after_exception_restores_state_and_closes_only_own_log(self):
        with isolated_app() as outer:
            outer_root = Path.cwd()
            outside_logger = outer.setup_run_logger(str(Path(outer.LOG_DIR) / "outside.log"))
            outside_log = next(h for h in outside_logger.handlers if isinstance(h, logging.FileHandler))
            jobs = outer.jobs_lang
            jobs["outside"] = {"done": False}
            old_dirs = (outer.UPLOAD_DIR, outer.RESULTS_DIR, outer.LOG_DIR)
            external_capture = str(Path(outer.UPLOAD_DIR) / "untouched.json")
            with mock.patch.dict(os.environ, {"JBG_WORDLEVEL_CAPTURE_PATH": external_capture,
                                             "JBG_KEEP_DEBUG_DATA": "1"}):
                with self.assertRaisesRegex(RuntimeError, "test failure"):
                    with isolated_app() as inner, TestClient(inner.app):
                        root = Path.cwd()
                        self.assertNotEqual(root, outer_root)
                        self.assertEqual(inner.jobs_lang, {})
                        self.assertEqual(os.environ["JBG_KEEP_DEBUG_DATA"], "0")
                        self.assertEqual(os.environ["JBG_WORDLEVEL_CAPTURE_PATH"], "")
                        logger = inner.setup_run_logger(str(Path(inner.LOG_DIR) / "inside.log"))
                        handler = next(h for h in logger.handlers if isinstance(h, logging.FileHandler))
                        self.assertIsNotNone(handler.stream)
                        raise RuntimeError("test failure")
                self.assertEqual(os.environ["JBG_WORDLEVEL_CAPTURE_PATH"], external_capture)
                self.assertEqual(os.environ["JBG_KEEP_DEBUG_DATA"], "1")
            self.assertFalse(root.exists())
            self.assertIsNone(handler.stream)
            self.assertEqual(logger.handlers, [])
            self.assertIsNotNone(outside_log.stream)
            self.assertEqual(Path.cwd(), outer_root)
            self.assertIs(outer.jobs_lang, jobs)
            self.assertEqual(jobs, {"outside": {"done": False}})
            self.assertEqual((outer.UPLOAD_DIR, outer.RESULTS_DIR, outer.LOG_DIR), old_dirs)
        self.assertFalse(outer_root.exists())
        self.assertIsNone(outside_log.stream)

    def test_model_guard_detects_even_a_caught_unmocked_call(self):
        import openai

        original = openai.OpenAI
        with self.assertRaises(AssertionError):
            with safe_test_defaults():
                self.assertEqual(os.environ["OPENAI_API_KEY"], SAFE_ENV["OPENAI_API_KEY"])
                with self.assertRaisesRegex(AssertionError, "Unmocked model call"):
                    openai.OpenAI(api_key="test")
        self.assertIs(openai.OpenAI, original)
        original_async = openai.AsyncOpenAI
        with self.assertRaises(AssertionError):
            with safe_test_defaults():
                with self.assertRaisesRegex(AssertionError, "Unmocked async model call"):
                    openai.AsyncOpenAI(api_key="test")
        self.assertIs(openai.AsyncOpenAI, original_async)
