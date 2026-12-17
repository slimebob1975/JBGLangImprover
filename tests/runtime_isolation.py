"""Test-only runtime isolation, usable from both pytest and unittest."""

import importlib
import logging
import os
import shutil
from contextlib import contextmanager
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
SAFE_ENV = {
    "JBG_KEEP_DEBUG_DATA": "0",
    "JBG_WORDLEVEL_CAPTURE_PATH": "",
    "JBG_SUGGESTION_SPLIT_DRY_RUN": "0",
    "JBG_SUGGESTION_SPLIT_SHADOW": "0",
    "JBG_MAX_PARALLEL_MODEL_CALLS": "4",
    "OPENAI_API_KEY": "",
    "FRAME_ANCESTORS": "'self'",
    "APP_TITLE": "JBG Klarspråkning",
}


@contextmanager
def safe_test_defaults():
    """Disable inherited diagnostics, dotenv and accidental real model calls.

    Individual tests can deliberately override these defaults inside their scope.
    Assert on exit as well, since the application catches model exceptions.
    """
    with mock.patch.dict(os.environ, SAFE_ENV), \
         mock.patch("dotenv.load_dotenv", return_value=False), \
         mock.patch("app.src.JBGModelClient._default_retry_delay", return_value=0), \
         mock.patch("openai.OpenAI", side_effect=AssertionError("Unmocked model call in test")) as guard, \
         mock.patch("openai.AsyncOpenAI", side_effect=AssertionError("Unmocked async model call in test")) as async_guard:
        try:
            yield
        finally:
            guard.assert_not_called()
            async_guard.assert_not_called()


def _close_run_loggers(log_dir):
    # The app keeps FileHandlers open after a run. Close only loggers belonging
    # to this test before TemporaryDirectory tries to remove them on Windows.
    for name, logger in list(logging.Logger.manager.loggerDict.items()):
        if not name.startswith("run-") or not isinstance(logger, logging.Logger):
            continue
        if not any(isinstance(handler, logging.FileHandler)
                   and Path(handler.baseFilename).resolve().is_relative_to(log_dir)
                   for handler in logger.handlers):
            continue
        for handler in list(logger.handlers):
            logger.removeHandler(handler)
            handler.close()


@contextmanager
def isolated_app():
    """Import and exercise app.main without touching the service's runtime data.

    The first import itself creates relative directories and mounts static
    assets, so it must also occur in the sandbox. Clients/lifespan must be
    closed before leaving this context. Run these tests serially per process
    (cwd and app globals are process-wide).
    """
    with TemporaryDirectory(prefix="jbg-app-test-") as tmp, safe_test_defaults():
        root = Path(tmp).resolve()
        for asset in ("static", "templates"):
            shutil.copytree(ROOT / asset, root / asset)
        dirs = {name: str(root / folder) for name, folder in (
            ("UPLOAD_DIR", "uploads"), ("RESULTS_DIR", "results"), ("LOG_DIR", "logs")
        )}
        for directory in dirs.values():
            Path(directory).mkdir()
        cwd = Path.cwd()
        try:
            os.chdir(root)
            main = importlib.import_module("app.main")
            with mock.patch.multiple(main, **dirs, jobs_lang={}, FRAME_ANCESTORS=SAFE_ENV["FRAME_ANCESTORS"]):
                try:
                    yield main
                finally:
                    _close_run_loggers(root / "logs")
        finally:
            os.chdir(cwd)
