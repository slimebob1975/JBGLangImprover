"""Exercise the same Git archive + metadata code used in both Azure builds."""

import json
import os
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path
from unittest import mock
from zipfile import ZipFile

from scripts.package_release import _forbidden_path, package_release


class ReleasePathGuardTests(unittest.TestCase):
    def test_known_local_data_is_forbidden_but_templates_are_allowed(self):
        for path in (
            ".env", ".env.local", "openai/azure_keys.json", "venv/bin/python",
            "results/report.docx", "uploads/report.docx", "logs/job.log",
            "build_info.json", "release.zip", "start_local_service.ps1",
            "start_local_service_9B.ps1", "custom-venv/pyvenv.cfg",
            "wordlevel_capture_local.json", "frozen_wordlevel_comparison_v14.json",
            "app/__pycache__/main.pyc", "private.pem", "../outside",
        ):
            with self.subTest(path=path):
                self.assertTrue(_forbidden_path(path))
        for path in (
            ".env_template", "openai/azure_keys_template.json", "app/main.py",
            "tests/fixtures/wordlevel_frozen_v1.json", "start_local_service_template.ps1",
        ):
            with self.subTest(path=path):
                self.assertFalse(_forbidden_path(path))


@unittest.skipUnless(shutil.which("git"), "Git is required for archive regression tests")
class ReleaseArchiveTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory(prefix="jbg-release-test-")
        self.addCleanup(directory.cleanup)
        root = Path(directory.name).resolve()
        self.repo = root / "checkout"
        self.repo.mkdir()
        self.output = root / "build" / "release.zip"
        self.output.parent.mkdir()
        self.tracked = {
            "VERSION": b"1.2.1\n",
            "app/main.py": b"# tested source\n",
            "requirements.txt": b"# tested requirements\n",
            "startup.sh": b"#!/bin/bash\n",
            "templates/index.html": b"<html>test only</html>\n",
            ".env_template": b"EXAMPLE=placeholder\n",
            "openai/azure_keys_template.json": b'{"api_key": "placeholder"}\n',
            "tests/fixtures/wordlevel_frozen_v1.json": b'{"cases": []}\n',
        }
        for name, contents in self.tracked.items():
            self._write(name, contents)
        git_env = {key: value for key, value in os.environ.items() if not key.upper().startswith("GIT_")}
        git_env.update(GIT_CONFIG_NOSYSTEM="1", GIT_CONFIG_GLOBAL=str(root / "empty-gitconfig"),
                       GIT_ALLOW_PROTOCOL="file", GIT_TERMINAL_PROMPT="0")
        Path(git_env["GIT_CONFIG_GLOBAL"]).touch()
        self.enterContext(mock.patch.dict(os.environ, git_env, clear=True))
        self._git("init", "--quiet")
        self._git("config", "core.autocrlf", "false")
        self._git("add", "--all")
        self._commit("Tested source")
        self.env = {
            "GITHUB_SHA": self._head(), "GITHUB_REF_NAME": "dev", "GITHUB_RUN_NUMBER": "42",
            "GITHUB_REPOSITORY": "example/JBGLangImprover", "GITHUB_SERVER_URL": "https://github.com",
        }

    def _write(self, path, data):
        file = self.repo / path
        file.parent.mkdir(parents=True, exist_ok=True)
        file.write_bytes(data)
        return file

    def _git(self, *args):
        return subprocess.check_output(["git", *args], cwd=self.repo, stderr=subprocess.STDOUT)

    def _commit(self, message):
        self._git("-c", "user.name=Release test", "-c", "user.email=test@example.invalid",
                  "-c", "commit.gpgsign=false", "commit", "--quiet", "-m", message)

    def _head(self):
        return self._git("rev-parse", "HEAD").decode("ascii").strip()

    def _package(self, environment="dev", env=None):
        return package_release(environment, self.output, repo=self.repo,
                               env=self.env if env is None else env)

    def test_only_tested_git_files_and_generated_metadata_are_packaged(self):
        # Simulate private data and stale output on a self-hosted runner.
        # These are disposable test sentinels, never real files.
        local = (
            ".env", "openai/azure_keys.json", "venv/bin/python",
            "uploads/old.docx", "results/old.docx", "logs/old.log",
            "wordlevel_capture_local.json", "frozen_wordlevel_comparison_v14.json",
            "start_local_service.ps1", "release.zip", "build_info.json",
            "untracked-test-output.txt",
        )
        for name in local:
            self._write(name, b"local sentinel")
        self.assertEqual(self._package(), self.output)
        with ZipFile(self.output) as archive:
            files = {member.filename for member in archive.infolist() if not member.is_dir()}
            self.assertEqual(files, set(self.tracked) | {"build_info.json"})
            self.assertEqual(archive.comment, self.env["GITHUB_SHA"].encode("ascii"))
            self.assertIsNone(archive.testzip())
            for name, content in self.tracked.items():
                self.assertEqual(archive.read(name), content)
            info = json.loads(archive.read("build_info.json"))
            self.assertEqual(info["commit"], self.env["GITHUB_SHA"])
            self.assertEqual(info["branch"], "dev")
            self.assertEqual(info["environment"], "dev")
            self.assertEqual(info["run_number"], "42")
            self.assertEqual(info["repository_url"], "https://github.com/example/JBGLangImprover")
            self.assertTrue(info["built_at"])
        for name in local:
            self.assertEqual((self.repo / name).read_bytes(), b"local sentinel")

    def test_prod_uses_same_packaging_and_its_own_metadata(self):
        env = dict(self.env, GITHUB_REF_NAME="prod")
        self._package("prod", env)
        with ZipFile(self.output) as archive:
            info = json.loads(archive.read("build_info.json"))
            self.assertEqual((info["branch"], info["environment"], info["commit"]),
                             ("prod", "prod", self.env["GITHUB_SHA"]))

    def test_wrong_or_missing_commit_is_rejected(self):
        for value in ("", "0" * 40):
            with self.subTest(sha=value):
                with self.assertRaises(ValueError):
                    self._package(env=dict(self.env, GITHUB_SHA=value))
                self.assertFalse(self.output.exists())

    def test_modified_tracked_files_are_rejected_even_if_staged(self):
        self._write("app/main.py", b"# changed after tests\n")
        for stage in (False, True):
            with self.subTest(staged=stage):
                if stage:
                    self._git("add", "app/main.py")
                with self.assertRaisesRegex(ValueError, "Tracked files differ"):
                    self._package()
                self.assertFalse(self.output.exists())

    def test_accidentally_committed_runtime_data_blocks_release(self):
        self._write("logs/accidentally-tracked.log", b"test sentinel")
        self._git("add", "logs/accidentally-tracked.log")
        self._commit("Accidental tracked data")
        with self.assertRaisesRegex(ValueError, "Forbidden tracked path"):
            self._package(env=dict(self.env, GITHUB_SHA=self._head()))
        self.assertFalse(self.output.exists())

    def test_accidentally_committed_build_metadata_blocks_release(self):
        self._write("build_info.json", b"{}")
        self._git("add", "build_info.json")
        self._commit("Stale metadata")
        with self.assertRaisesRegex(ValueError, "Forbidden tracked path"):
            self._package(env=dict(self.env, GITHUB_SHA=self._head()))
        self.assertFalse(self.output.exists())

    def test_existing_release_output_is_never_reused_or_overwritten(self):
        self.output.write_bytes(b"stale release")
        with self.assertRaises(FileExistsError):
            self._package()
        self.assertEqual(self.output.read_bytes(), b"stale release")


if __name__ == "__main__":
    unittest.main()
