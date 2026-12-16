"""Execute the actual workflow Bash steps offline, never the Azure actions."""

import hashlib
import json
import os
import shlex
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock
from zipfile import ZipFile

from tests.test_release_automation import ROOT, load_workflow


TOOLS = ("bash", "git", "mktemp", "sha256sum", "unzip")


def _toolchain_environment():
    # setup-python's Linux interpreter may depend on its library directory.
    # Carry only the tool search paths, never the entire runner environment.
    return {key: os.environ[key] for key in ("PATH", "LD_LIBRARY_PATH")
            if key in os.environ}


def _workflow_temporary_directory():
    # CI runs executable fixtures. Use a private child of the runner's temp
    # directory (the same filesystem as its build venv), not a potentially
    # noexec system temp directory. Never clean the parent.
    return tempfile.TemporaryDirectory(
        prefix="jbg-workflow-test-", dir=os.environ.get("RUNNER_TEMP") or None,
    )


class WorkflowHarnessTests(unittest.TestCase):
    def test_only_toolchain_paths_are_inherited(self):
        with mock.patch.dict(os.environ, {
            "PATH": "/test/bin", "LD_LIBRARY_PATH": "/test/python/lib",
            "PYTHONPATH": "/other/modules", "GITHUB_TOKEN": "dummy-token",
            "OPENAI_API_KEY": "dummy-key", "GIT_CONFIG_GLOBAL": "/other/config",
            "GITHUB_ENV": "/other/env", "GITHUB_OUTPUT": "/other/output",
            "RUNNER_TEMP": "/other/temp", "LD_PRELOAD": "/other/library.so",
        }, clear=True):
            self.assertEqual(_toolchain_environment(), {
                "PATH": "/test/bin", "LD_LIBRARY_PATH": "/test/python/lib",
            })
        with mock.patch.dict(os.environ, {"PATH": "/test/bin"}, clear=True):
            self.assertEqual(_toolchain_environment(), {"PATH": "/test/bin"})

    def test_runner_temp_contains_only_a_test_owned_child(self):
        with tempfile.TemporaryDirectory(prefix="jbg-runner-parent-") as directory:
            parent = Path(directory).resolve()
            sentinel = parent / "existing-file"
            sentinel.write_bytes(b"untouched")
            with mock.patch.dict(os.environ, {"RUNNER_TEMP": str(parent)}):
                with _workflow_temporary_directory() as tmp:
                    child = Path(tmp).resolve()
                    self.assertEqual(child.parent, parent)
                    (child / "test-file").touch()
                self.assertFalse(child.exists())
            self.assertEqual(list(parent.iterdir()), [sentinel])
            self.assertEqual(sentinel.read_bytes(), b"untouched")


@unittest.skipUnless(
    sys.platform.startswith("linux") and all(shutil.which(tool) for tool in TOOLS),
    "Linux runner shell tools required for workflow execution tests",
)
class WorkflowExecutionTests(unittest.TestCase):
    def setUp(self):
        temporary = _workflow_temporary_directory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name).resolve()
        self.repo = self.root / "isolated checkout"
        self.repo.mkdir()
        (self.repo / "scripts").mkdir()
        for name in ("__init__.py", "package_release.py", "write_build_info.py"):
            shutil.copyfile(ROOT / "scripts" / name, self.repo / "scripts" / name)
        (self.repo / "app").mkdir()
        (self.repo / "app/main.py").write_text("# test fixture\n", encoding="utf-8")
        (self.repo / "VERSION").write_text("1.2.1\n", encoding="utf-8")
        (self.repo / "requirements.txt").write_text("# test fixture\n", encoding="utf-8")

        # No inherited Git configuration, network remotes, Python startup
        # hooks, credentials, or GitHub runner command files.
        self.runner = self.root / "runner temp"
        self.runner.mkdir()
        self.log = self.root / "commands.jsonl"
        self.env_file = self.root / "github-env"
        self.output_file = self.root / "github-output"
        config = self.root / "empty-gitconfig"
        config.touch()
        self.env = {
            **_toolchain_environment(), "HOME": str(self.root),
            "LANG": "C.UTF-8", "GIT_CONFIG_NOSYSTEM": "1",
            "GIT_CONFIG_GLOBAL": str(config), "GIT_ALLOW_PROTOCOL": "file",
            "GIT_TERMINAL_PROMPT": "0", "RUNNER_TEMP": str(self.runner),
            "GITHUB_ENV": str(self.env_file), "GITHUB_OUTPUT": str(self.output_file),
            "GITHUB_REPOSITORY": "example/fixture", "GITHUB_RUN_NUMBER": "1",
            "PYTHONNOUSERSITE": "1", "PYTHONDONTWRITEBYTECODE": "1",
            "JBG_TEST_LOG": str(self.log),
        }
        self._git("init")
        self._git("config", "core.autocrlf", "false")
        self._git("add", ".")
        self._git("-c", "user.name=Workflow test", "-c", "user.email=test@example.invalid",
                  "-c", "commit.gpgsign=false", "commit", "-m", "Fixture")
        self.commit = self._git("rev-parse", "HEAD").strip()
        self.env["GITHUB_SHA"] = self.commit
        self.sentinels = [".env", "release.zip", "logs/old.log", "uploads/old.docx"]
        for name in self.sentinels:
            path = self.repo / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(b"untouched test sentinel")

        # Substitute ONLY venv/pip/pytest execution, never the workflow shell
        # commands, the Git checks, the packager or ZIP/hash verification.
        stubs = self.root / "stub bin"
        stubs.mkdir()
        launcher = stubs / "python"
        stub = self.root / "stub.py"
        stub.write_text("""import json, os, shutil, subprocess, sys
from pathlib import Path
args = sys.argv[1:]
assert args[0] == "-m"
step = args[1]
with open(os.environ["JBG_TEST_LOG"], "a", encoding="utf-8") as log:
    log.write(json.dumps(step) + "\\n")
if step == os.environ.get("JBG_TEST_FAILURE"):
    sys.exit(42)
if step == "venv":
    target = Path(args[2]) / "bin" / "python"
    target.parent.mkdir(parents=True)
    shutil.copy2(os.environ["JBG_TEST_LAUNCHER"], target)
elif step == "scripts.package_release":
    sys.exit(subprocess.run([sys.executable, *args]).returncode)
elif step == "pytest" and os.environ.get("JBG_TEST_FAILURE") == "dirty":
    Path("app/main.py").write_text("# changed during tests\\n", encoding="utf-8")
elif step not in ("pip", "pytest"):
    sys.exit(99)
""", encoding="utf-8")
        launcher.write_text(
            "#!/bin/sh\nexec " + shlex.quote(sys.executable) + " " +
            shlex.quote(str(stub)) + ' "$@"\n', encoding="utf-8",
        )
        launcher.chmod(0o755)
        self.env["JBG_TEST_LAUNCHER"] = str(launcher)
        self.env["PATH"] = str(stubs) + os.pathsep + self.env["PATH"]

    def _git(self, *args):
        return subprocess.run(
            ["git", *args], cwd=self.repo, env=self.env, check=True,
            capture_output=True, text=True, timeout=30,
        ).stdout

    def _shell(self, step, env):
        self.assertEqual(step["shell"], "bash")
        self.env_file.write_text("", encoding="utf-8")
        # Match GitHub's explicit bash shell (errexit and pipefail).
        run = subprocess.run(
            ["bash", "--noprofile", "--norc", "-e", "-o", "pipefail", "-c", step["run"]],
            cwd=self.repo, env=env, capture_output=True, text=True, timeout=30,
        )
        for line in self.env_file.read_text(encoding="utf-8").splitlines():
            key, value = line.split("=", 1)
            env[key] = value
        return run

    def _build(self, environment, failure=""):
        env = dict(self.env, GITHUB_REF_NAME=environment, JBG_TEST_FAILURE=failure)
        self.log.unlink(missing_ok=True)
        self.output_file.write_text("", encoding="utf-8")
        for step in load_workflow(environment)["jobs"]["build"]["steps"]:
            if "run" not in step:
                continue  # checkout/setup/upload are represented by the fixture.
            run = self._shell(step, env)
            if run.returncode:
                break
        # A failed interpreter/launcher may never write a log. Report the
        # actual shell failure, rather than masking it with FileNotFoundError.
        self.assertTrue(
            self.log.is_file(),
            f"Test Python launcher did not write its log in {step['name']!r} "
            f"(exit {run.returncode}).\n{run.stdout}\n{run.stderr}",
        )
        records = [json.loads(line) for line in self.log.read_text(encoding="utf-8").splitlines()]
        return run, env, records

    def _assert_success(self, run):
        self.assertEqual(run.returncode, 0, run.stdout + run.stderr)

    def test_build_and_download_verification_for_both_environments(self):
        for environment in ("dev", "prod"):
            with self.subTest(environment=environment):
                run, env, records = self._build(environment)
                self._assert_success(run)
                self.assertEqual(records, ["venv", "pip", "pytest", "scripts.package_release"])
                package = Path(env["BUILD_DIR"]) / "release.zip"
                self.assertEqual(package.parent.parent, self.runner)
                output = dict(line.split("=", 1) for line in self.output_file.read_text().splitlines())
                expected = hashlib.sha256(package.read_bytes()).hexdigest()
                self.assertEqual(output, {"sha256": expected})
                with ZipFile(package) as archive:
                    names = {member.filename for member in archive.infolist() if not member.is_dir()}
                    self.assertEqual(names, set(self._git("ls-files").splitlines()) | {"build_info.json"})
                    metadata = json.loads(archive.read("build_info.json"))
                    self.assertEqual(metadata["commit"], self.commit)
                    self.assertEqual(metadata["environment"], environment)
                    self.assertEqual(metadata["branch"], environment)
                for name in self.sentinels:
                    self.assertEqual((self.repo / name).read_bytes(), b"untouched test sentinel")

                # A fresh deploy job receives only the build's digest and the
                # downloaded artifact. Simulate download, not Azure login.
                create, _, verify, _, _ = load_workflow(environment)["jobs"]["deploy"]["steps"]
                deploy_env = dict(self.env, EXPECTED_RELEASE_SHA256=output["sha256"])
                self._assert_success(self._shell(create, deploy_env))
                download = Path(deploy_env["DEPLOY_DIR"]) / "release.zip"
                self.assertEqual(download.parent.parent, self.runner)
                self.assertNotEqual(download.parent, package.parent)
                shutil.copyfile(package, download)
                self._assert_success(self._shell(verify, deploy_env))

                for invalid in ("", "not-a-hash", "0" * 64):
                    with self.subTest(digest=invalid):
                        run = self._shell(verify, dict(deploy_env, EXPECTED_RELEASE_SHA256=invalid))
                        self.assertNotEqual(run.returncode, 0)
                # A different valid ZIP (CRC passes) must still be rejected.
                with ZipFile(download, "w") as archive:
                    archive.writestr("other.txt", "a different release")
                run = self._shell(verify, deploy_env)
                self.assertNotEqual(run.returncode, 0)
                self.assertIn("does not match", run.stderr)
                # Even a matching hash cannot excuse an invalid ZIP.
                # Corrupt the stored payload without changing the ZIP's
                # header or recorded CRC, and use the corrupted file's hash.
                with ZipFile(download, "w") as archive:
                    archive.writestr("payload.txt", b"verify CRC")
                download.write_bytes(download.read_bytes().replace(b"verify CRC", b"broken CRC"))
                for damaged in (download.read_bytes(), b"not a zip"):
                    download.write_bytes(damaged)
                    digest = hashlib.sha256(damaged).hexdigest()
                    run = self._shell(verify, dict(deploy_env, EXPECTED_RELEASE_SHA256=digest))
                    self.assertNotEqual(run.returncode, 0)
                download.write_bytes(b"")
                self.assertNotEqual(self._shell(verify, deploy_env).returncode, 0)
                download.unlink()
                self.assertNotEqual(self._shell(verify, deploy_env).returncode, 0)

    def test_failed_build_steps_never_produce_release_or_digest(self):
        for environment in ("dev", "prod"):
            for failure, expected in (
                ("venv", ["venv"]),
                ("pip", ["venv", "pip"]),
                ("pytest", ["venv", "pip", "pytest"]),
                ("dirty", ["venv", "pip", "pytest", "scripts.package_release"]),
            ):
                with self.subTest(environment=environment, failure=failure):
                    run, env, records = self._build(environment, failure=failure)
                    self.assertEqual(run.returncode, 1 if failure == "dirty" else 42,
                                     run.stdout + run.stderr)
                    self.assertEqual(records, expected, run.stdout + run.stderr)
                    if failure == "dirty":
                        self.assertIn("Tracked files differ from the tested Git commit", run.stderr)
                    self.assertFalse((Path(env["BUILD_DIR"]) / "release.zip").exists())
                    self.assertEqual(self.output_file.read_text(), "")
                    self._git("restore", "app/main.py")

        # An interpreter startup failure is different from the simulated
        # venv/pip/pytest failures: the shim has not reached Python at all.
        # Fail explicitly and expose the original diagnostic.
        with self.subTest(failure="launcher"):
            launcher = Path(self.env["JBG_TEST_LAUNCHER"])
            launcher.write_text(
                "#!/bin/sh\nprintf '%s\\n' 'fixture launcher unavailable' >&2\nexit 127\n",
                encoding="utf-8",
            )
            with self.assertRaisesRegex(AssertionError, "fixture launcher unavailable"):
                self._build("dev")
