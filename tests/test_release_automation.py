"""Release automation checks; Windows execution uses a disposable repo/venv."""

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import venv
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "start_local_service_template.ps1"


class LocalStartupTests(unittest.TestCase):
    def setUp(self):
        self.script = TEMPLATE.read_text(encoding="utf-8-sig")

    def test_local_commands_are_checked_and_tests_precede_uvicorn(self):
        script = self.script
        self.assertIn("$ErrorActionPreference = 'Stop'", script)
        self.assertRegex(script, r"& \$Exe @Arguments\s+if \(\$LASTEXITCODE -ne 0\) \{\s+throw ")
        self.assertIn("Push-Location -LiteralPath $Path", script)
        self.assertIn("try   { & $ScriptBlock }", script)
        self.assertIn("finally { Pop-Location }", script)
        commands = [
            "Invoke-Checked git.exe @('pull', '--ff-only')",
            "Invoke-Checked $BasePython @('-m', 'venv', $VenvDir)",
            "Invoke-Checked $Py @('-m', 'pip', 'install', '--upgrade', 'pip')",
            "Invoke-Checked $Py @('-m', 'pip', 'install', '-r', $VenvRequirements)",
            "Invoke-Checked $Py @('-m', 'pytest', '-q')",
            "Invoke-Checked $Py @('-m', 'uvicorn',",
        ]
        positions = [script.index(command) for command in commands]
        self.assertEqual(positions, sorted(positions))
        # There must not be a second, unchecked native invocation.
        self.assertEqual(len(re.findall(r"(?m)^\s+Invoke-Checked ", script)), len(commands))
        self.assertEqual(re.findall(r"(?m)^\s*& (.*)$", script), ["$Exe @Arguments"])
        self.assertNotRegex(script, r"(?m)^\s*(git(?:\.exe)? pull|python(?:\.exe)? -m|pip(?:\.exe)? |uvicorn(?:\.exe)? )")
        self.assertNotIn("continue-on-error", script)

    def test_service_configuration_and_local_file_are_preserved(self):
        script = self.script
        self.assertIn("$App        = 'app.main:app'", script)
        self.assertIn("$Port       = 8060", script)
        self.assertIn("$VenvName  = 'langimprover_venv'", script)
        self.assertIn(r"$Py        = Join-Path $VenvDir 'Scripts\python.exe'", script)
        self.assertIn(r"$VenvRequirements = '.\requirements.txt'", script)
        self.assertIn("'--host', '127.0.0.1', '--port', \"$Port\"", script)
        self.assertNotIn("uvicorn[standard]", script)
        self.assertNotIn("Activate.ps1", script)
        self.assertNotIn("$Deactivate", script)
        self.assertNotIn("node.exe", script)
        self.assertIn("start_local_service.ps1", (ROOT / ".gitignore").read_text(encoding="utf-8").splitlines())


# Prefer Windows PowerShell, since it is the version that does NOT automatically
# stop on nonzero native exit codes. The static checks also run on Linux CI.
POWERSHELL = shutil.which("powershell.exe") or shutil.which("pwsh.exe")
GIT = shutil.which("git.exe")


def _ps_quote(value):
    return "'" + str(value).replace("'", "''") + "'"


@unittest.skipUnless(os.name == "nt" and POWERSHELL and GIT,
                     "native Windows PowerShell and Git required for startup execution test")
class LocalStartupExecutionTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory(prefix="jbg-startup-test-")
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name).resolve()
        self.repo = self.root / "test checkout"
        self.repo.mkdir()
        (self.repo / "app").mkdir()
        (self.repo / "app" / "main.py").write_text("# not a real service\n", encoding="utf-8")
        (self.repo / "requirements.txt").write_text("# no dependencies to install\n", encoding="utf-8")
        self.remote = self.root / "test remote.git"
        self.caller = self.root / "caller directory"
        self.caller.mkdir()

        # Git may use ONLY the disposable local file remote, without user
        # configuration, hooks, prompts or network access.
        self.env = {key: value for key, value in os.environ.items() if not key.upper().startswith("GIT_")}
        self.env.update(
            GIT_CONFIG_NOSYSTEM="1",
            GIT_CONFIG_GLOBAL=str(self.root / "empty-gitconfig"),
            GIT_ALLOW_PROTOCOL="file",
            GIT_TERMINAL_PROMPT="0",
        )
        Path(self.env["GIT_CONFIG_GLOBAL"]).touch()
        self._git("init", "--bare", str(self.remote))
        self._git("init")
        self._git("symbolic-ref", "HEAD", "refs/heads/main")
        self._git("add", "app/main.py", "requirements.txt")
        self._commit("Test fixture")
        self.base_commit = self._git("rev-parse", "HEAD").stdout.decode().strip()
        self._git("remote", "add", "origin", self.remote.as_uri())
        self._git("push", "-u", "origin", "main")

        # Create a real, test-owned interpreter WITHOUT pip. Even if the
        # test doubles are not imported, it cannot install packages or serve.
        self.venv_root = self.root / "test environments"
        self.venv_dir = self.venv_root / "isolated venv"
        venv.EnvBuilder(with_pip=False).create(self.venv_dir)
        self.python = self.venv_dir / "Scripts" / "python.exe"
        self.assertTrue(self.python.is_file())
        self.log = self.root / "commands.jsonl"

        # Native Python processes stand in for each module. They only log the
        # command and exit; no dependencies, model calls, tests or server.
        stubs = self.root / "stub modules"
        stubs.mkdir()
        stub = """import json, os, sys
from pathlib import Path
step = Path(__file__).stem
if step == "pip":
    step = "pip-upgrade" if "--upgrade" in sys.argv else "dependencies"
with open(os.environ["JBG_STARTUP_TEST_LOG"], "a", encoding="utf-8") as log:
    log.write(json.dumps({"step": step, "args": sys.argv[1:],
        "python": sys.executable, "cwd": os.getcwd()}) + "\\n")
sys.exit(19 if os.environ["JBG_STARTUP_FAIL_STEP"] == step else 0)
"""
        for module in ("pip", "pytest", "uvicorn", "venv"):
            (stubs / f"{module}.py").write_text(stub, encoding="utf-8")
        self.env.update(PYTHONPATH=str(stubs), PYTHONNOUSERSITE="1",
                        JBG_STARTUP_TEST_LOG=str(self.log))

    def _git(self, *args):
        return subprocess.run([GIT, *args], cwd=self.repo, env=self.env,
                              capture_output=True, check=True, timeout=30)

    def _commit(self, message):
        self._git("-c", "user.name=Startup test", "-c", "user.email=test@example.invalid",
                  "-c", "commit.gpgsign=false", "commit", "-m", message)

    def _run_startup(self, fail_step="", missing_venv=False):
        self.log.unlink(missing_ok=True)
        self.env["JBG_STARTUP_FAIL_STEP"] = fail_step
        venv_name = "missing venv" if missing_venv else self.venv_dir.name
        script = TEMPLATE.read_text(encoding="utf-8-sig")
        # Replace ONLY test configuration; execute the actual template body.
        settings = {
            "TempDir": self.venv_root,
            "DevRoot": self.repo,
            "BasePython": sys.executable,
            "VenvName": venv_name,
        }
        for name, value in settings.items():
            script, n = re.subn(rf"(?m)^\${name}\s*=\s*'.*'$",
                                lambda _: "$" + name + " = " + _ps_quote(value), script)
            self.assertEqual(n, 1)
        script, n = re.subn(r"(?m)^\$Port\s*=\s*\d+$", "$Port = 8097", script)
        self.assertEqual(n, 1)
        local_script = self.root / "configured-start.ps1"
        local_script.write_text(script, encoding="utf-8-sig")

        harness = self.root / "run-startup.ps1"
        harness.write_text(
            f"$ErrorActionPreference = 'Stop'\n"
            f"$Caller = {_ps_quote(self.caller)}\n"
            "Set-Location -LiteralPath $Caller\n"
            "$Failed = $false\n"
            f"try {{ & {_ps_quote(local_script)} }}\n"
            "catch { $Failed = $true; Write-Host $_.Exception.Message }\n"
            "if ((Get-Location).Path -ne $Caller) { exit 97 }\n"
            "if ($Failed) { exit 1 }\n"
            "exit 0\n", encoding="utf-8-sig")
        run = subprocess.run(
            [POWERSHELL, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
             "-File", str(harness)],
            cwd=self.caller, env=self.env, capture_output=True, text=True,
            encoding="utf-8", errors="replace", timeout=60)
        records = [json.loads(line) for line in self.log.read_text(encoding="utf-8").splitlines()] if self.log.exists() else []
        self.assertNotEqual(run.returncode, 97, "startup failed to restore the caller's directory")
        return run, records

    def _assert_steps(self, run, records, steps, success=False):
        self.assertEqual(run.returncode, 0 if success else 1, run.stdout + run.stderr)
        self.assertEqual([r["step"] for r in records], steps, run.stdout + run.stderr)
        for record in records:
            self.assertEqual(Path(record["cwd"]).resolve(), self.repo)
            expected_python = Path(sys.executable) if record["step"] == "venv" else self.python
            self.assertEqual(Path(record["python"]).resolve(), expected_python.resolve())

    def test_native_failures_prevent_later_steps_and_success_starts_configured_service(self):
        ordered = ["pip-upgrade", "dependencies", "pytest", "uvicorn"]
        # Prepare an actual fast-forward on a test-owned branch.
        (self.repo / "remote-update.txt").write_text("new version", encoding="utf-8")
        self._git("add", "remote-update.txt")
        self._commit("Remote update")
        self._git("push", "origin", "main")
        self._git("checkout", "-b", "startup-test", self.base_commit)
        self._git("branch", "--set-upstream-to=origin/main")
        self.assertFalse((self.repo / "remote-update.txt").exists())
        run, records = self._run_startup()
        self._assert_steps(run, records, ordered, success=True)
        self.assertEqual((self.repo / "remote-update.txt").read_text(encoding="utf-8"), "new version")
        self.assertEqual(records[0]["args"], ["install", "--upgrade", "pip"])
        self.assertEqual(records[1]["args"], ["install", "-r", r".\requirements.txt"])
        self.assertEqual(records[2]["args"], ["-q"])
        self.assertEqual(records[3]["args"], [
            "app.main:app", "--reload", "--host", "127.0.0.1", "--port", "8097", "--log-level", "debug"
        ])
        for step in ordered:
            with self.subTest(failure=step):
                run, records = self._run_startup(fail_step=step)
                self._assert_steps(run, records, ordered[:ordered.index(step) + 1])
        run, records = self._run_startup(fail_step="venv", missing_venv=True)
        self._assert_steps(run, records, ["venv"])

        # A divergent branch must not merge/rebase automatically or run pip.
        self._git("checkout", "-b", "divergent", self.base_commit)
        self._git("branch", "--set-upstream-to=origin/main")
        (self.repo / "local-only.txt").write_text("local version", encoding="utf-8")
        self._git("add", "local-only.txt")
        self._commit("Local divergence")
        head = self._git("rev-parse", "HEAD").stdout
        run, records = self._run_startup()
        self._assert_steps(run, records, [])
        self.assertEqual(self._git("rev-parse", "HEAD").stdout, head)
        self.assertFalse((self.repo / "remote-update.txt").exists())

        # A missing remote also prevents even the first pip call.
        self._git("remote", "set-url", "origin", (self.root / "missing remote").as_uri())
        run, records = self._run_startup()
        self._assert_steps(run, records, [])


def load_workflow(environment):
    path = ROOT / ".github" / "workflows" / f"azure-deploy-langimprover-app_{environment}.yml"
    # BaseLoader preserves GitHub's "on" key and scalar strings.
    return yaml.load(path.read_text(encoding="utf-8"), Loader=yaml.BaseLoader)


class DeploymentTestGateTests(unittest.TestCase):
    def test_both_workflows_require_full_suite_before_packaging_and_deploy(self):
        for environment in ("dev", "prod"):
            with self.subTest(environment=environment):
                workflow = load_workflow(environment)
                self.assertEqual(workflow["on"], {"push": {"branches": [environment]}, "workflow_dispatch": ""})
                self.assertEqual(set(workflow["jobs"]), {"build", "deploy"})
                build, deploy = (workflow["jobs"][job] for job in ("build", "deploy"))
                self.assertEqual(deploy["needs"], "build")
                self.assertEqual(build["permissions"], {"contents": "read"})
                self.assertEqual(deploy["permissions"], {"contents": "read", "id-token": "write"})
                self.assertEqual(deploy["environment"], {
                    "name": "Production",
                    "url": "${{ steps.deploy-to-webapp.outputs.webapp-url }}",
                })
                for job in (build, deploy):
                    self.assertEqual(job["runs-on"], "self-hosted")
                    for node in [job, *job["steps"]]:
                        self.assertNotIn("if", node)
                        self.assertNotIn("continue-on-error", node)
                        if "run" in node:
                            self.assertEqual(node["shell"], "bash")

                self.assertEqual([step.get("uses", step.get("name")) for step in build["steps"]], [
                    "actions/checkout@v5", "actions/setup-python@v6",
                    "Create isolated build directory and virtual environment", "Install dependencies",
                    "Run full isolated regression suite", "Write build info and package tested commit",
                    "actions/upload-artifact@v6",
                ])
                checkout, setup, create, install, test, package, upload = build["steps"]
                self.assertEqual(checkout["with"], {"clean": "true"})
                self.assertEqual(setup["with"], {"python-version": "3.13"})
                self.assertIn('mktemp -d "$RUNNER_TEMP/langimprover-build.XXXXXX"', create["run"])
                self.assertIn('python -m venv "$build_dir/venv"', create["run"])
                self.assertEqual(install["run"], '"$BUILD_DIR/venv/bin/python" -m pip install -r requirements.txt')
                self.assertEqual(test["run"].splitlines(), [
                    'test "$(git rev-parse HEAD)" = "$GITHUB_SHA"',
                    "git diff --quiet HEAD --",
                    '"$BUILD_DIR/venv/bin/python" -m pytest -q',
                ])
                self.assertEqual(package["id"], "package-release")
                self.assertEqual(package["run"].splitlines(), [
                    f'"$BUILD_DIR/venv/bin/python" -m scripts.package_release {environment} "$BUILD_DIR/release.zip"',
                    'release_sha256="$(sha256sum "$BUILD_DIR/release.zip")"',
                    'printf \'sha256=%s\\n\' "${release_sha256%% *}" >> "$GITHUB_OUTPUT"',
                ])
                self.assertEqual(build["outputs"], {"release_sha256": "${{ steps.package-release.outputs.sha256 }}"})
                self.assertEqual(upload["with"], {
                    "name": "python-app", "path": "${{ env.BUILD_DIR }}/release.zip", "if-no-files-found": "error",
                })

                self.assertEqual([step.get("uses", step.get("name")) for step in deploy["steps"]], [
                    "Create isolated deployment directory", "actions/download-artifact@v7",
                    "Verify downloaded release ZIP", "azure/login@v3.1.0", "azure/webapps-deploy@v3",
                ])
                create, download, verify, login, release = deploy["steps"]
                self.assertIn('mktemp -d "$RUNNER_TEMP/langimprover-deploy.XXXXXX"', create["run"])
                self.assertEqual(download["with"], {"name": "python-app", "path": "${{ env.DEPLOY_DIR }}"})
                self.assertEqual(verify["env"], {"EXPECTED_RELEASE_SHA256": "${{ needs.build.outputs.release_sha256 }}"})
                self.assertIn('sha256sum "$DEPLOY_DIR/release.zip"', verify["run"])
                self.assertIn('unzip -tq "$DEPLOY_DIR/release.zip"', verify["run"])
                self.assertEqual(login["with"], {
                    "auth-type": "IDENTITY", "tenant-id": "${{ secrets.AZURE_TENANT_ID }}",
                    "subscription-id": "${{ secrets.AZURE_SUBSCRIPTION_ID }}",
                })
                self.assertEqual(release["id"], "deploy-to-webapp")
                self.assertEqual(release["with"], {
                    "app-name": "app-iaf-langimprover", "slot-name": environment,
                    "package": "${{ env.DEPLOY_DIR }}/release.zip",
                })
        self.assertNotIn("pytest", (ROOT / "startup.sh").read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()
