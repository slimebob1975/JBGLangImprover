"""Package the tested Git commit and its build metadata, never the worktree."""

import argparse
import json
import os
import re
import subprocess
import tempfile
from pathlib import Path, PurePosixPath
from zipfile import ZIP_DEFLATED, ZipFile

from scripts.write_build_info import build_info

ROOT = Path(__file__).resolve().parents[1]
FORBIDDEN_DIRS = {
    ".git", "venv", ".venv", "env", "uploads", "results", "logs",
    "__pycache__", ".pytest_cache", "langimprover_venv",
}
FORBIDDEN_FILES = {
    "build_info.json", "release.zip", "start_local_service.ps1",
    "propagate-gitchanges.ps1", "pyvenv.cfg",
}


def _git(repo, *args):
    return subprocess.check_output(["git", *args], cwd=repo)


def _forbidden_path(name):
    """Reject known local/runtime paths even if accidentally committed.

    This is a path guard, not a general secret-content scanner. Explicitly
    tracked configuration templates are allowed.
    """
    path = PurePosixPath(name)
    parts = tuple(part.lower() for part in path.parts)
    if not parts or path.is_absolute() or ".." in parts or "\\" in name:
        return True
    leaf = parts[-1]
    if any(part in FORBIDDEN_DIRS for part in parts) or leaf in FORBIDDEN_FILES:
        return True
    if leaf.startswith(".env") and leaf != ".env_template":
        return True
    if leaf.startswith("start_local_service") and leaf.endswith(".ps1") and leaf != "start_local_service_template.ps1":
        return True
    if parts[0] == "openai" and not leaf.endswith("_template.json"):
        return True
    if leaf.startswith("~$") or leaf.endswith((".pyc", ".pyo", ".pem", ".key", ".pfx", ".p12", ".publishsettings")):
        return True
    return leaf.endswith(".json") and leaf.startswith(("wordlevel_capture", "frozen_wordlevel_comparison"))


def _tracked_files(repo, commit):
    """Get the exact regular files from the tested tree, not the index."""
    files = set()
    for entry in _git(repo, "ls-tree", "-r", "-z", commit).split(b"\0"):
        if not entry:
            continue
        attributes, raw_name = entry.split(b"\t", 1)
        mode, kind, _ = attributes.split()
        name = raw_name.decode("utf-8")
        if mode not in (b"100644", b"100755") or kind != b"blob":
            raise ValueError(f"Unsupported tracked entry in release: {name}")
        if _forbidden_path(name):
            raise ValueError(f"Forbidden tracked path in release: {name}")
        files.add(name)
    return files


def _verify_archive(archive, expected_files, commit):
    names = archive.namelist()
    files = {member.filename for member in archive.infolist() if not member.is_dir()}
    if len(names) != len(set(names)) or files != expected_files:
        raise ValueError("Release archive does not match the expected file set")
    # git archive records the source commit in the ZIP comment.
    if archive.comment != commit.encode("ascii"):
        raise ValueError("Release archive does not identify the tested commit")
    if archive.testzip() is not None:
        raise ValueError("Release archive failed its CRC check")


def package_release(environment, output, *, repo=ROOT, env=os.environ):
    if environment not in ("dev", "prod"):
        raise ValueError("Release environment must be dev or prod")
    commit = env.get("GITHUB_SHA", "")
    if not re.fullmatch(r"[0-9a-f]{40}|[0-9a-f]{64}", commit):
        raise ValueError("GITHUB_SHA must identify the tested Git commit")
    if _git(repo, "rev-parse", "HEAD").decode("ascii").strip() != commit:
        raise ValueError("Checked-out HEAD does not match GITHUB_SHA")

    # Fail if the test/build steps changed tracked files (staged or unstaged).
    # Untracked files are deliberately ignored, and cannot enter git archive.
    if subprocess.run(["git", "diff", "--quiet", "HEAD", "--"], cwd=repo).returncode:
        raise ValueError("Tracked files differ from the tested Git commit")
    expected = _tracked_files(repo, commit)
    metadata = build_info(environment, env=env)

    output = Path(output).absolute()
    if output.exists() or output.is_symlink():
        raise FileExistsError(f"Release output already exists: {output}")
    # A failed validation must not leave a publishable partial release.
    with tempfile.TemporaryDirectory(prefix=".release-", dir=output.parent) as tmp:
        staged = Path(tmp) / "release.zip"
        subprocess.run(["git", "archive", "--format=zip", f"--output={staged}", commit],
                       cwd=repo, check=True)
        with ZipFile(staged, "a", compression=ZIP_DEFLATED) as archive:
            _verify_archive(archive, expected, commit)
            archive.writestr("build_info.json", json.dumps(metadata, indent=2) + "\n")
        with ZipFile(staged) as archive:
            _verify_archive(archive, expected | {"build_info.json"}, commit)
            if json.loads(archive.read("build_info.json")) != metadata:
                raise ValueError("Release build metadata does not match the current build")
        staged.replace(output)
    print(f"Packaged {commit} ({environment}): {len(expected)} tracked files + build_info.json")
    return output


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("environment", choices=("dev", "prod"))
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    package_release(args.environment, args.output)


if __name__ == "__main__":
    main()
