"""Server-owned local review contract, shared by web and CLI entry points.

Only editorial text is supplied by the caller. A locked file section is a
model instruction, not a substitute for deterministic validation/rendering.
"""
from pathlib import Path
import re


DEFAULT_POLICY_PATH = Path(__file__).resolve().parents[2] / "policy" / "prompt_policy.md"
_MARKERS = (
    "<!-- START_LOCKED -->", "<!-- END_LOCKED -->",
    "<!-- START_EDITABLE -->", "<!-- END_EDITABLE -->",
    "<!-- START_LOCKED -->", "<!-- END_LOCKED -->",
)
_MARKER_RE = re.compile(r"<!--\s*(?:START|END)_(?:LOCKED|EDITABLE)\s*-->", re.IGNORECASE)


def parse_prompt_parts(content: str) -> tuple[str, str, str]:
    """Accept exactly locked / editable / locked, with no outside text."""
    matches = list(_MARKER_RE.finditer(content))
    if tuple(match.group() for match in matches) != _MARKERS:
        raise ValueError("Invalid local prompt policy markers")
    if (content[:matches[0].start()].strip()
            or content[matches[1].end():matches[2].start()].strip()
            or content[matches[3].end():matches[4].start()].strip()
            or content[matches[5].end():].strip()):
        raise ValueError("Unexpected text outside local prompt policy sections")
    before, editable, after = (
        content[matches[i].end():matches[i + 1].start()].strip()
        for i in (0, 2, 4)
    )
    if not all((before, editable, after)):
        raise ValueError("Empty local prompt policy section")
    return editable, before, after


def load_prompt_parts(prompt_path=DEFAULT_POLICY_PATH) -> tuple[str, str, str]:
    return parse_prompt_parts(Path(prompt_path).read_text(encoding="utf-8"))


def validate_prompt(editable_part: str) -> None:
    # Block section markers, including casing/whitespace variants. This is
    # format validation, not a general prompt-injection detector.
    if _MARKER_RE.search(editable_part):
        raise ValueError("Forbidden marker in editable local prompt")


def assemble_local_prompt(locked_before: str, editable_part: str, locked_after: str) -> str:
    """Replace only the editable text; never interpret it as a policy file."""
    validate_prompt(editable_part)
    return f"{locked_before}\n\n{editable_part}\n\n{locked_after}"


def compose_cli_prompt(policy_path, custom_path=None) -> str:
    """Canonical locked sections even for caller-supplied policy files.

    A plain file supplies editorial text; a well-formed legacy marked file
    supplies only its editable section. The optional additional text stays
    inside the editable area (never appended after the locked contract).
    """
    default, before, after = load_prompt_parts(DEFAULT_POLICY_PATH)
    if Path(policy_path).resolve() == DEFAULT_POLICY_PATH.resolve():
        editable = default
    else:
        text = Path(policy_path).read_text(encoding="utf-8")
        editable = parse_prompt_parts(text)[0] if _MARKER_RE.search(text) else text.strip()
    # Preserve the existing optional/missing-addition-file CLI behavior.
    if custom_path and Path(custom_path).exists():
        custom = Path(custom_path).read_text(encoding="utf-8").strip()
        if custom:
            editable += "\n\n" + custom
    return assemble_local_prompt(before, editable, after)
