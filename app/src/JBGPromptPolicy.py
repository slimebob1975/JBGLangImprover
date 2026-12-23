"""Server-owned local review contract, shared by web and CLI entry points.

Only editorial text is supplied by the caller. A locked file section is a
model instruction, not a substitute for deterministic validation/rendering.
"""
from dataclasses import dataclass
import json
from pathlib import Path
import re
import unicodedata

try:
    from app.src.JBGEditLevel import build_local_prompt, MIN_LEVEL, MAX_LEVEL
    from app.src.JBGModelAssessment import assessment_prompt
except ModuleNotFoundError:
    from JBGEditLevel import build_local_prompt, MIN_LEVEL, MAX_LEVEL
    from JBGModelAssessment import assessment_prompt


# Existing chunker estimates tokens by dividing the serialized character
# count by four. Reserve at least 8,000 estimated document characters.
LOCAL_REVIEW_TOKEN_BUDGET = 8000
MIN_ESTIMATED_DOCUMENT_CHARS = 8000
MAX_LOCAL_SYSTEM_PROMPT_CHARS = LOCAL_REVIEW_TOKEN_BUDGET * 4 - MIN_ESTIMATED_DOCUMENT_CHARS
MAX_EDITABLE_PROMPT_CHARS = 12000
CATALOG_SCHEMA_VERSION = 1
DEFAULT_VARIANT_ID = "iaf_standard"
CATALOG_FILENAME = "review_prompts.json"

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


class InvalidPromptSelection(ValueError):
    """Invalid caller selection or editable override; do not echo it."""


@dataclass(frozen=True)
class PromptVariant:
    id: str
    label: str
    description: str
    version: str
    editable_prompt: str

    def public(self) -> dict:
        return {
            "id": self.id, "label": self.label, "description": self.description,
            "version": self.version, "editable_prompt": self.editable_prompt,
        }


@dataclass(frozen=True)
class PromptCatalog:
    policy_version: str
    default_id: str
    variants: tuple[PromptVariant, ...]
    locked_before: str
    locked_after: str

    def public(self) -> dict:
        # Never serialize the dataclass wholesale: it contains locked text.
        return {
            "schema_version": CATALOG_SCHEMA_VERSION,
            "policy_version": self.policy_version,
            "default_id": self.default_id,
            "max_prompt_chars": MAX_EDITABLE_PROMPT_CHARS,
            "variants": [variant.public() for variant in self.variants],
        }


@dataclass(frozen=True)
class ResolvedPrompt:
    variant: PromptVariant
    policy_version: str
    customized: bool
    prompt_policy: str   # complete common + editable text, before level/assessment


def _unique_json_object(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            raise ValueError("Duplicate prompt catalog field")
        result[key] = value
    return result


def _version(value) -> bool:
    return isinstance(value, str) and re.fullmatch(r"[1-9][0-9]{0,3}\.[0-9]{1,3}", value) is not None


def _has_disallowed_characters(text: str, *, multiline: bool) -> bool:
    allowed = "\n\r\t" if multiline else ""
    return any(unicodedata.category(char) in {"Cc", "Cs"} and char not in allowed for char in text)


def _metadata_text(value, max_length: int) -> bool:
    return (isinstance(value, str) and 0 < len(value) <= max_length
            and value == value.strip() and not _has_disallowed_characters(value, multiline=False)
            and not _MARKER_RE.search(value))


def _normalize_editorial(text: str, *, allow_empty: bool) -> str:
    if (not isinstance(text, str) or len(text) > MAX_EDITABLE_PROMPT_CHARS
            or _has_disallowed_characters(text, multiline=True)):
        raise ValueError("Invalid editorial prompt length or characters")
    validate_prompt(text)
    normalized = text.replace("\r\n", "\n").replace("\r", "\n").strip()
    if not normalized and not allow_empty:
        raise ValueError("Empty built-in editorial prompt")
    return normalized


def _check_system_prompt_budget(base_prompt: str, level: int | None) -> None:
    effective = build_local_prompt(base_prompt, level)
    if level is not None:
        effective += assessment_prompt()
    if len(effective) > MAX_LOCAL_SYSTEM_PROMPT_CHARS:
        raise ValueError("Local system prompt exceeds estimated input budget")


def load_prompt_catalog(policy_dir=DEFAULT_POLICY_PATH.parent) -> PromptCatalog:
    """Load and validate the entire catalog as one coherent server snapshot."""
    directory = Path(policy_dir).resolve()
    canonical_path = directory / DEFAULT_POLICY_PATH.name
    manifest_path = directory / CATALOG_FILENAME
    if canonical_path.is_symlink() or manifest_path.is_symlink():
        raise ValueError("Invalid catalog file path")
    canonical, before, after = load_prompt_parts(canonical_path)
    raw_manifest = manifest_path.read_text(encoding="utf-8")
    if len(raw_manifest) > 65536:
        raise ValueError("Prompt catalog too large")
    try:
        manifest = json.loads(raw_manifest, object_pairs_hook=_unique_json_object)
    except RecursionError:
        raise ValueError("Invalid prompt catalog nesting") from None
    if (not isinstance(manifest, dict)
            or set(manifest) != {"schema_version", "policy_version", "default_id", "variants"}
            or type(manifest["schema_version"]) is not int
            or manifest["schema_version"] != CATALOG_SCHEMA_VERSION
            or not _version(manifest["policy_version"])
            or manifest["default_id"] != DEFAULT_VARIANT_ID
            or not isinstance(manifest["variants"], list)
            or not 1 <= len(manifest["variants"]) <= 20):
        raise ValueError("Invalid prompt catalog")
    variants = []
    ids, labels, sources = set(), set(), set()
    for entry in manifest["variants"]:
        if (not isinstance(entry, dict)
                or set(entry) != {"id", "label", "description", "version", "source"}):
            raise ValueError("Invalid prompt variant fields")
        variant_id, label, description, version, source = (
            entry["id"], entry["label"], entry["description"], entry["version"], entry["source"])
        if (not isinstance(variant_id, str)
                or not re.fullmatch(r"[a-z][a-z0-9_]{0,63}", variant_id)
                or not _metadata_text(label, 100)
                or not _metadata_text(description, 300)
                or not _version(version)
                or not isinstance(source, str)
                or not re.fullmatch(r"prompt_[a-z0-9_]+\.md", source)
                or variant_id in ids or label in labels or source in sources):
            raise ValueError("Invalid or duplicate prompt variant")
        path = directory / source
        if path.is_symlink() or path.resolve().parent != directory:
            raise ValueError("Invalid prompt variant source path")
        if variant_id == DEFAULT_VARIANT_ID:
            if source != DEFAULT_POLICY_PATH.name:
                raise ValueError("Default must use canonical editable section")
            text = canonical
        else:
            if source in {DEFAULT_POLICY_PATH.name, "prompt_policy_template.md"}:
                raise ValueError("Non-default variant must use its own editorial file")
            text = path.read_text(encoding="utf-8")
        text = _normalize_editorial(text, allow_empty=False)
        full = assemble_local_prompt(before, text, after)
        for level in (None, *range(MIN_LEVEL, MAX_LEVEL + 1)):
            _check_system_prompt_budget(full, level)
        variants.append(PromptVariant(variant_id, label, description, version, text))
        ids.add(variant_id)
        labels.add(label)
        sources.add(source)
    if DEFAULT_VARIANT_ID not in ids:
        raise ValueError("Default variant is missing")
    return PromptCatalog(manifest["policy_version"], DEFAULT_VARIANT_ID, tuple(variants), before, after)


def resolve_review_prompt(catalog: PromptCatalog, prompt_id: str | None,
                          editable_prompt: str | None, edit_level: int | None) -> ResolvedPrompt:
    """Missing id => default; missing/blank override => selected server text."""
    selected = catalog.default_id if prompt_id is None else prompt_id
    if not isinstance(selected, str):
        raise InvalidPromptSelection("Unknown local prompt variant")
    variant = next((v for v in catalog.variants if v.id == selected), None)
    if variant is None:
        raise InvalidPromptSelection("Unknown local prompt variant")
    try:
        override = _normalize_editorial("" if editable_prompt is None else editable_prompt, allow_empty=True)
        text = override or variant.editable_prompt
        full = assemble_local_prompt(catalog.locked_before, text, catalog.locked_after)
        _check_system_prompt_budget(full, edit_level)
    except ValueError:
        raise InvalidPromptSelection("Invalid local prompt override") from None
    return ResolvedPrompt(variant, catalog.policy_version, text != variant.editable_prompt, full)
