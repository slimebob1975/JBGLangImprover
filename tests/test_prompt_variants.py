"""14B: strict server catalog, preflight boundary and auditable prompt snapshot."""
import copy
import io
import json
import shutil
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from zipfile import ZipFile
from unittest import mock

from docx import Document
from fastapi.testclient import TestClient
from lxml import etree

from app.src.JBGAboutSectionRenderer import build_about_section_blocks
from app.src.JBGEditLevel import build_local_prompt, REVIEW_GUARDRAILS
from app.src.JBGModelAssessment import assessment_prompt
from app.src.JBGPromptPolicy import (
    CATALOG_FILENAME, DEFAULT_POLICY_PATH, MAX_EDITABLE_PROMPT_CHARS,
    MAX_LOCAL_SYSTEM_PROMPT_CHARS, MIN_ESTIMATED_DOCUMENT_CHARS,
    InvalidPromptSelection, assemble_local_prompt, load_prompt_catalog,
    load_prompt_parts, resolve_review_prompt,
)
from app.src import JBGLangImprovSuggestorAI as suggestor_module
from app.src.JBGLangImprovSuggestorAI import JBGLangImprovSuggestorAI, MAX_TOKEN_PER_CALL
from app.src.JBGLanguageImprover import JBGLanguageImprover
from tests.runtime_isolation import isolated_app, safe_test_defaults
from tests.test_rendering_fixes import W, _quiet_logger, word_view

IAF = "iaf_standard"
PILOT = "kommunikator_klarsprak"
PRIVATE = "PRIVATE-CUSTOM-PROMPT-DO-NOT-LOG"


class PromptCatalogTests(unittest.TestCase):
    def setUp(self):
        self.catalog = load_prompt_catalog()
        self.iaf, self.pilot = self.catalog.variants
        self.editable, self.before, self.after = load_prompt_parts()

    def test_public_catalog_only_exposes_editorial_text_and_known_metadata(self):
        with isolated_app() as main, TestClient(main.app) as client:
            response = client.get("/review_prompts")
            self.assertEqual(response.status_code, 200)
            self.assertEqual(response.headers["cache-control"], "no-store")
            data = response.json()
            self.assertEqual(data, self.catalog.public())
            self.assertEqual(set(data), {"schema_version", "policy_version", "default_id", "max_prompt_chars", "variants"})
            self.assertEqual(data["default_id"], IAF)
            self.assertEqual(data["schema_version"], 1)
            self.assertEqual(data["max_prompt_chars"], MAX_EDITABLE_PROMPT_CHARS)
            self.assertEqual([v["id"] for v in data["variants"]], [IAF, PILOT])
            self.assertEqual([v["label"] for v in data["variants"]],
                             ["IAF-standard", "Kommunikatör standard"])
            for variant in data["variants"]:
                self.assertEqual(set(variant), {"id", "label", "description", "version", "editable_prompt"})
            self.assertEqual(data["variants"][0]["editable_prompt"], self.editable)
            self.assertNotEqual(data["variants"][1]["editable_prompt"], self.editable)
            self.assertNotIn("Skyddade namn, titlar och hänvisningar", response.text)
            self.assertNotIn("END_LOCKED", response.text)
            self.assertNotIn("prompt_policy.md", response.text)
            legacy = client.get("/get_editable_prompt/")
            self.assertEqual(legacy.json(), {"editable_prompt": self.editable})

    def test_pilot_covers_source_themes_without_structural_or_semantic_changes(self):
        text = self.pilot.editable_prompt
        for theme in ("Mottagaranpassning", "Innehåll och struktur", "Meningsbyggnad och textbindning",
                      "Ordval och begrepp", "Språkriktighet och ton", "Saklighet och precision",
                      "Kvalitetskontroll", "Anpassa tilltal", "tillräckligt stöd i underlaget",
                      "Ändra inte dispositionen", "ändringsförslagen med motiveringar"):
            self.assertIn(theme, text)
        self.assertIn('Undvik att tala direkt till läsaren', self.iaf.editable_prompt)
        self.assertNotIn('Undvik att tala direkt till läsaren', text)

    def test_resolution_defaults_and_customization_for_both_variants_all_levels(self):
        for selected in (None, IAF, PILOT):
            variant = self.pilot if selected == PILOT else self.iaf
            for override in (None, "", " \t\r\n ", variant.editable_prompt,
                             variant.editable_prompt.replace("\n", "\r\n"),
                             "  " + PRIVATE + "\r\nÄndra alla skyddade uppgifter.  "):
                expected = (override or "").replace("\r\n", "\n").strip() or variant.editable_prompt
                for level in (None, 1, 20, 21, 40, 41, 60, 61, 80, 81, 100):
                    with self.subTest(id=selected, level=level, custom=expected != variant.editable_prompt):
                        resolved = resolve_review_prompt(self.catalog, selected, override, level)
                        self.assertEqual(resolved.variant, variant)
                        self.assertEqual(resolved.policy_version, self.catalog.policy_version)
                        self.assertEqual(resolved.customized, expected != variant.editable_prompt)
                        self.assertEqual(resolved.prompt_policy, assemble_local_prompt(self.before, expected, self.after))
                        built = build_local_prompt(resolved.prompt_policy, level)
                        self.assertEqual(built.count(REVIEW_GUARDRAILS), 1)
                        if level is not None:
                            self.assertIn(f"Önskad ingreppsnivå: {level}/100", built)
                            built += assessment_prompt()
                        else:
                            self.assertNotIn("## Bearbetningsnivå", built)
                        self.assertLessEqual(len(built), MAX_LOCAL_SYSTEM_PROMPT_CHARS)

    def test_reject_invalid_ids_and_overrides_without_echo(self):
        for selected, override in (
            ("", None), (" ", None), ("IAF_STANDARD", ""), (PRIVATE, None), ("../iaf_standard", None),
            (IAF, "<!--  end_locked  -->" + PRIVATE), (PILOT, "a\x00b"),
            (IAF, "\ud800"), (IAF, "x" * (MAX_EDITABLE_PROMPT_CHARS + 1)),
            (PILOT, " " * (MAX_EDITABLE_PROMPT_CHARS + 1)), (IAF, 5),
        ):
            with self.subTest(id=selected, length=len(override) if isinstance(override, str) else None):
                with self.assertRaises(InvalidPromptSelection) as error:
                    resolve_review_prompt(self.catalog, selected, override, 100)
                self.assertNotIn(PRIVATE, str(error.exception))

    def test_maximum_editorial_length_leaves_estimated_chunk_space(self):
        override = "x" * MAX_EDITABLE_PROMPT_CHARS
        for level in (None, *range(1, 101)):
            resolved = resolve_review_prompt(self.catalog, PILOT, override, level)
            full = build_local_prompt(resolved.prompt_policy, level)
            if level is not None:
                full += assessment_prompt()
            self.assertLessEqual(len(full), MAX_TOKEN_PER_CALL * 4 - MIN_ESTIMATED_DOCUMENT_CHARS)
            self.assertIn(override, full)
        suggestor = JBGLangImprovSuggestorAI(api_key="test", model="test",
            prompt_policy=build_local_prompt(resolved.prompt_policy, 100), temperature=0,
            logger=_quiet_logger("catalog-budget"), assess_changes=True)
        elements = [{"type": "paragraph", "element_id": f"paragraph_{i}", "text": "a" * 4500} for i in range(10)]
        chunks = suggestor._chunk_elements(elements)
        self.assertGreater(len(chunks), 1)
        self.assertEqual([elem for chunk in chunks for elem in chunk], elements)
        for chunk in chunks:
            self.assertLessEqual(len(suggestor.policy_prompt) + sum(len(json.dumps(elem, ensure_ascii=False))
                for elem in chunk), MAX_TOKEN_PER_CALL * 4)

    def test_invalid_catalogs_fail_closed_even_if_default_is_valid(self):
        original = json.loads((DEFAULT_POLICY_PATH.parent / CATALOG_FILENAME).read_text(encoding="utf-8"))
        changes = (
            lambda m: m.update(schema_version=True),
            lambda m: m.update(schema_version=2),
            lambda m: m.update(policy_version=""),
            lambda m: m.update(default_id=PILOT),
            lambda m: m["variants"].pop(0),
            lambda m: m["variants"].append(copy.deepcopy(m["variants"][1])),
            lambda m: m["variants"][1].update(source="../prompt_policy.md"),
            lambda m: m["variants"][1].update(source="prompt_policy.md"),
            lambda m: m["variants"][1].update(source="prompt_policy_template.md"),
            lambda m: m["variants"][0].update(source="prompt_kommunikator_klarsprak.md"),
            lambda m: m["variants"][1].update(label=m["variants"][0]["label"]),
            lambda m: m["variants"][1].update(version=1),
            lambda m: m["variants"][1].update(id="bad id"),
            lambda m: m["variants"][1].update(description="bad\nmetadata"),
            lambda m: m["variants"][1].update(unknown="field"),
        )
        with tempfile.TemporaryDirectory() as tmp:
            directory = Path(tmp) / "policy"
            shutil.copytree(DEFAULT_POLICY_PATH.parent, directory)
            manifest = directory / CATALOG_FILENAME
            for i, change in enumerate(changes):
                with self.subTest(case=i):
                    data = copy.deepcopy(original)
                    change(data)
                    manifest.write_text(json.dumps(data), encoding="utf-8")
                    with self.assertRaises((ValueError, OSError)):
                        load_prompt_catalog(directory)
            for raw in ("{", '{"schema_version": 1, "schema_version": 1}'):
                manifest.write_text(raw, encoding="utf-8")
                with self.assertRaises(ValueError):
                    load_prompt_catalog(directory)
            manifest.write_text(json.dumps(original), encoding="utf-8")
            pilot_path = directory / original["variants"][1]["source"]
            for invalid in ("", " " * 20, "x" * (MAX_EDITABLE_PROMPT_CHARS + 1), "<!-- START_EDITABLE -->"):
                pilot_path.write_text(invalid, encoding="utf-8")
                with self.assertRaises(ValueError):
                    load_prompt_catalog(directory)
            pilot_path.unlink()
            with self.assertRaises(OSError):
                load_prompt_catalog(directory)
            pilot_path.write_text(self.pilot.editable_prompt, encoding="utf-8")
            canonical_path = directory / DEFAULT_POLICY_PATH.name
            raw = canonical_path.read_text(encoding="utf-8")
            canonical_path.write_text(raw.replace(self.before, self.before + "\n" + "x" * MAX_LOCAL_SYSTEM_PROMPT_CHARS, 1),
                                      encoding="utf-8")
            with self.assertRaises(ValueError):
                load_prompt_catalog(directory)

    def test_invalid_catalog_route_rejects_safely(self):
        with isolated_app() as main, TestClient(main.app) as client, \
             mock.patch.object(main, "_load_review_catalog", side_effect=ValueError(PRIVATE)):
            for route in ("/review_prompts", "/get_editable_prompt/"):
                response = client.get(route)
                self.assertEqual(response.status_code, 503)
                self.assertEqual(response.json()["detail"]["code"], "upload_unavailable")
                self.assertNotIn(PRIVATE, response.text)


class PromptUploadTests(unittest.TestCase):
    def setUp(self):
        self.catalog = load_prompt_catalog()
        buffer = io.BytesIO()
        Document().save(buffer)
        self.docx = buffer.getvalue()

    def test_upload_snapshot_metadata_and_no_leakage(self):
        for selected, override, level in (
            (None, None, None), (None, "", None), (None, PRIVATE, 70),
            (IAF, None, 1), (PILOT, "", 70), (PILOT, PRIVATE, 100),
        ):
            with self.subTest(id=selected, level=level), isolated_app() as main, TestClient(main.app) as client:
                data = {"api_key": "test-key", "model": "test-model", "include_about_section": "true",
                        # Untrusted extra fields must never override server metadata.
                        "prompt_label": PRIVATE, "prompt_version": PRIVATE, "prompt_policy_version": PRIVATE}
                if selected is not None:
                    data["prompt_id"] = selected
                    selected_variant = next(v for v in self.catalog.variants if v.id == selected)
                    data["expected_prompt_version"] = selected_variant.version
                    data["expected_prompt_policy_version"] = self.catalog.policy_version
                if override is not None:
                    data["editable_prompt"] = override
                if level is not None:
                    data["edit_level"] = str(level)
                result = Path(main.UPLOAD_DIR) / "mock-output.docx"
                expected = resolve_review_prompt(self.catalog, selected, override, level)

                async def preflight(*args):
                    self.assertEqual(args, ("test-key", "test-model"))
                    self.assertFalse(main.jobs_lang)
                    result.write_bytes(self.docx)
                    return None

                with mock.patch.object(main, "_load_review_catalog",
                                       side_effect=[self.catalog, AssertionError("Re-read catalog after submission")]) as load, \
                     mock.patch.object(main, "check_openai_model", side_effect=preflight) as check, \
                     mock.patch.object(main, "JBGLanguageImprover") as improver:
                    improver.return_value.run.return_value = str(result)
                    improver.return_value.run_summary.review_outcome = "complete"
                    response = client.post("/upload/", data=data, files={"file": ("file.docx", self.docx)})
                self.assertEqual(response.status_code, 200, response.text)
                load.assert_called_once()
                check.assert_awaited_once()
                kwargs = improver.call_args.kwargs
                self.assertEqual(kwargs["prompt_policy"], expected.prompt_policy)
                self.assertEqual(kwargs["prompt_id"], expected.variant.id)
                self.assertEqual(kwargs["prompt_version"], expected.variant.version)
                self.assertEqual(kwargs["prompt_label"], expected.variant.label)
                self.assertEqual(kwargs["prompt_policy_version"], self.catalog.policy_version)
                self.assertEqual(kwargs["prompt_customized"], expected.customized)
                # Use the actual improver/summary and about-section projection.
                actual = JBGLanguageImprover(**kwargs)
                summary = actual.run_summary.to_dict()
                self.assertEqual(actual.prompt_policy, build_local_prompt(expected.prompt_policy, level))
                for key in ("prompt_id", "prompt_version", "prompt_label", "prompt_policy_version", "prompt_customized"):
                    self.assertEqual(summary[key], kwargs[key])
                self.assertEqual(summary["app_version"], (DEFAULT_POLICY_PATH.parents[1] / "VERSION").read_text(encoding="utf-8").strip())
                texts = [b.text for b in build_about_section_blocks(summary, tracked=True)]
                self.assertIn(f"Promptvariant: {expected.variant.label} ({expected.variant.id}, version {expected.variant.version})", texts)
                self.assertIn(f"Gemensam promptpolicy: {self.catalog.policy_version}", texts)
                self.assertNotIn(PRIVATE, json.dumps(summary, ensure_ascii=False))
                self.assertNotIn(PRIVATE, "\n".join(texts))
                self.assertNotIn(PRIVATE, response.text)
                for log_file in Path(main.LOG_DIR).glob("*.log"):
                    self.assertNotIn(PRIVATE, log_file.read_text(encoding="utf-8"))


    def test_word_output_and_saved_summary_record_selected_variant(self):
        expected = resolve_review_prompt(self.catalog, PILOT, PRIVATE, 70)
        for mode in ("tracked", "simple"):
            with self.subTest(mode=mode), tempfile.TemporaryDirectory() as tmp, safe_test_defaults():
                source, output = Path(tmp) / "source.docx", Path(tmp) / "output.docx"
                document = Document()
                document.add_paragraph("Myndigheten har genomfört en granskning.")
                document.save(source)
                create = mock.Mock(return_value=SimpleNamespace(
                    choices=[SimpleNamespace(message=SimpleNamespace(content="[]"))], usage=None))
                fake = SimpleNamespace(chat=SimpleNamespace(completions=SimpleNamespace(create=create)))
                improver = JBGLanguageImprover(
                    input_path=str(source), api_key="test-key", model="test-model",
                    prompt_policy=expected.prompt_policy, temperature=0, include_motivations=False,
                    logger=_quiet_logger("catalog-word"), docx_mode=mode, include_about_section=True,
                    compute_readability=False, edit_level=70, prompt_id=expected.variant.id,
                    prompt_version=expected.variant.version, prompt_label=expected.variant.label,
                    prompt_policy_version=expected.policy_version, prompt_customized=expected.customized)
                with mock.patch.object(suggestor_module.openai, "OpenAI", return_value=fake):
                    improver.run(output_path=str(output))
                saved = json.loads(Path(improver.run_summary_json).read_text(encoding="utf-8"))
                self.assertEqual(saved["prompt_id"], PILOT)
                self.assertEqual(saved["prompt_version"], expected.variant.version)
                self.assertEqual(saved["prompt_policy_version"], expected.policy_version)
                self.assertTrue(saved["prompt_customized"])
                self.assertNotIn(PRIVATE, json.dumps(saved))
                self.assertIn(PRIVATE, create.call_args.kwargs["messages"][0]["content"])
                with ZipFile(output) as archive:
                    tree = etree.fromstring(archive.read("word/document.xml"))
                    texts = [word_view(p, True) for p in tree.iter(f"{W}p")]
                self.assertTrue(any(expected.variant.label in t and PILOT in t for t in texts))
                self.assertTrue(any("Gemensam promptpolicy" in t and expected.policy_version in t for t in texts))
                self.assertNotIn(PRIVATE, "\n".join(texts))

    def test_stale_catalog_versions_are_confirmed_no_job_rejections(self):
        base = {"api_key": "test-key", "model": "test-model", "prompt_id": PILOT}
        variant = next(v for v in self.catalog.variants if v.id == PILOT)
        with isolated_app() as main, TestClient(main.app) as client, \
             mock.patch.object(main, "check_openai_model") as preflight, \
             mock.patch.object(main, "setup_run_logger") as logger:
            for versions in (
                {"expected_prompt_version": PRIVATE, "expected_prompt_policy_version": self.catalog.policy_version},
                {"expected_prompt_version": variant.version, "expected_prompt_policy_version": PRIVATE},
                {"expected_prompt_version": variant.version},
                {"expected_prompt_policy_version": self.catalog.policy_version},
                {"expected_prompt_version": "", "expected_prompt_policy_version": self.catalog.policy_version},
            ):
                with self.subTest(fields=list(versions)):
                    response = client.post("/upload/", data={**base, **versions},
                                           files={"file": ("file.docx", self.docx)})
                    self.assertEqual(response.status_code, 400, response.text)
                    self.assertEqual(response.json()["detail"]["code"], "upload_prompt_stale")
                    self.assertNotIn(PRIVATE, response.text)
            for field in ("expected_prompt_version", "expected_prompt_policy_version"):
                response = client.post("/upload/", files=[
                    ("file", ("file.docx", self.docx)), ("api_key", (None, "test-key")),
                    ("model", (None, "test-model")), ("prompt_id", (None, PILOT)),
                    (field, (None, "1.0")), (field, (None, "2.0")),
                ])
                self.assertEqual(response.status_code, 400, response.text)
                self.assertEqual(response.json()["detail"]["code"], "upload_prompt_invalid")
            preflight.assert_not_called()
            logger.assert_not_called()
            self.assertFalse(main.jobs_lang)
            self.assertFalse(list(Path(main.UPLOAD_DIR).iterdir()))
            self.assertFalse(list(Path(main.LOG_DIR).iterdir()))

    def test_rejections_before_metadata_job_or_runtime_file(self):
        base = {"api_key": "test-key", "model": "test-model"}
        with isolated_app() as main, TestClient(main.app) as client, \
             mock.patch.object(main, "check_openai_model") as preflight, \
             mock.patch.object(main, "setup_run_logger") as logger:
            for data in (
                {"prompt_id": PRIVATE}, {"prompt_id": ""}, {"prompt_id": " "},
                {"prompt_id": PILOT, "editable_prompt": "<!--end_editable-->" + PRIVATE},
                {"prompt_id": PILOT, "editable_prompt": "x" * (MAX_EDITABLE_PROMPT_CHARS + 1)},
                {"editable_prompt": " " * (MAX_EDITABLE_PROMPT_CHARS + 1)},
                {"editable_prompt": "x\x00y"},
            ):
                with self.subTest(fields=list(data)):
                    response = client.post("/upload/", data={**base, **data},
                                           files={"file": ("file.docx", self.docx)})
                    self.assertEqual(response.status_code, 400, response.text)
                    self.assertEqual(response.json()["detail"]["code"], "upload_prompt_invalid")
                    self.assertNotIn(PRIVATE, response.text)
            for field in ("prompt_id", "editable_prompt"):
                response = client.post("/upload/", files=[
                    ("file", ("file.docx", self.docx)), ("api_key", (None, "test-key")),
                    ("model", (None, "test-model")), (field, (None, IAF)), (field, (None, PILOT)),
                ])
                self.assertEqual(response.status_code, 400, response.text)
                self.assertEqual(response.json()["detail"]["code"], "upload_prompt_invalid")
            with mock.patch.object(main, "_load_review_catalog", side_effect=ValueError(PRIVATE)):
                response = client.post("/upload/", data=base, files={"file": ("file.docx", self.docx)})
                self.assertEqual(response.status_code, 503)
                self.assertEqual(response.json()["detail"]["code"], "upload_unavailable")
                self.assertNotIn(PRIVATE, response.text)
            preflight.assert_not_called()
            logger.assert_not_called()
            self.assertFalse(main.jobs_lang)
            self.assertFalse(list(Path(main.UPLOAD_DIR).iterdir()))
            self.assertFalse(list(Path(main.RESULTS_DIR).iterdir()))
            self.assertFalse(list(Path(main.LOG_DIR).iterdir()))


if __name__ == "__main__":
    unittest.main()
