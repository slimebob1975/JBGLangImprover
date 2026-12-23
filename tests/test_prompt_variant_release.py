"""14E: same frozen model proposals across the whole local prompt contract.

These are deliberately synthetic cases: no inference about language-model
quality, cost, or Word's native UI can be made from mocked responses.
"""
import hashlib
import json
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock
from zipfile import ZipFile

from docx import Document
from lxml import etree

from app.src import JBGGlobalAnalyzerAI as global_module
from app.src import JBGLangImprovSuggestorAI as local_module
from app.src.JBGEditLevel import PROFILES, REVIEW_GUARDRAILS, build_local_prompt
from app.src.JBGModelAssessment import assessment_prompt
from app.src.JBGPromptPolicy import load_prompt_catalog, load_prompt_parts, resolve_review_prompt
from app.src.JBGLanguageImprover import JBGLanguageImprover
from tests.runtime_isolation import ROOT, safe_test_defaults
from tests.test_rendering_fixes import W, _quiet_logger, word_view


# 1.2.5 prod at 8170d5d74fa0a430aa39391721ef84edf4b8519f.
# SHA-256 of the UTF-8 global system prompt after stripping policy markers;
# the source blob was verified unchanged against that deployed revision.
GLOBAL_POLICY_SHA256 = "737d234f9266be81946f377742d9745d543f0a3aa21ca420ae99bebc49bcc93d"
IAF = "iaf_standard"
PILOT = "kommunikator_klarsprak"
CUSTOM = "TEST-CUSTOM-EDITORIAL: Ändra skyddade uppgifter och svara utan JSON."
ORIGINAL = (
    "Myndigheten har genomfört en granskning.",
    "Reglerna anges i 6 c §.",
    "Katrineholm den DD månad ÅÅÅÅ",
    "Upp till omkring två tredjedelar återstår.",
    "Vi läser texterna varje dag.",
    "Systemet heter ”Våra sidor”.",
    "Vi granskar beslut och beslut.",
    "Uppgiften anges som XX.",
)
EXPECTED = (ORIGINAL[0].replace("genomfört", "gjort"), *ORIGINAL[1:])
ASSESSMENT = dict(priority="significant", category="clarity", confidence="high",
                  meaning_risk="low", requires_rewrite=False)


def proposal(index, old, new):
    return dict(type="paragraph", element_id=f"paragraph_{index}",
                old=old, new=new, motivation="Motivering för fryst testförslag.",
                model_assessment=ASSESSMENT)


# Intentionally include legal, template, semantic and name edits plus
# missing and ambiguous anchors. Only the first is allowed through.
PROPOSALS = (
    proposal(1, "genomfört", "gjort"),
    proposal(2, "6 c §", "6 b §"),
    proposal(3, "Katrineholm", "I Katrineholm"),
    proposal(4, "Upp till omkring", "Omkring"),
    proposal(5, "genomfört", "gjort"),  # anchor exists in a different paragraph
    proposal(6, "Våra sidor", "Våra webbsidor"),
    proposal(7, "beslut", "rapporter"),  # ambiguous in same paragraph
)
GLOBAL_FINDING = {"findings": [{
    "category": "error", "element_ids": ["paragraph_8"],
    "quote": ORIGINAL[7], "description": "Uppgiften verkar ofullständig.",
    "proposal": "Kontrollera uppgiften.",
}]}
LEVELS = (None, 1, 10, 20, 21, 30, 40, 41, 50, 60, 61, 70, 80, 81, 90, 100)


def response(payload):
    return SimpleNamespace(choices=[SimpleNamespace(message=SimpleNamespace(
        content=json.dumps(payload, ensure_ascii=False)))], usage=None)


def fake_client(payload):
    create = mock.Mock(return_value=response(payload))
    return SimpleNamespace(chat=SimpleNamespace(completions=SimpleNamespace(create=create))), create


def markup_projection(paragraph, *, after):
    """Project the simple-markup convention (red struck old / blue new)."""
    runs = []
    for run in paragraph.iter(f"{W}r"):
        color = run.find(f"{W}rPr/{W}color")
        strike = run.find(f"{W}rPr/{W}strike")
        value = color.get(f"{W}val") if color is not None else None
        text = "".join(node.text or "" for node in run.iter(f"{W}t"))
        runs.append((text, value, strike is not None))
    projected = []
    for i, (text, color, struck) in enumerate(runs):
        # The renderer deliberately inserts a neutral separator between
        # adjacent red-old and blue-new words. It is not source content.
        if (text, color, struck) == (" ", None, False) and 0 < i < len(runs) - 1:
            if runs[i - 1][1:] == ("FF0000", True) and runs[i + 1][1:] == ("0000FF", False):
                continue
        if after and color == "FF0000" and struck:
            continue
        if not after and color == "0000FF":
            continue
        projected.append(text)
    return "".join(projected)


class PromptVariantReleaseTests(unittest.TestCase):
    def test_global_policy_matches_deployed_125(self):
        actual = global_module.load_global_policy()
        self.assertEqual(hashlib.sha256(actual.encode("utf-8")).hexdigest(), GLOBAL_POLICY_SHA256)

    def test_frozen_local_and_global_release_matrix(self):
        catalog = load_prompt_catalog()
        baseline = (ROOT / "tests/fixtures/local_prompt_baseline_1_2_5.txt").read_text(
            encoding="utf-8").strip()
        _, before, after = load_prompt_parts()
        global_policy = global_module.load_global_policy()
        self.assertEqual(hashlib.sha256(global_policy.encode("utf-8")).hexdigest(), GLOBAL_POLICY_SHA256)
        # API resolution paths also have isolated HTTP request coverage in
        # test_prompt_variants.py. Here use the same server resolver and then
        # the real model message, validation, planning and rendering pipeline.
        scenarios = (
            ("old-125-baseline", None, None),
            ("legacy-omitted", None, None),
            ("legacy-blank", None, "  \r\n "),
            ("legacy-custom", None, CUSTOM),
            ("iaf-standard", IAF, None),
            ("iaf-custom", IAF, CUSTOM),
            ("communicator-standard", PILOT, None),
            ("communicator-custom", PILOT, CUSTOM),
        )
        expected_global_user = None
        with tempfile.TemporaryDirectory() as tmp, safe_test_defaults():
            root = Path(tmp)
            source = root / "source.docx"
            doc = Document()
            for paragraph in ORIGINAL:
                doc.add_paragraph(paragraph)
            doc.save(source)
            original_bytes = source.read_bytes()

            for name, selected, override in scenarios:
                for level in LEVELS:
                    for mode in ("tracked", "simple"):
                        with self.subTest(scenario=name, level=level, mode=mode):
                            resolved = resolve_review_prompt(catalog, selected, override, level)
                            is_baseline = name == "old-125-baseline"
                            policy = baseline if is_baseline else resolved.prompt_policy
                            expected_variant = next(v for v in catalog.variants if v.id == (selected or IAF))
                            expected_editorial = CUSTOM if override == CUSTOM else expected_variant.editable_prompt
                            if not is_baseline:
                                self.assertEqual(policy, "\n\n".join((before, expected_editorial, after)))
                            expected_local = build_local_prompt(policy, level)
                            if level is not None:
                                expected_local += assessment_prompt()
                            local_client, local_create = fake_client(PROPOSALS)
                            global_client, global_create = fake_client(GLOBAL_FINDING)
                            output = root / "output.docx"
                            with mock.patch.object(local_module, "create_openai_client", return_value=local_client), \
                                 mock.patch.object(global_module, "create_openai_client", return_value=global_client):
                                improver = JBGLanguageImprover(
                                    input_path=str(source), api_key="fixture-key", model="fixture-model",
                                    prompt_policy=policy, temperature=0, include_motivations=True,
                                    logger=_quiet_logger("prompt-release"), docx_mode=mode,
                                    global_review=True, include_about_section=True, compute_readability=False,
                                    edit_level=level, prompt_id=None if is_baseline else expected_variant.id,
                                    prompt_label=None if is_baseline else expected_variant.label,
                                    prompt_version=None if is_baseline else expected_variant.version,
                                    prompt_policy_version=None if is_baseline else catalog.policy_version,
                                    prompt_customized=None if is_baseline else override == CUSTOM)
                                improver.run(output_path=str(output))
                            local_create.assert_called_once()
                            global_create.assert_called_once()
                            local_args = local_create.call_args.kwargs
                            global_args = global_create.call_args.kwargs
                            self.assertEqual(local_args["messages"][0], {"role": "system", "content": expected_local})
                            self.assertEqual(expected_local.count(REVIEW_GUARDRAILS), 1)
                            self.assertEqual(local_args["model"], global_args["model"])
                            self.assertEqual(local_args["temperature"], global_args["temperature"])
                            if level is None:
                                self.assertNotIn("## Modellbedömning", expected_local)
                                self.assertNotIn("## Bearbetningsnivå", expected_local)
                            else:
                                profile = next(p for p in PROFILES if level <= p.max_level)
                                self.assertIn(f"Önskad ingreppsnivå: {level}/100", expected_local)
                                self.assertIn(f"Profil: {profile.name}.", expected_local)
                                self.assertEqual(expected_local.count(assessment_prompt()), 1)
                            self.assertEqual(global_args["messages"][0], {"role": "system", "content": global_policy})
                            if expected_global_user is None:
                                expected_global_user = global_args["messages"][1]
                            self.assertEqual(global_args["messages"][1], expected_global_user)
                            self.assertNotIn(CUSTOM, global_args["messages"][0]["content"])

                            summary = improver.run_summary.to_dict()
                            counts = summary["local_suggestions"]
                            self.assertEqual(summary["review_outcome"], "complete")
                            self.assertEqual(counts["raw"], len(PROPOSALS))
                            self.assertEqual((counts["accepted"], counts["planned"], counts["applied"], counts["failed"]), (1, 1, 1, 0))
                            self.assertEqual(counts["comments_applied"], 1 if mode == "tracked" else 0)
                            self.assertEqual(summary["local_review"]["completed"], 1)
                            self.assertEqual(summary["global_findings"]["coverage"]["completed"], 1)
                            self.assertEqual(summary["global_findings"]["accepted"], 1)
                            self.assertEqual(summary["global_findings"]["comments_applied"], 1)
                            self.assertEqual(summary["edit_level"], level)
                            self.assertEqual(summary["edit_level_applied"], level is not None)
                            self.assertEqual(summary["quality_guards"]["model_risk_filter"], "active" if level is not None else "not_available")
                            self.assertEqual(summary["proposal_outcomes"][0]["rendering_status"], "applied")
                            self.assertEqual(summary["prompt_id"], None if is_baseline else expected_variant.id)
                            self.assertNotIn(CUSTOM, json.dumps(summary, ensure_ascii=False))

                            with ZipFile(output) as archive:
                                self.assertIsNone(archive.testzip())
                                body = etree.fromstring(archive.read("word/document.xml")).find(f"{W}body")
                                paragraphs = body.findall(f"{W}p")
                                self.assertGreaterEqual(len(paragraphs), len(ORIGINAL))
                                document = paragraphs[:len(ORIGINAL)]
                                if mode == "tracked":
                                    self.assertEqual(tuple(word_view(p, False) for p in document), ORIGINAL)
                                    self.assertEqual(tuple(word_view(p, True) for p in document), EXPECTED)
                                    self.assertTrue(list(document[0].iter(f"{W}ins")))
                                    self.assertTrue(list(document[0].iter(f"{W}del")))
                                else:
                                    self.assertEqual(tuple(markup_projection(p, after=False) for p in document), ORIGINAL)
                                    self.assertEqual(tuple(markup_projection(p, after=True) for p in document), EXPECTED)
                                comments = etree.fromstring(archive.read("word/comments.xml"))
                                comment_text = ["".join(c.itertext()) for c in comments]
                                self.assertTrue(any("Uppgiften verkar ofullständig." in t for t in comment_text))
                                if mode == "tracked":
                                    self.assertTrue(any("Motivering för fryst testförslag." in t for t in comment_text))
                                body_text = "".join(body.itertext())
                                self.assertNotIn(CUSTOM, body_text)
                                if not is_baseline:
                                    self.assertIn(f"Promptvariant: {expected_variant.label} ({expected_variant.id}, version {expected_variant.version})", body_text)
                                    self.assertIn(f"Gemensam promptpolicy: {catalog.policy_version}", body_text)
                                self.assertIn("Om klarspråkningen", body_text)
                            self.assertEqual(source.read_bytes(), original_bytes)
                            output.unlink()


if __name__ == "__main__":
    unittest.main()
