"""The opt-in comparison script is tested without any real model calls."""
import contextlib
import io
import json
from pathlib import Path
import tempfile
import unittest
from unittest import mock

from docx import Document

from scripts import compare_prompt_variants as tool
from tests.runtime_isolation import safe_test_defaults


class PromptComparisonToolTests(unittest.TestCase):
    def setUp(self):
        # Some isolated runners put the OS temporary directory inside the
        # checkout. The real tool forbids output inside it.
        temp_root = Path(tempfile.gettempdir()).resolve()
        tmp = tempfile.TemporaryDirectory(dir=tool.ROOT.parent if temp_root.is_relative_to(tool.ROOT) else None)
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name).resolve()
        self.documents = []
        for i in range(3):
            path = self.root / f"document-{i}.docx"
            doc = Document()
            doc.add_paragraph(f"Testdokument {i}.")
            doc.save(path)
            self.documents.append(path)
        self.output = self.root / "output"
        self.args = [arg for path in self.documents for arg in ("--document", str(path))]
        self.args += ["--output-dir", str(self.output), "--model", "mock-model"]

    def test_dry_run_and_explicit_consent(self):
        with safe_test_defaults(), mock.patch.object(tool, "check_openai_model") as preflight, \
             mock.patch.object(tool, "run_plan") as run, contextlib.redirect_stdout(io.StringIO()) as stdout:
            self.assertEqual(tool.main(self.args), 0)
            self.assertIn("Dry run", stdout.getvalue())
            self.assertFalse(self.output.exists())
            with contextlib.redirect_stderr(io.StringIO()), self.assertRaises(SystemExit):
                tool.main(self.args + ["--run"])
            preflight.assert_not_called()
            run.assert_not_called()

    def test_plan_has_all_matched_variants_replicates_and_fingerprints(self):
        hashes = tool.validate_inputs(self.documents, self.output)
        choices = tool.variants(70)
        plan = tool.build_plan(hashes, choices, model="mock-model", level=70,
                               temperature=0, repeats=2, mode="tracked")
        self.assertEqual(len(plan["runs"]), 18)
        self.assertEqual(len({p["system_prompt_sha256"] for p in plan["policies"].values()}), 3)
        for document in (1, 2, 3):
            for repeat in (1, 2):
                rows = [r for r in plan["runs"] if r["document"] == document and r["repeat"] == repeat]
                self.assertEqual({r["variant"] for r in rows}, set(plan["policies"]))
                self.assertTrue(all(r["source_sha256"] == hashes[document - 1] for r in rows))
        self.assertFalse(self.output.exists())
        self.assertNotIn(str(self.root), json.dumps(plan))

    def test_reject_duplicate_documents_and_existing_output(self):
        with self.assertRaises(ValueError):
            tool.validate_inputs([self.documents[0]] * 3, self.output)
        self.output.mkdir()
        with self.assertRaises(ValueError):
            tool.validate_inputs(self.documents, self.output)

    def test_preflight_failure_starts_no_reviews(self):
        with safe_test_defaults(), mock.patch.dict(tool.os.environ, {"OPENAI_API_KEY": "test-key"}), \
             mock.patch.object(tool, "check_openai_model", return_value="openai_key_rejected") as preflight, \
             mock.patch.object(tool, "run_plan") as run, contextlib.redirect_stdout(io.StringIO()) as stdout:
            self.assertEqual(tool.main(self.args + ["--run", "--confirm-non-sensitive"]), 1)
            preflight.assert_awaited_once_with("test-key", "mock-model")
            run.assert_not_called()
            self.assertFalse(self.output.exists())
            self.assertNotIn("test-key", stdout.getvalue())

    def test_incomplete_run_keeps_manifest_and_stops_before_next_call(self):
        choices = tool.variants(70)
        plan = tool.build_plan(tool.validate_inputs(self.documents, self.output), choices,
                               model="mock-model", level=70, temperature=0, repeats=2, mode="tracked")
        with safe_test_defaults(), mock.patch.object(tool, "run_case", return_value={"status": "partial"}) as run, \
             contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(tool.run_plan(plan, self.documents, choices, "test-key", self.output), 1)
        run.assert_called_once()
        data = json.loads((self.output / "comparison.json").read_text(encoding="utf-8"))
        self.assertEqual(data["runs"][0]["status"], "partial")
        self.assertTrue(all(row["status"] == "pending" for row in data["runs"][1:]))
        self.assertNotIn("test-key", json.dumps(data))

    def test_real_pipeline_with_frozen_empty_response_keeps_original(self):
        from tests.test_prompt_variant_release import fake_client, local_module

        choices = tool.variants(70)
        plan = tool.build_plan(tool.validate_inputs(self.documents, self.output), choices,
                               model="mock-model", level=70, temperature=0, repeats=2, mode="tracked")
        row = plan["runs"][0]
        before = self.documents[0].read_bytes()
        client, create = fake_client([])
        with safe_test_defaults(), mock.patch.object(local_module, "create_openai_client", return_value=client):
            result = tool.run_case(self.documents[0], row, choices[0], plan["settings"], "test-key", self.output)
        create.assert_called_once()
        self.assertEqual(result["status"], "complete")
        self.assertEqual(self.documents[0].read_bytes(), before)
        self.assertEqual({p.name for p in self.output.iterdir()}, {"result.docx", "summary.json"})
        summary = json.loads((self.output / "summary.json").read_text(encoding="utf-8"))
        self.assertEqual(summary["comparison_result_status"], "complete")
        self.assertNotIn("test-key", json.dumps(summary))
        self.assertNotIn("Testdokument", json.dumps(summary))


if __name__ == "__main__":
    unittest.main()
