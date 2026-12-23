import inspect
import unittest
from html.parser import HTMLParser
from tests.runtime_isolation import ROOT, isolated_app

try:
    import fastapi  # noqa: F401
    HAS_FASTAPI = True
except ImportError:  # pragma: no cover - beror på miljön
    HAS_FASTAPI = False


class _Inputs(HTMLParser):
    def __init__(self):
        super().__init__()
        self.inputs = {}

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        if tag == "input" and attrs.get("id"):
            self.inputs[attrs["id"]] = attrs


class GuiDefaultsTests(unittest.TestCase):
    """Standardvalen i formuläret är beslut; de ska inte ändras av misstag."""

    def setUp(self):
        parser = _Inputs()
        parser.feed((ROOT / "templates" / "index.html").read_text(encoding="utf-8"))
        self.inputs = parser.inputs

    def checked(self, element_id):
        return "checked" in self.inputs[element_id]

    def test_tracked_changes_is_the_default_result_mode(self):
        self.assertTrue(self.checked("trackedChanges"))
        self.assertFalse(self.checked("simpleMarking"))

    def test_optional_features_are_off_by_default(self):
        for element_id in ("globalReview", "computeLix", "includeAboutSection"):
            with self.subTest(element_id=element_id):
                self.assertFalse(self.checked(element_id))

    def test_word_level_is_always_on_in_the_user_interface(self):
        self.assertNotIn("wordLevelChanges", self.inputs)
        script = (ROOT / "static" / "javascript" / "script.js").read_text(encoding="utf-8")
        self.assertNotIn("wordLevelChanges", script)
        self.assertNotIn('formData.append("word_level_changes"', script)

    def test_edit_level_defaults(self):
        slider = self.inputs["editLevel"]
        self.assertEqual(slider["type"], "range")
        self.assertEqual((slider["min"], slider["max"], slider["step"], slider["value"]),
                         ("1", "100", "1", "70"))
        self.assertIn("disabled", slider)  # Aktiveras när /config har laddats
        self.assertEqual(slider["aria-describedby"].split(), ["editLevelDescription"])
        script = (ROOT / "static" / "javascript" / "script.js").read_text(encoding="utf-8")
        self.assertEqual(script.count('formData.append("edit_level"'), 1)
        self.assertIn("editLevelConfig.profiles.find", script)
        self.assertIn('"editLevel", "temperature"', script)

    def test_prompt_selector_and_native_dialogs_are_wired_without_old_textarea(self):
        html = (ROOT / "templates" / "index.html").read_text(encoding="utf-8")
        script = (ROOT / "static" / "javascript" / "script.js").read_text(encoding="utf-8")
        editor = (ROOT / "static" / "javascript" / "prompt-editor.js").read_text(encoding="utf-8")
        css = (ROOT / "static" / "styles" / "styles.css").read_text(encoding="utf-8")
        form, after_form = html.split("</form>", 1)
        self.assertIn('for="promptVariant"', form)
        self.assertIn('id="promptVariant" disabled', form)
        self.assertIn('id="editPromptButton"', form)
        self.assertIn('type="submit" disabled', form)
        self.assertNotIn("<textarea", form)
        self.assertNotIn('editablePrompt', html)
        self.assertNotIn("submit_old", script)
        self.assertEqual(script.count('formData.append("prompt_id"'), 1)
        self.assertIn('formData.append("expected_prompt_version"', script)
        self.assertIn('formData.append("expected_prompt_policy_version"', script)
        self.assertLess(html.index("/static/javascript/prompt-editor.js"), html.index("/static/javascript/script.js"))
        for dialog_id, title_id, description_id in (
                ("promptEditorDialog", "promptEditorTitle", "promptEditorBase"),
                ("promptSwitchDialog", "promptSwitchTitle", "promptSwitchMessage"),
                ("promptLibraryConfirmDialog", "promptLibraryConfirmTitle", "promptLibraryConfirmMessage")):
            import re
            start = re.search(fr'<dialog id="{dialog_id}"[^>]*>', after_form)
            self.assertIsNotNone(start)
            self.assertNotRegex(start.group(0), r'\bopen\b')
            self.assertIn(f'aria-labelledby="{title_id}"', start.group(0))
            self.assertIn(f'aria-describedby="{description_id}"', start.group(0))
        self.assertIn('for="promptEditorText"', after_form)
        self.assertIn(".prompt-dialog:not([open])", css)
        self.assertIn(".prompt-dialog::backdrop", css)
        self.assertIn("max-height: calc(100dvh - 24px)", css)
        self.assertIn("overflow: auto;", css)
        self.assertIn("showModal()", editor)
        self.assertIn('addEventListener("cancel"', editor)
        self.assertNotIn("innerHTML", editor)
        for storage in ("localStorage", "sessionStorage", "indexedDB"):
            self.assertNotIn(storage, editor)

    def test_personal_prompt_library_is_explicit_local_and_outside_upload_form(self):
        html = (ROOT / "templates" / "index.html").read_text(encoding="utf-8")
        library = (ROOT / "static" / "javascript" / "prompt-library.js").read_text(encoding="utf-8")
        script = (ROOT / "static" / "javascript" / "script.js").read_text(encoding="utf-8")
        css = (ROOT / "static" / "styles" / "styles.css").read_text(encoding="utf-8")
        form, after_form = html.split("</form>", 1)
        self.assertLess(html.index("/static/javascript/prompt-library.js"),
                        html.index("/static/javascript/prompt-editor.js"))
        for control in ("promptSavedSelect", "promptSavedName", "promptSavedLoad",
                        "promptSavedDelete", "promptSavedSave", "promptSavedUpdate",
                        "promptSavedImport", "promptSavedExport", "promptSavedFile"):
            with self.subTest(control=control):
                self.assertNotIn(f'id="{control}"', form)
                self.assertIn(f'id="{control}"', after_form)
                self.assertNotIn(control, script)
        self.assertIn('id="promptLibraryPanel"', after_form)
        self.assertIn('id="promptLibraryStatus" role="status"', after_form)
        self.assertIn("klarsprakshjalpen.saved-prompts.v1", library)
        self.assertEqual(library.count("localStorage.setItem("), 1)
        for forbidden in ("innerHTML", "sessionStorage", "indexedDB", "fetch(", "FormData", "localStorage.clear("):
            with self.subTest(forbidden=forbidden):
                self.assertNotIn(forbidden, library)
        self.assertIn("width: min(720px, calc(100% - 48px))", css)

    def test_personal_prompt_library_layout_and_name_popup(self):
        html = (ROOT / "templates" / "index.html").read_text(encoding="utf-8")
        editor = html.split('<dialog id="promptEditorDialog"', 1)[1].split("</dialog>", 1)[0]
        library = editor.split('<details id="promptLibraryPanel"', 1)[1].split("</details>", 1)[0]
        for control in ("promptSavedSelect", "promptSavedLoad", "promptSavedDelete",
                        "promptSavedImport", "promptSavedExport"):
            self.assertIn(f'id="{control}"', library)
        for control in ("promptSavedName", "promptSavedSave", "promptSavedUpdate", "promptNewName"):
            self.assertNotIn(f'id="{control}"', library)
        controls = ("promptEditorText", "promptSavedName", "promptEditorReset",
                    "promptSavedSave", "promptSavedUpdate", "promptEditorCancel", "promptEditorApply")
        positions = [editor.index(f'id="{control}"') for control in controls]
        self.assertEqual(positions, sorted(positions))
        self.assertIn('<span id="promptSavedName">Ej sparad</span>', editor)
        self.assertNotIn('id="promptNewName"', editor)
        confirmation = html.split('<dialog id="promptLibraryConfirmDialog"', 1)[1].split("</dialog>", 1)[0]
        self.assertIn('id="promptLibraryNameEntry" hidden', confirmation)
        self.assertIn('for="promptNewName"', confirmation)
        self.assertIn('id="promptNewName" type="text"', confirmation)
        self.assertIn('id="promptLibraryNameError" role="status"', confirmation)

    def test_edit_level_compact_tooltip(self):
        html = (ROOT / "templates" / "index.html").read_text(encoding="utf-8")
        script = (ROOT / "static" / "javascript" / "script.js").read_text(encoding="utf-8")
        css = (ROOT / "static" / "styles" / "styles.css").read_text(encoding="utf-8")
        self.assertIn('role="tooltip" id="editLevelTooltip"', html)
        self.assertIn('id="editLevelTooltipValue"', html)
        self.assertIn('id="editLevelDescription"', html)
        for removed_id in ("editLevelHelp", "editLevelScope"):
            with self.subTest(removed_id=removed_id):
                self.assertNotIn(removed_id, html)
                self.assertNotIn(removed_id, css)
                self.assertNotIn(removed_id, script)
        self.assertIn('description.textContent = text;', script)
        self.assertIn('display.textContent = name;', script)
        self.assertIn('slider.setAttribute("aria-valuetext", tooltipValue.textContent)', script)
        self.assertIn(':focus-within .edit-level-tooltip', css)
        self.assertIn(':hover .edit-level-tooltip', css)
        self.assertIn('event.key === "Escape"', script)

    def test_processing_overlay_is_hidden_and_out_of_flow(self):
        html = (ROOT / "templates" / "index.html").read_text(encoding="utf-8")
        css = (ROOT / "static" / "styles" / "styles.css").read_text(encoding="utf-8")
        self.assertIn('id="spinner-container" hidden', html)
        self.assertIn('id="processingElapsed"', html)
        self.assertIn('role="status" id="processingStatus"', html)
        self.assertRegex(css, r"#spinner-container\s*\{\s*position: absolute;\s*inset: 0;")
        self.assertIn("#spinner-container[hidden]", css)
        self.assertIn("prefers-reduced-motion: reduce", css)

    def test_processing_overlay_lifecycle(self):
        script = (ROOT / "static" / "javascript" / "script.js").read_text(encoding="utf-8")
        self.assertIn("const restoreRejectedUpload = lockUI();\n    startProcessing();", script)
        self.assertIn("await pollForResult(job_id, original_filename);", script)
        self.assertEqual(script.count("} finally {\n        stopProcessing();"), 1)
        self.assertIn("clearInterval(processingTimer)", script)
        self.assertIn('form.setAttribute("aria-busy", "true")', script)
        self.assertIn('removeAttribute("aria-busy")', script)

    def test_review_details_are_hidden_initially_and_use_text_only(self):
        html = (ROOT / "templates" / "index.html").read_text(encoding="utf-8")
        script = (ROOT / "static" / "javascript" / "script.js").read_text(encoding="utf-8")
        import re
        dialog = re.search(r'<dialog id="reviewDetails"[^>]*>', html)
        self.assertIsNotNone(dialog)
        self.assertNotRegex(dialog.group(0), r'\bopen\b')
        self.assertIn('aria-labelledby="reviewDetailsTitle"', dialog.group(0))
        self.assertIn('aria-describedby="reviewDetailsMessage"', dialog.group(0))
        self.assertIn('<form method="dialog" class="review-details-actions">', html)
        self.assertIn('<button type="submit" autofocus>Stäng</button>', html)
        css = (ROOT / "static" / "styles" / "styles.css").read_text(encoding="utf-8")
        self.assertIn('#reviewDetails:not([open])', css)
        self.assertIn('#reviewDetails::backdrop', css)
        show = script.split("function showReviewDetails(", 1)[1].split("let processingTimer", 1)[0]
        self.assertIn("item.textContent = text;", show)
        self.assertNotIn("innerHTML", show)
        self.assertIn('showReviewDetails(data.review_details, "failed", {message: data.status})', script)
        self.assertIn('if (outcome === "complete" && !downloadFailed) return;', show)
        self.assertIn('panel.showModal()', show)
        self.assertIn('if (reviewDialog.open) reviewDialog.close();', script)
        self.assertIn('showReviewDetails(details, outcome, {downloadFailed: true});', script)
        self.assertIn('currentResult = {jobId, originalFilename, outcome: data.outcome, details: data.review_details};', script)
        self.assertIn('await downloadCurrentResult();', script)
        self.assertIn('response.headers.get("X-JBG-Review-Outcome") !== outcome', script)

    def test_completed_result_uses_non_submit_button_and_page_memory_only(self):
        html = (ROOT / "templates" / "index.html").read_text(encoding="utf-8")
        script = (ROOT / "static" / "javascript" / "script.js").read_text(encoding="utf-8")
        self.assertIn('<button id="button" name="button" type="submit"', html)
        self.assertIn('let currentResult = null;', script)
        self.assertIn('let downloadInProgress = false;', script)
        self.assertIn('if (reviewStarted) return;', script)
        self.assertIn('if (!currentResult || downloadInProgress) return;', script)
        self.assertIn('button.type = "button";', script)
        self.assertIn('markResultUnavailable();', script)
        # No job ID/document persistence or POST in the manual download path.
        repeat = script.split("async function downloadCurrentResult()", 1)[1].split(
            "// Poll sequentially", 1)[0]
        for forbidden in ("localStorage", "sessionStorage", "indexedDB", "/upload/", "FormData"):
            with self.subTest(forbidden=forbidden):
                self.assertNotIn(forbidden, repeat)
        self.assertIn('await downloadResult(jobId, originalFilename, outcome, details)', repeat)
        self.assertIn('delivery === "downloaded" ? "Ladda ner igen" : "Försök ladda ner igen"', repeat)

    def test_preflight_messages_match_backend_and_only_known_rejections_unlock(self):
        import json
        import re
        from app.src.JBGOpenAIPreflight import FAILURES
        script = (ROOT / "static" / "javascript" / "script.js").read_text(encoding="utf-8")
        block = script.split("const uploadRejectionMessages = {", 1)[1].split("};", 1)[0]
        messages = {key: tuple(json.loads(value)) for key, value in
                    re.findall(r"^\s+(\w+): (\[.*?\]),$", block, re.M)}
        self.assertEqual(messages, FAILURES)
        self.assertIn("Object.hasOwn(uploadRejectionMessages, code)", script)
        self.assertIn("status === response.status ? message", script)
        self.assertIn("if (message) {\n                reviewStarted = false;\n                restoreRejectedUpload();", script)
        self.assertIn("previous.forEach(([el, disabled]) => { el.disabled = disabled; })", script)
        self.assertIn('status.textContent = message;', script)

    def test_python_renderer_defaults_to_word_level(self):
        from app.src.JBGTrackedChangesRenderer import TrackedChangesRenderer
        from app.src.JBGLanguageImprover import JBGLanguageImprover
        self.assertTrue(inspect.signature(TrackedChangesRenderer).parameters["word_level_changes"].default)
        self.assertTrue(inspect.signature(JBGLanguageImprover).parameters["word_level_changes"].default)

    @unittest.skipUnless(HAS_FASTAPI, "fastapi saknas i miljön")
    def test_server_defaults_match_the_form(self):
        with isolated_app() as main:
            defaults = {name: p.default.default for name, p in inspect.signature(main.upload_file).parameters.items()
                        if hasattr(p.default, "default")}
            self.assertEqual(defaults["docx_mode"], "tracked")
            self.assertIsNone(defaults["edit_level"])
            self.assertNotIn("word_level_changes", defaults)
            self.assertNotIn("word_level_changes", inspect.signature(main.upload_file).parameters)

            self.assertEqual((defaults["global_review"], defaults["compute_lix"], defaults["include_about_section"]),
                             (False, False, False))


if __name__ == "__main__":
    unittest.main()
