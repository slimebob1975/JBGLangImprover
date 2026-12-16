"""Footnote source offsets must remain exact, including boundary whitespace."""
import logging
import tempfile
import unittest
from pathlib import Path

from docx import Document
from lxml import etree

from app.src.JBGChangePlanner import ChangePlanner
from app.src.JBGDocumentStructureExtractor import DocumentStructureExtractor
from app.src.JBGDocxPackage import DocxPackage, W_NS
from app.src.JBGFootnoteText import iter_footnote_source_nodes
from app.src.JBGLangImprovSuggestorAI import SuggestedChange
from app.src.JBGSimpleMarkupRenderer import SimpleMarkupRenderer
from app.src.JBGTokenDiffEngine import TokenDiffEngine
from app.src.JBGTrackedChangesRenderer import TrackedChangesRenderer

W = f"{{{W_NS}}}"
NS = {"w": W_NS}
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
MODES = ("word", "span", "simple")


def append_run(paragraph, *children):
    run = etree.SubElement(paragraph, W + "r")
    for tag, text in children:
        node = etree.SubElement(run, W + tag)
        if text is not None:
            node.text = text
            node.set(XML_SPACE, "preserve")
    return run


def note(root, id_, paragraphs, *, mixed_reference=False):
    """Each paragraph is a list of runs, each run a list of (tag, text)."""
    footnote = etree.SubElement(root, W + "footnote")
    footnote.set(W + "id", str(id_))
    for index, runs in enumerate(paragraphs):
        paragraph = etree.SubElement(footnote, W + "p")
        if index == 0 and not mixed_reference:
            append_run(paragraph, ("footnoteRef", None), ("tab", None))
        for children in runs:
            append_run(paragraph, *children)
    return footnote


def text_runs(*texts):
    return [[("t", text)] for text in texts]


def projected_view(footnote, accept):
    """Simulate both revision views with the same w:t/hard-hyphen projection."""
    suppressed = W + ("del" if accept else "ins")
    parts = []
    for node in footnote.iter(W + "t", W + "delText", W + "noBreakHyphen"):
        if any(a.tag == suppressed for a in node.iterancestors()):
            continue
        if node.tag == W + "delText" and accept:
            continue
        parts.append("-" if node.tag == W + "noBreakHyphen" else (node.text or ""))
    return "".join(parts)


class FootnoteAnchorCoordinatesTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.logger = logging.getLogger("footnote-coordinate-tests")
        self.source = self.root / "source.docx"

    def make_source(self, build_notes):
        raw = self.root / "raw.docx"
        doc = Document()
        doc.add_paragraph("Hänvisning.")
        doc.save(raw)
        with DocxPackage(str(raw), self.logger) as package:
            tree = package.read_footnotes_tree(create_if_missing=True)
            build_notes(tree.getroot())
            package.write_footnotes_tree(tree)
            package.ensure_office_relationship("footnotes", "footnotes.xml")
            package.ensure_content_type_override(
                "/word/footnotes.xml",
                "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
            )
            package.save(str(self.source))
        return DocumentStructureExtractor(str(self.source), self.logger).extract()

    def plan(self, structure, old, new, *, id_="7", element_id="footnote_1"):
        proposal = SuggestedChange("footnote", element_id, id_, old, new, None, "exact")
        return ChangePlanner(structure, TokenDiffEngine(), self.logger).build_plans([proposal])

    def render(self, plans, mode):
        with DocxPackage(str(self.source), self.logger) as package:
            before = etree.tostring(package.read_footnotes_tree().getroot())
            renderer = (
                SimpleMarkupRenderer(package, self.logger) if mode == "simple"
                else TrackedChangesRenderer(package, self.logger, word_level_changes=mode == "word")
            )
            results = renderer.apply_plans(plans)
            after = package.read_footnotes_tree().getroot()
            return results, before, after

    def test_exact_projection_and_stable_element_ids(self):
        def build(root):
            note(root, -1, [text_runs("separator")])
            note(root, 0, [text_runs("separator")])
            note(root, 5, [text_runs(" \u00a0 ")])  # whitespace-only: still excluded
            note(root, 7, [[
                [("t", " \u00a0a")], [("noBreakHyphen", None)], [("t", "kassor  ")],
                [("tab", None)], [("br", None)], [("t", " fortsätter ")],
            ]])
            note(root, 9, [text_runs("  Första "), text_runs("andra.  ")])

        structure = self.make_source(build)
        notes = [e for e in structure["elements"] if e["type"] == "footnote"]
        expected = [("footnote_1", "7", " \u00a0a-kassor   fortsätter "),
                    ("footnote_2", "9", "  Första andra.  ")]
        self.assertEqual([(e["element_id"], e["footnote_id"], e["text"]) for e in notes], expected)
        with DocxPackage(str(self.source), self.logger) as package:
            tree = package.read_footnotes_tree()
            for e in notes:
                footnote = tree.xpath(f"//w:footnote[@w:id='{e['footnote_id']}']", namespaces=NS)[0]
                self.assertEqual("".join(t for _, t in iter_footnote_source_nodes(footnote)), e["text"])

    def test_leading_and_trailing_whitespace_and_reference_are_preserved(self):
        # Both whitespace layouts occur in Word: its own text run, or the
        # prefix of the same text run that contains the first edited word.
        original = " \u00a0Vi granskar ansökningar.  "
        changed = original.replace("ansökningar", "ärenden")
        for separate in (False, True):
            with self.subTest(separate=separate):
                runs = text_runs(" \u00a0", "Vi granskar ansökningar.  ") if separate else text_runs(original)
                structure = self.make_source(lambda root: note(root, 7, [runs]))
                plans = self.plan(structure, "ansökningar", "ärenden")
                self.assertEqual(len(plans), 1)
                self.assertEqual(plans[0].source_text, original)
                self.assertEqual(plans[0].anchor.start, original.index("ansökningar"))
                for mode in MODES:
                    with self.subTest(mode=mode):
                        results, _, root = self.render(plans, mode)
                        self.assertTrue(results[0].applied, results[0].message)
                        fn = root.find(W + "footnote")
                        self.assertEqual(len(list(fn.iter(W + "footnoteRef"))), 1)
                        self.assertEqual(len(list(fn.iter(W + "tab"))), 1)
                        if mode != "simple":
                            self.assertEqual(projected_view(fn, True), changed)
                            self.assertEqual(projected_view(fn, False), original)
                            self.assertFalse(fn.xpath(".//w:ins//w:footnoteRef | .//w:del//w:footnoteRef", namespaces=NS))
                        else:
                            text = "".join(fn.xpath(".//w:t/text()", namespaces=NS))
                            self.assertTrue(text.startswith(" \u00a0Vi granskar "))
                            self.assertTrue(text.endswith(".  "))
                            self.assertEqual(fn.xpath(".//w:r[w:rPr/w:color[@w:val='0000FF']]/w:t/text()", namespaces=NS), ["ärenden"])
                            self.assertEqual(fn.xpath(".//w:r[w:rPr/w:strike]/w:t/text()", namespaces=NS), ["ansökningar"])

    def test_two_changes_in_one_footnote_use_right_to_left_offsets(self):
        original = "  Vi kontrolerar underlaget och skriver sammanfatningen.  "
        expected = original.replace("kontrolerar", "kontrollerar").replace("sammanfatningen", "sammanfattningen")
        structure = self.make_source(lambda root: note(root, 7, [text_runs(original)]))
        proposals = [
            SuggestedChange("footnote", "footnote_1", "7", old, new, None, "exact")
            for old, new in (("kontrolerar", "kontrollerar"), ("sammanfatningen", "sammanfattningen"))
        ]
        plans = ChangePlanner(structure, TokenDiffEngine(), self.logger).build_plans(proposals)
        self.assertEqual(len(plans), 2)
        for mode in ("word", "span"):
            with self.subTest(mode=mode):
                results, _, root = self.render(plans, mode)
                self.assertTrue(all(r.applied for r in results), [r.message for r in results])
                self.assertEqual([r.plan.proposal_index for r in results], [2, 1])
                self.assertEqual(projected_view(root.find(W + "footnote"), True), expected)
                self.assertEqual(projected_view(root.find(W + "footnote"), False), original)

    def test_trimming_an_old_structure_still_fails_closed(self):
        # A stale/pre-8B structure must not be rescued by trimming the XML
        # or searching for the same old text at a different position.
        structure = self.make_source(lambda root: note(root, 7, [text_runs(" Ett beslut. ")]))
        for e in structure["elements"]:
            if e["type"] == "footnote":
                e["text"] = e["text"].strip()
        plans = self.plan(structure, "beslut", "avgörande")
        self.assertEqual(len(plans), 1)
        for mode in MODES:
            with self.subTest(mode=mode):
                results, before, root = self.render(plans, mode)
                self.assertFalse(results[0].applied)
                self.assertEqual(results[0].reason_code, "anchor_prefix_mismatch")
                self.assertEqual(etree.tostring(root), before)

    def test_changed_prefix_cannot_relocate_a_complete_unchanged_word(self):
        structure = self.make_source(lambda root: note(root, 7, [text_runs("  Ett beslut.")]))
        plans = self.plan(structure, "beslut", "avgörande")
        self.assertEqual(len(plans), 1)
        # Simulate another edit to the source before the target, preserving
        # the same old word. The full prefix check still rejects the plan.
        self.make_source(lambda root: note(root, 7, [text_runs(" Ett beslut.")]))
        for mode in MODES:
            with self.subTest(mode=mode):
                results, before, root = self.render(plans, mode)
                self.assertFalse(results[0].applied)
                self.assertEqual(results[0].reason_code, "anchor_prefix_mismatch")
                self.assertEqual(etree.tostring(root), before)

    def test_ambiguous_and_partial_footnote_anchors_still_rejected(self):
        structure = self.make_source(lambda root: note(root, 7, [text_runs("  Ett ord, ett ord.  ")]))
        for old in ("ord", "et"):
            with self.subTest(old=old):
                self.assertEqual(self.plan(structure, old, "text"), [])

    def test_leading_whitespace_does_not_allow_cross_paragraph_edit(self):
        structure = self.make_source(lambda root: note(
            root, 7, [text_runs(" Första stycket innehåller "), text_runs("andra texten.")]))
        plans = self.plan(structure, "innehåller andra", "avser annan")
        self.assertEqual(len(plans), 1)
        for mode in MODES:
            with self.subTest(mode=mode):
                results, before, root = self.render(plans, mode)
                self.assertFalse(results[0].applied)
                self.assertEqual(results[0].reason_code, "footnote_anchor_not_editable")
                self.assertEqual(etree.tostring(root), before)

    def test_mixed_footnote_marker_run_is_protected_in_all_modes(self):
        structure = self.make_source(lambda root: note(
            root, 7, [[[("footnoteRef", None), ("t", " Ett beslut.")]]],
            mixed_reference=True))
        plans = self.plan(structure, "beslut", "avgörande")
        self.assertEqual(len(plans), 1)
        for mode in MODES:
            with self.subTest(mode=mode):
                results, before, root = self.render(plans, mode)
                self.assertFalse(results[0].applied)
                self.assertEqual(results[0].reason_code, "unsafe_span_run_content")
                self.assertIn("footnoteRef", results[0].unsafe_span_elements)
                self.assertEqual(etree.tostring(root), before)

    def test_opaque_footnote_run_between_editable_words_is_protected(self):
        # All renderers must reject even invisible special nodes that fall
        # between the first and last text run of an otherwise valid anchor.
        for opaque in ("footnoteRef", "lastRenderedPageBreak"):
            with self.subTest(opaque=opaque):
                structure = self.make_source(lambda root: note(root, 7, [[
                    [("t", "  Ett ")], [(opaque, None)], [("t", "beslut.")],
                ]]))
                plans = self.plan(structure, "Ett beslut", "Ett avgörande")
                self.assertEqual(len(plans), 1)
                for mode in MODES:
                    with self.subTest(mode=mode):
                        results, before, root = self.render(plans, mode)
                        self.assertFalse(results[0].applied)
                        self.assertEqual(results[0].reason_code, "unsafe_span_run_content")
                        self.assertEqual(results[0].unsafe_span_elements, (opaque,))
                        self.assertEqual(etree.tostring(root), before)


if __name__ == "__main__":
    unittest.main()
