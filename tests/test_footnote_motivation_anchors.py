"""Production footnote motivations: prove reference identity or skip only comment."""
from copy import deepcopy
from dataclasses import replace
import logging
from pathlib import Path
import tempfile
import unittest
from unittest import mock

from lxml import etree

from app.src.JBGAboutSectionRenderer import ABOUT_BOOKMARK_NAME
from app.src.JBGCommentsRenderer import CommentsRenderer
from app.src.JBGDocxPackage import DocxPackage, OD_REL_NS, REL_NS
from app.src.JBGFootnoteCommentAnchor import DOCUMENT, FOOTNOTES, PARAGRAPH, REFERENCE
from scripts.footnote_comment_probe import EDGE_FILE, NOTES, NS, W, make_source, render_changes, generate
from tests.test_footnote_comment_probe import tree, without_new_comment_anchors

LOG = logging.getLogger(__name__)
COMMENT_PART = "word/comments.xml"
MARKER_TAGS = ("commentRangeStart", "commentRangeEnd", "commentReference")


def locate(root, note_id="7"):
    return root.xpath(".//w:footnoteReference[@w:id=$id]", namespaces=NS, id=note_id)[0]


def wrap(node, tag):
    parent = node.getparent()
    index = parent.index(node)
    wrapper = etree.Element(W + tag)
    parent.insert(index, wrapper)
    wrapper.append(node)
    return wrapper


def run_content(parent, tag, **attrs):
    run = etree.SubElement(parent, W + "r")
    child = etree.SubElement(run, W + tag)
    for name, value in attrs.items():
        child.set(W + name, value)
    return child


def stable_table(paragraph):
    parent = paragraph.getparent()
    table = etree.Element(W + "tbl")
    parent.insert(parent.index(paragraph), table)
    row = etree.SubElement(table, W + "tr")
    cell = etree.SubElement(row, W + "tc")
    cell.append(paragraph)
    return row, cell


class FootnoteMotivationAnchorTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        source = self.root / "source.docx"
        self.revised = self.root / "revisions.docx"
        make_source(self.root / "raw.docx", source)
        self.results = render_changes(source, self.revised)
        self.footnote = next(r for r in self.results if r.plan.target.footnote_id == "7")
        self.other = next(r for r in self.results if r.plan.target.footnote_id == "19")

    @staticmethod
    def snapshot(pkg):
        return {part: pkg.read_bytes(part) for part in (DOCUMENT, FOOTNOTES, COMMENT_PART)}

    def test_reference_preserves_exact_note_bytes_and_other_anchors(self):
        with DocxPackage(str(self.revised), LOG) as pkg:
            renderer = CommentsRenderer(pkg, LOG)
            before = self.snapshot(pkg)
            comments = renderer.apply_comments_for_results(self.results)
            self.assertTrue(all(c.applied for c in comments), [c.message for c in comments])
            self.assertEqual([c.anchor_placement for c in comments], [None, REFERENCE, REFERENCE])
            self.assertEqual(pkg.read_bytes(FOOTNOTES), before[FOOTNOTES])
            doc = pkg.read_document_tree().getroot()
            original = etree.fromstring(before[DOCUMENT])
            reference_paragraph = locate(doc).getparent().getparent()
            original_paragraph = locate(original).getparent().getparent()
            self.assertEqual(without_new_comment_anchors(reference_paragraph),
                             without_new_comment_anchors(original_paragraph))
            definitions = pkg.read_comments_tree().getroot()
            self.assertEqual(etree.tostring(definitions[0]), etree.tostring(etree.fromstring(before[COMMENT_PART])[0]))
            for c in comments[1:]:
                # Re-read to avoid the canonicalization helper's mutations.
                root = pkg.read_document_tree().getroot()
                id_ = str(c.comment_id)
                marker = locate(root, c.plan.target.footnote_id)
                run = marker.getparent()
                self.assertEqual(run.getprevious().tag, W + "commentRangeStart")
                self.assertEqual(run.getprevious().get(W + "id"), id_)
                self.assertEqual(run.getnext().tag, W + "commentRangeEnd")
                self.assertEqual(run.getnext().get(W + "id"), id_)
                self.assertEqual(run.getnext().getnext().find(W + "commentReference").get(W + "id"), id_)
                text = definitions.xpath("./w:comment[@w:id=$id]/w:p/w:r/w:t/text()", namespaces=NS, id=id_)
                self.assertEqual(text, ["Fotnot vid hänvisningen: " + c.plan.motivation,
                                        "Före: " + c.plan.old_text, "Efter: " + c.plan.new_text])

    def test_reference_supported_in_ordinary_cell_with_nearby_revisions(self):
        with DocxPackage(str(self.revised), LOG) as pkg:
            document = pkg.read_document_tree()
            marker = locate(document.getroot())
            paragraph = marker.getparent().getparent()
            stable_table(paragraph)
            revision = etree.Element(W + "ins")
            revision.set(W + "id", "900")
            run_content(revision, "t").text = "Ny brödtext"
            paragraph.insert(paragraph.index(marker.getparent()), revision)
            pkg.write_document_tree(document)
            before = self.snapshot(pkg)
            r = CommentsRenderer(pkg, LOG).apply_comments_for_results([self.footnote])[0]
            self.assertTrue(r.applied, r.message)
            self.assertEqual(r.anchor_placement, REFERENCE)
            self.assertEqual(pkg.read_bytes(FOOTNOTES), before[FOOTNOTES])
            after = pkg.read_document_tree().getroot()
            self.assertEqual(without_new_comment_anchors(after),
                             without_new_comment_anchors(etree.fromstring(before[DOCUMENT])))

    def test_mixed_reference_fallback_and_two_distinct_changes_to_one_note(self):
        out = self.root / "probes"
        inventory = generate(out)
        self.assertEqual([entry["part"] for entry in inventory[EDGE_FILE]], ["document"] * 5)
        doc = tree(out / EDGE_FILE, DOCUMENT)
        notes = tree(out / EDGE_FILE, FOOTNOTES)
        comments = tree(out / EDGE_FILE, COMMENT_PART)
        self.assertFalse(any(list(notes.iter(W + tag)) for tag in MARKER_TAGS))
        ref = locate(doc)
        run = ref.getparent()
        self.assertEqual([child.tag for child in run], [W + "t", W + "footnoteReference"])
        self.assertEqual(run.find(W + "t").text, "Första hänvisningen")
        # Broad fallback is exactly the first, single-reference paragraph.
        paragraph = run.getparent()
        start = paragraph.xpath("./w:commentRangeStart[@w:id='2']", namespaces=NS)[0]
        end = paragraph.xpath("./w:commentRangeEnd[@w:id='2']", namespaces=NS)[0]
        self.assertLess(paragraph.index(start), paragraph.index(run))
        self.assertLess(paragraph.index(run), paragraph.index(end))
        self.assertIn("Fotnot i detta stycke", comments.xpath("./w:comment[@w:id='2']//w:t/text()", namespaces=NS)[0])
        # Each independent motivation for note 19 wraps the same unchanged
        # run; nested ranges are permitted without moving the note reference.
        second_run = locate(doc, "19").getparent()
        second_paragraph = second_run.getparent()
        comment_texts = []
        for id_ in ("3", "4"):
            starts = second_paragraph.xpath("./w:commentRangeStart[@w:id=$id]", namespaces=NS, id=id_)
            ends = second_paragraph.xpath("./w:commentRangeEnd[@w:id=$id]", namespaces=NS, id=id_)
            self.assertEqual(len(starts), 1)
            self.assertEqual(len(ends), 1)
            self.assertLess(second_paragraph.index(starts[0]), second_paragraph.index(second_run))
            self.assertLess(second_paragraph.index(second_run), second_paragraph.index(ends[0]))
            comment_texts.append(comments.xpath("./w:comment[@w:id=$id]//w:t/text()", namespaces=NS, id=id_))
        self.assertNotEqual(comment_texts[0][1:], comment_texts[1][1:])

    def check_rejection(self, mutate, reason, *, result=None):
        with DocxPackage(str(self.revised), LOG) as pkg:
            document = pkg.read_document_tree()
            notes = pkg.read_footnotes_tree()
            mutate(document.getroot(), notes.getroot(), pkg)
            pkg.write_document_tree(document)
            pkg.write_footnotes_tree(notes)
            renderer = CommentsRenderer(pkg, LOG)
            before = self.snapshot(pkg)
            r = renderer.apply_comments_for_results([result or self.footnote])[0]
            self.assertFalse(r.applied, r.message)
            self.assertEqual(r.message, reason)
            self.assertIsNone(r.comment_id)
            self.assertEqual(self.snapshot(pkg), before)
            self.assertEqual(renderer.comment_id_counter, 1)
            self.assertEqual(len(renderer.comments_root), 1)

    def test_missing_and_duplicate_reference_never_guess(self):
        def missing(doc, notes, pkg):
            node = locate(doc)
            node.getparent().remove(node)
        def duplicate(doc, notes, pkg):
            node = locate(doc)
            run = node.getparent()
            parent = run.getparent()
            # Even a pending deleted duplicate makes the mapping ambiguous.
            deleted = etree.SubElement(parent, W + "del")
            deleted.append(deepcopy(run))
        def lexical_duplicate(doc, notes, pkg):
            node = locate(doc)
            run = deepcopy(node.getparent())
            run.find(W + "footnoteReference").set(W + "id", "07")
            node.getparent().getparent().append(run)
        for mutate in (missing, duplicate, lexical_duplicate):
            with self.subTest(case=mutate.__name__):
                self.check_rejection(mutate, "footnote_comment_missing_or_ambiguous_reference")

    def test_revised_and_unsupported_reference_containers(self):
        for tag in ("ins", "del", "moveFrom", "moveTo", "hyperlink", "sdt", "fldSimple"):
            with self.subTest(reference_container=tag):
                self.check_rejection(lambda doc, n, p: wrap(locate(doc).getparent(), tag),
                                     "footnote_comment_unstable_reference")
        for tag in ("ins", "del", "sdt", "txbxContent", "customXml"):
            with self.subTest(paragraph_container=tag):
                self.check_rejection(lambda doc, n, p: wrap(locate(doc).getparent().getparent(), tag),
                                     "footnote_comment_unsupported_paragraph")

    def test_move_ranges_cannot_leave_a_latently_unstable_reference(self):
        def local_range(doc, n, p):
            paragraph = locate(doc).getparent().getparent()
            etree.SubElement(paragraph, W + "moveFromRangeStart").set(W + "id", "90")
        def preceding_range(doc, n, p):
            body = doc.find(W + "body")
            etree.SubElement(body.find(W + "p"), W + "moveToRangeStart").set(W + "id", "90")
        for mutate in (local_range, preceding_range):
            self.check_rejection(mutate, "footnote_comment_unstable_reference")

    def test_paragraph_and_table_mark_revisions(self):
        def deleted_paragraph(doc, n, p):
            paragraph = locate(doc).getparent().getparent()
            props = etree.Element(W + "pPr")
            paragraph.insert(0, props)
            etree.SubElement(etree.SubElement(props, W + "rPr"), W + "del")
        def deleted_row(doc, n, p):
            row, _ = stable_table(locate(doc).getparent().getparent())
            row.insert(0, etree.Element(W + "trPr"))
            etree.SubElement(row[0], W + "del")
        def deleted_cell(doc, n, p):
            _, cell = stable_table(locate(doc).getparent().getparent())
            cell.insert(0, etree.Element(W + "tcPr"))
            etree.SubElement(cell[0], W + "cellDel")
        self.check_rejection(deleted_paragraph, "footnote_comment_unstable_paragraph")
        for mutate in (deleted_row, deleted_cell):
            self.check_rejection(mutate, "footnote_comment_unstable_table")

    def test_custom_hidden_generated_about_and_field_references_are_skipped(self):
        def custom(doc, n, p):
            locate(doc).set(W + "customMarkFollows", "1")
        def hidden(doc, n, p):
            run = locate(doc).getparent()
            etree.SubElement(run.find(W + "rPr"), W + "vanish")
        def generated(doc, n, pkg):
            paragraph = locate(doc).getparent().getparent()
            props = etree.Element(W + "pPr")
            paragraph.insert(0, props)
            etree.SubElement(props, W + "pStyle").set(W + "val", "ProbeTOC")
            styles = pkg.read_styles_tree()
            style = etree.SubElement(styles.getroot(), W + "style")
            style.set(W + "styleId", "ProbeTOC")
            style.set(W + "type", "paragraph")
            etree.SubElement(style, W + "name").set(W + "val", "toc 1")
            pkg.write_styles_tree(styles)
        def about(doc, n, p):
            paragraph = locate(doc).getparent().getparent()
            start = etree.SubElement(paragraph, W + "bookmarkStart")
            start.set(W + "name", ABOUT_BOOKMARK_NAME)
            start.set(W + "id", "900")
            etree.SubElement(paragraph, W + "bookmarkEnd").set(W + "id", "900")
        def field(doc, n, p):
            paragraph = locate(doc).getparent().getparent()
            run_content(paragraph, "fldChar", fldCharType="begin")
        def preceding_field(doc, n, p):
            body = doc.find(W + "body")
            run_content(body.find(W + "p"), "fldChar", fldCharType="begin")
        for mutate, reason in (
            (custom, "footnote_comment_custom_reference"), (hidden, "footnote_comment_hidden_reference"),
            (generated, "footnote_comment_generated_paragraph"), (about, "footnote_comment_generated_paragraph"),
            (field, "footnote_comment_field_paragraph"), (preceding_field, "footnote_comment_field_paragraph"),
        ):
            with self.subTest(case=mutate.__name__):
                self.check_rejection(mutate, reason)

    def test_mixed_reference_does_not_wrap_ambiguous_or_complex_paragraph(self):
        def multiple(doc, n, p):
            marker = locate(doc)
            etree.SubElement(marker.getparent(), W + "t").text = "Text"
        def complex_run(doc, n, p):
            etree.SubElement(locate(doc).getparent(), W + "drawing")
        for mutate in (multiple, complex_run):
            self.check_rejection(mutate, "footnote_comment_no_safe_anchor")

    def test_revision_and_relationship_provenance(self):
        def noop(doc, n, p):
            pass
        wrong_target = replace(self.footnote.plan.target, footnote_id="19")
        wrong_plan = replace(self.footnote.plan, target=wrong_target)
        self.check_rejection(noop, "footnote_comment_missing_or_ambiguous_revision",
                             result=replace(self.footnote, plan=wrong_plan))
        self.check_rejection(noop, "footnote_comment_wrong_part",
                             result=replace(self.footnote, anchor_part_name=DOCUMENT))
        self.check_rejection(noop, "footnote_comment_missing_or_ambiguous_revision",
                             result=replace(self.footnote, anchor_end_revision_id="999999"))
        def duplicate_revision(doc, notes, p):
            rev = notes.xpath(f".//w:{self.footnote.anchor_kind}[@w:id=$id]",
                              namespaces=NS, id=self.footnote.anchor_revision_id)[0]
            rev.getparent().append(deepcopy(rev))
        self.check_rejection(duplicate_revision, "footnote_comment_missing_or_ambiguous_revision")
        def duplicate_note(doc, notes, p):
            notes.append(deepcopy(notes.xpath("./w:footnote[@w:id='7']", namespaces=NS)[0]))
        self.check_rejection(duplicate_note, "footnote_comment_missing_or_ambiguous_note")
        def bad_rels(doc, notes, pkg):
            rels = pkg.read_document_rels_tree()
            rel = rels.getroot().find(f"{{{REL_NS}}}Relationship[@Type='{OD_REL_NS}/footnotes']")
            rel.set("Target", "different.xml")
            pkg.write_document_rels_tree(rels)
        self.check_rejection(bad_rels, "footnote_comment_unsupported_relationship")

    def test_unapplied_or_unmotivated_edit_does_not_get_a_comment(self):
        with DocxPackage(str(self.revised), LOG) as pkg:
            renderer = CommentsRenderer(pkg, LOG)
            before = self.snapshot(pkg)
            results = renderer.apply_comments_for_results([
                replace(self.footnote, applied=False),
                replace(self.other, plan=replace(self.other.plan, motivation=None)),
            ])
            self.assertTrue(all(not r.applied for r in results))
            self.assertEqual(self.snapshot(pkg), before)

    def test_existing_dangling_anchor_id_is_not_reused(self):
        with DocxPackage(str(self.revised), LOG) as pkg:
            document = pkg.read_document_tree()
            p = document.getroot().find(W + "body/" + W + "p")
            run_content(p, "commentReference", id="1")
            pkg.write_document_tree(document)
            r = CommentsRenderer(pkg, LOG).apply_comments_for_results([self.footnote])[0]
            self.assertTrue(r.applied, r.message)
            self.assertEqual(r.comment_id, 2)
            doc = pkg.read_document_tree().getroot()
            self.assertEqual(len(doc.xpath(".//w:commentReference[@w:id='1']", namespaces=NS)), 1)

    def test_failed_comment_write_rolls_back_without_orphan_and_can_continue(self):
        with DocxPackage(str(self.revised), LOG) as pkg:
            renderer = CommentsRenderer(pkg, LOG)
            before = self.snapshot(pkg)
            original_write = pkg.write_comments_tree

            def fail_after_write(tree_):
                original_write(tree_)
                raise OSError("simulated private failure")

            with mock.patch.object(pkg, "write_comments_tree", side_effect=fail_after_write):
                failed = renderer.apply_comments_for_results([self.footnote])[0]
            self.assertFalse(failed.applied)
            self.assertEqual(failed.message, "footnote_comment_write_failed")
            self.assertEqual(self.snapshot(pkg), before)
            self.assertEqual(renderer.comment_id_counter, 1)
            self.assertEqual(len(renderer.comments_root), 1)
            subsequent = renderer.apply_comments_for_results([self.other])[0]
            self.assertTrue(subsequent.applied, subsequent.message)
            self.assertEqual(subsequent.comment_id, 1)
            self.assertEqual(pkg.read_bytes(FOOTNOTES), before[FOOTNOTES])

    def test_invalid_comment_text_leaves_no_partial_definition(self):
        with DocxPackage(str(self.revised), LOG) as pkg:
            renderer = CommentsRenderer(pkg, LOG)
            before = self.snapshot(pkg)
            bad = replace(self.footnote, plan=replace(self.footnote.plan, motivation="Invalid\x00XML"))
            result = renderer.apply_comments_for_results([bad])[0]
            self.assertFalse(result.applied)
            self.assertEqual(result.message, "footnote_comment_write_failed")
            self.assertEqual(self.snapshot(pkg), before)
            self.assertEqual(len(renderer.comments_root), 1)
            self.assertEqual(renderer.comment_id_counter, 1)

    def test_span_mode_uses_same_reference_placement_without_altering_revisions(self):
        source = self.root / "span-source.docx"
        revised = self.root / "span-revised.docx"
        make_source(self.root / "span-raw.docx", source)
        results = render_changes(source, revised, word_level=False)
        with DocxPackage(str(revised), LOG) as pkg:
            renderer = CommentsRenderer(pkg, LOG)
            before = self.snapshot(pkg)
            comments = renderer.apply_comments_for_results(results)
            self.assertTrue(all(c.applied for c in comments))
            self.assertEqual([c.anchor_placement for c in comments], [None, REFERENCE, REFERENCE])
            self.assertEqual(pkg.read_bytes(FOOTNOTES), before[FOOTNOTES])

    def test_failed_rollback_aborts_inconsistent_package(self):
        with DocxPackage(str(self.revised), LOG) as pkg:
            renderer = CommentsRenderer(pkg, LOG)
            with mock.patch.object(pkg, "write_comments_tree", side_effect=OSError), \
                 mock.patch.object(pkg, "write_bytes", side_effect=OSError):
                with self.assertRaisesRegex(RuntimeError, "^footnote_comment_rollback_failed$"):
                    renderer.apply_comments_for_results([self.footnote])


if __name__ == "__main__":
    unittest.main()
