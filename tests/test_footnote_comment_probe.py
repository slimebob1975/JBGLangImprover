"""The synthetic Word probe isolates comment placement from text revisions."""
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from lxml import etree

from app.src.JBGDocxPackage import CT_NS, OD_REL_NS, REL_NS
from scripts.footnote_comment_probe import (
    BODY_NEW, BODY_OLD, EXISTING_COMMENT, FILES, NOTES, NS, PLAIN_TEXT, W, generate,
)
from scripts.frozen_wordlevel_compare import reference_locations, view_text


def tree(path, part):
    with ZipFile(path) as archive:
        return etree.fromstring(archive.read(part))


def without_new_comment_anchors(root):
    """Keep the original user anchor (ID 0); remove only generated markup."""
    for tag in ("commentRangeStart", "commentRangeEnd", "commentReference"):
        for element in root.xpath(f".//w:{tag}[@w:id!='0']", namespaces=NS):
            if tag == "commentReference":
                run = element.getparent()
                # This fixture has a standalone comment-reference run.
                if run.tag != W + "r" or len(run) != 1:
                    raise AssertionError("Unexpected content in synthetic comment-reference run")
                run.getparent().remove(run)
            else:
                element.getparent().remove(element)
    # Formatting-only whitespace in serialized XML.
    parser = etree.XMLParser(remove_blank_text=True)
    return etree.tostring(etree.fromstring(etree.tostring(root), parser), method="c14n")


class FootnoteCommentProbeTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.output = Path(temporary.name) / "new"
        self.inventory = generate(self.output)

    def test_inventory_and_package_relationships(self):
        expected = (
            ["document"],
            ["document", "document", "footnotes", "footnotes", "footnotes"],
            ["document", "document", "document", "document", "footnotes"],
            ["document", "document", "document", "document", "footnotes"],
            ["document", "document", "document", "document"],
        )
        for name, parts in zip(FILES, expected):
            with self.subTest(name=name):
                entries = self.inventory[name]
                self.assertEqual([entry["part"] for entry in entries], parts)
                self.assertEqual([entry["id"] for entry in entries], list(map(str, range(len(parts)))))
                self.assertEqual(entries[0]["label"], EXISTING_COMMENT)
                if name in FILES[1:4]:
                    self.assertEqual([entry["label"][:2] for entry in entries], ["00", "01", "02", "03", "04"])
                if name == FILES[4]:
                    self.assertEqual([entry["label"][:2] for entry in entries[:2]], ["00", "01"])
                    self.assertTrue(all(entry["label"].startswith("Fotnot vid hänvisningen: ")
                                        for entry in entries[2:]))
                rels = tree(self.output / name, "word/_rels/document.xml.rels")
                content_types = tree(self.output / name, "[Content_Types].xml")
                for part in ("comments", "footnotes"):
                    relation = rels.findall("{" + REL_NS + "}Relationship")
                    matches = [r for r in relation if r.get("Type") == OD_REL_NS + "/" + part]
                    self.assertEqual(len(matches), 1)
                    self.assertEqual(matches[0].get("Target"), part + ".xml")
                    overrides = content_types.findall("{" + CT_NS + "}Override")
                    matches = [o for o in overrides if o.get("PartName") == f"/word/{part}.xml"]
                    self.assertEqual(len(matches), 1)
                    self.assertEqual(matches[0].get("ContentType"),
                                     "application/vnd.openxmlformats-officedocument.wordprocessingml."
                                     + part + "+xml")

    def test_candidate_anchors_and_labels_match_distinct_note_references(self):
        current = tree(self.output / FILES[1], "word/footnotes.xml")
        ref = tree(self.output / FILES[2], "word/document.xml")
        para = tree(self.output / FILES[3], "word/document.xml")
        for comment_id, (note_id, old, new, motivation) in zip(("2", "3"), NOTES):
            actual = current.xpath(
                ".//w:footnote[@w:id=$n]//w:commentRangeStart[@w:id=$c]",
                namespaces=NS, n=note_id, c=comment_id,
            )
            self.assertEqual(len(actual), 1)
            self.assertIn(actual[0].getnext().tag, (W + "ins", W + "del"))
            actual_end = current.xpath(
                ".//w:footnote[@w:id=$n]//w:commentRangeEnd[@w:id=$c]",
                namespaces=NS, n=note_id, c=comment_id,
            )
            self.assertEqual(len(actual_end), 1)
            self.assertIn(actual_end[0].getprevious().tag, (W + "ins", W + "del"))
            start = ref.xpath(".//w:commentRangeStart[@w:id=$c]", namespaces=NS, c=comment_id)[0]
            end = ref.xpath(".//w:commentRangeEnd[@w:id=$c]", namespaces=NS, c=comment_id)[0]
            marker = start.getnext()
            self.assertIs(marker.getnext(), end)
            self.assertEqual(marker.find(W + "footnoteReference").get(W + "id"), note_id)
            self.assertEqual(end.getnext().find(W + "commentReference").get(W + "id"), comment_id)
            start = para.xpath(".//w:commentRangeStart[@w:id=$c]", namespaces=NS, c=comment_id)[0]
            end = para.xpath(".//w:commentRangeEnd[@w:id=$c]", namespaces=NS, c=comment_id)[0]
            self.assertIs(start.getparent(), end.getparent())
            self.assertEqual(start.getparent().xpath("./w:r/w:footnoteReference/@w:id", namespaces=NS),
                             ["7", "19"])
            for name in FILES[2:4]:
                root = tree(self.output / name, "word/comments.xml")
                lines = root.xpath(".//w:comment[@w:id=$c]/w:p/w:r/w:t/text()", namespaces=NS, c=comment_id)
                self.assertIn(motivation, lines[0])
                self.assertEqual(lines[1:], ["Avser fotnoten vid hänvisningen.",
                                             "Före: " + old, "Efter: " + new])

    def test_production_attachments_match_the_confirmed_reference_candidate(self):
        doc = tree(self.output / FILES[4], "word/document.xml")
        comments = tree(self.output / FILES[4], "word/comments.xml")
        self.assertFalse(tree(self.output / FILES[4], "word/footnotes.xml").xpath(
            ".//w:commentRangeStart | .//w:commentRangeEnd | .//w:commentReference", namespaces=NS))
        for comment_id, (note_id, old, new, motivation) in zip(("2", "3"), NOTES):
            start = doc.xpath(".//w:commentRangeStart[@w:id=$c]", namespaces=NS, c=comment_id)[0]
            end = doc.xpath(".//w:commentRangeEnd[@w:id=$c]", namespaces=NS, c=comment_id)[0]
            self.assertIs(start.getnext().getnext(), end)
            self.assertEqual(start.getnext().find(W + "footnoteReference").get(W + "id"), note_id)
            lines = comments.xpath(".//w:comment[@w:id=$c]/w:p/w:r/w:t/text()", namespaces=NS, c=comment_id)
            self.assertIn(motivation, lines[0])
            self.assertEqual(lines[1:], ["Före: " + old, "Efter: " + new])

    def test_preserve_existing_comment_revisions_reference_positions_and_text(self):
        source_doc = tree(self.output / FILES[0], "word/document.xml")
        source_notes = tree(self.output / FILES[0], "word/footnotes.xml")
        baseline = {part: without_new_comment_anchors(tree(self.output / FILES[1], part))
                    for part in ("word/document.xml", "word/footnotes.xml")}
        existing = etree.tostring(tree(self.output / FILES[0], "word/comments.xml")[0])
        for name in FILES[1:]:
            with self.subTest(name=name):
                doc = tree(self.output / name, "word/document.xml")
                notes = tree(self.output / name, "word/footnotes.xml")
                for part, root in (("word/document.xml", doc), ("word/footnotes.xml", notes)):
                    self.assertEqual(without_new_comment_anchors(root), baseline[part])
                self.assertEqual(etree.tostring(tree(self.output / name, "word/comments.xml")[0]), existing)
                source_p = source_doc.xpath(".//w:p[w:r/w:footnoteReference]", namespaces=NS)[0]
                ref_p = doc.xpath(".//w:p[w:r/w:footnoteReference]", namespaces=NS)[0]
                self.assertEqual(without_new_comment_anchors(ref_p), without_new_comment_anchors(source_p))
                self.assertEqual(reference_locations(ref_p, True), reference_locations(source_p, False))
                self.assertEqual(reference_locations(ref_p, False), reference_locations(source_p, False))
                self.assertFalse(doc.xpath(".//w:ins//w:footnoteReference | .//w:del//w:footnoteReference",
                                           namespaces=NS))
                changed = doc.xpath(".//w:body/w:p[w:ins or w:del]", namespaces=NS)[0]
                self.assertEqual(view_text(changed, False), BODY_OLD)
                self.assertEqual(view_text(changed, True), BODY_NEW)
                for note_id, old, new, _ in NOTES:
                    original = source_notes.xpath(".//w:footnote[@w:id=$id]", namespaces=NS, id=note_id)[0]
                    note = notes.xpath(".//w:footnote[@w:id=$id]", namespaces=NS, id=note_id)[0]
                    self.assertEqual(len(note.xpath(".//w:footnoteRef", namespaces=NS)), 1)
                    self.assertFalse(note.xpath(".//w:ins//w:footnoteRef | .//w:del//w:footnoteRef",
                                                namespaces=NS))
                    def projection(root, accept):
                        return "".join(view_text(p, accept) for p in root.findall(W + "p"))
                    suffix = PLAIN_TEXT if note_id == NOTES[-1][0] else ""
                    self.assertEqual(projection(original, False), " " + old + suffix)
                    self.assertEqual(projection(note, False), " " + old + suffix)
                    self.assertEqual(projection(note, True), " " + new + suffix)

    def test_refuses_to_overwrite_an_existing_output_directory(self):
        original = (self.output / FILES[0]).read_bytes()
        with self.assertRaises(FileExistsError):
            generate(self.output)
        self.assertEqual((self.output / FILES[0]).read_bytes(), original)


if __name__ == "__main__":
    unittest.main()
