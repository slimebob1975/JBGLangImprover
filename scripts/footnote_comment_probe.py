"""Generate synthetic Word compatibility probes; not a production fallback.

Runs the normal planner, tracked-change renderer and comment renderer with
frozen suggestions. No input document, API call, key or external service.
The 11A experiments are retained, plus the actual 11B production output.

Usage: python -m scripts.footnote_comment_probe --output-dir NEW_DIRECTORY
"""
import argparse
import logging
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.shared import Pt
from lxml import etree

from app.src.JBGChangePlanner import ChangePlanner
from app.src.JBGCommentsRenderer import CommentsRenderer
from app.src.JBGDocxPackage import DocxPackage, W_NS
from app.src.JBGDocumentStructureExtractor import DocumentStructureExtractor
from app.src.JBGLangImprovSuggestorAI import SuggestedChange
from app.src.JBGTokenDiffEngine import TokenDiffEngine
from app.src.JBGTrackedChangesRenderer import TrackedChangesRenderer

W = "{" + W_NS + "}"
NS = {"w": W_NS}
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
LOG = logging.getLogger(__name__)
BODY_OLD = "Vi ska genomföra en omfattande granskning."
BODY_NEW = "Vi ska göra en omfattande granskning."
NOTES = (
    ("7", "Vi erhöll informationen i går.", "Vi fick informationen i går.",
     "Använd ett vanligare verb."),
    ("19", "Beslutet delgavs därefter.", "Därefter fick de beslutet.",
     "Gör meningen mer konkret."),
)
EXISTING_COMMENT = "00 Befintlig kommentar: kontrollera att den finns kvar."
BODY_COMMENT = "01 Brödtext: använd ett enklare verb."
PLAIN_COMMENT = "04 Kontroll: direkt kommentar på oförändrad fotnotstext."
PLAIN_TEXT = " Den här meningen är oförändrad."
FILES = ("00-original.docx", "01-current.docx", "02-reference.docx",
         "03-paragraph.docx", "04-production.docx")
EDGE_FILE = "05-production-fallback-and-multiple-edits.docx"


def require(ok, message):
    if not ok:
        raise RuntimeError(message)


def text_run(paragraph, text):
    run = etree.SubElement(paragraph, W + "r")
    node = etree.SubElement(run, W + "t")
    node.set(XML_SPACE, "preserve")
    node.text = text
    return run


def marker_run(paragraph, tag, note_id=None):
    run = etree.SubElement(paragraph, W + "r")
    props = etree.SubElement(run, W + "rPr")
    etree.SubElement(props, W + "rStyle").set(W + "val", "FootnoteReference")
    marker = etree.SubElement(run, W + tag)
    if note_id is not None:
        marker.set(W + "id", note_id)
    return run


def make_source(raw, source, *, mixed_reference=False):
    doc = Document()
    for name, kind in (("Footnote Reference", WD_STYLE_TYPE.CHARACTER),
                       ("Footnote Text", WD_STYLE_TYPE.PARAGRAPH)):
        if name not in doc.styles:
            doc.styles.add_style(name, kind)
    doc.styles["Footnote Reference"].font.superscript = True
    doc.styles["Footnote Text"].font.size = Pt(10)
    doc.add_heading("Test av motiveringar i fotnoter", level=1)
    doc.add_paragraph("Syntetiska uppgifter. Inga verkliga ärenden.")
    doc.add_paragraph(BODY_OLD)
    p = doc.add_paragraph("Första hänvisningen")
    if mixed_reference:
        # Keep text and reference in the very same run, without splitting.
        etree.SubElement(p.runs[0]._r, W + "footnoteReference").set(W + "id", NOTES[0][0])
        p = doc.add_paragraph("Andra hänvisningen")
    else:
        marker_run(p._p, "footnoteReference", NOTES[0][0])
        p.add_run(" och andra hänvisningen")
    marker_run(p._p, "footnoteReference", NOTES[1][0])
    p.add_run(".")
    doc.save(raw)
    with DocxPackage(str(raw), LOG) as pkg:
        notes = pkg.read_footnotes_tree(create_if_missing=True)
        for id_, type_ in (("-1", "separator"), ("0", "continuationSeparator")):
            note = etree.SubElement(notes.getroot(), W + "footnote")
            note.set(W + "id", id_)
            note.set(W + "type", type_)
            p = etree.SubElement(note, W + "p")
            etree.SubElement(etree.SubElement(p, W + "r"), W + type_)
        for id_, old, _, _ in NOTES:
            note = etree.SubElement(notes.getroot(), W + "footnote")
            note.set(W + "id", id_)
            p = etree.SubElement(note, W + "p")
            props = etree.SubElement(p, W + "pPr")
            etree.SubElement(props, W + "pStyle").set(W + "val", "FootnoteText")
            marker_run(p, "footnoteRef")
            text_run(p, " " + old)
            if id_ == NOTES[-1][0]:
                text_run(etree.SubElement(note, W + "p"), PLAIN_TEXT)
        pkg.write_footnotes_tree(notes)
        pkg.ensure_office_relationship("footnotes", "footnotes.xml")
        pkg.ensure_content_type_override(
            "/word/footnotes.xml",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
        )
        tree = pkg.read_document_tree()
        host = tree.getroot().xpath(".//w:p[w:r/w:footnoteReference]", namespaces=NS)
        require(len(host) == (2 if mixed_reference else 1), "Unexpected referring paragraphs")
        CommentsRenderer(pkg, LOG, author="Testanvändare").add_paragraph_comment(
            host[0], EXISTING_COMMENT
        )
        pkg.write_document_tree(tree)
        pkg.save(str(source))


def render_changes(source, revised, *, multiple_edits=False, word_level=True):
    structure = DocumentStructureExtractor(str(source), LOG).extract()
    specs = [("paragraph", None, BODY_OLD, BODY_NEW, BODY_COMMENT)] + [
        ("footnote", id_, old, new, f"0{index + 2} Fotnot: {motivation}")
        for index, (id_, old, new, motivation) in enumerate(NOTES)
    ]
    if multiple_edits:
        specs.append(("footnote", NOTES[-1][0], PLAIN_TEXT.strip(),
                      "Den meningen är oförändrad.", "05 Fotnot: ta bort överflödigt ord."))
    proposals = []
    for kind, note_id, old, new, motivation in specs:
        candidates = [
            e for e in structure["elements"]
            if e["type"] == kind and e.get("footnote_id") == note_id and old in e["text"]
        ]
        require(len(candidates) == 1, "Fixture target is not unique")
        proposals.append(SuggestedChange(kind, candidates[0]["element_id"], note_id,
                                         old, new, motivation, "exact"))
    plans = ChangePlanner(structure, TokenDiffEngine(), LOG).build_plans(proposals)
    require(len(plans) == len(specs), "Fixture proposal was skipped by planner")
    with DocxPackage(str(source), LOG) as pkg:
        results = TrackedChangesRenderer(pkg, LOG, word_level_changes=word_level).apply_plans(plans)
        require(len(results) == len(specs) and all(r.applied for r in results),
                "Fixture revision was skipped by renderer")
        # Save once: every probe uses exactly these revisions and IDs.
        pkg.save(str(revised))
    return results


def decorate(revised, output, results, placement):
    with DocxPackage(str(revised), LOG) as pkg:
        renderer = CommentsRenderer(pkg, LOG)
        if placement == "production":
            attached = renderer.apply_comments_for_results(results)
            require(len(attached) == len(results) and all(r.applied for r in attached),
                    "Production renderer did not attach every motivation")
            pkg.save(str(output))
            return
        if placement == "current":
            # 11A legacy 1.2.3 baseline. Keep the experiment reproducible,
            # without exposing a legacy footnote option in production.
            for r in results:
                if r.plan.target.element_type != "footnote":
                    attached = renderer.apply_comments_for_results([r])
                    require(len(attached) == 1 and attached[0].applied,
                            "Body control comment was not attached")
                    continue
                start, notes_tree = renderer._find_anchor_by_revision_id(
                    r.anchor_part_name, r.anchor_kind, r.anchor_revision_id
                )
                require(start is not None, "Legacy revision missing")
                end = start
                if r.anchor_end_kind and r.anchor_end_revision_id:
                    matches = notes_tree.getroot().xpath(
                        f".//w:{r.anchor_end_kind}[@w:id=$id]", namespaces=NS,
                        id=r.anchor_end_revision_id,
                    )
                    require(len(matches) == 1, "Legacy end revision missing")
                    end = matches[0]
                renderer._attach_comment_to_anchor(start, r.plan.motivation, end)
                pkg.write_comments_tree(renderer.comments_tree)
                pkg.write_footnotes_tree(notes_tree)
        else:
            body_results = [r for r in results if r.plan.target.element_type != "footnote"]
            attached = renderer.apply_comments_for_results(body_results)
            require(len(attached) == 1 and attached[0].applied,
                    "Body control comment was not attached")
            doc = pkg.read_document_tree()
            for r in results:
                plan = r.plan
                if plan.target.element_type != "footnote":
                    continue
                # Fixture-specific, deliberately NOT a general-purpose fallback:
                # only one standalone reference run per synthetic note exists.
                matches = doc.getroot().xpath(
                    ".//w:body/w:p/w:r[w:footnoteReference/@w:id=$note_id]",
                    namespaces=NS, note_id=plan.target.footnote_id,
                )
                require(len(matches) == 1, "Probe reference is not unique")
                run = matches[0]
                text = (f"{plan.motivation}\n"
                        f"Avser fotnoten vid hänvisningen.\n"
                        f"Före: {plan.old_text}\nEfter: {plan.new_text}")
                if placement == "reference":
                    renderer._attach_comment_to_anchor(run, text)
                elif placement == "paragraph":
                    renderer.add_paragraph_comment(run.getparent(), text)
                else:
                    raise ValueError("Unknown placement")
            pkg.write_comments_tree(renderer.comments_tree)
            pkg.write_document_tree(doc)
        # Negative control: ordinary unchanged footnote text, without any
        # revision wrapper. Kept in the three 11A comparison probes only.
        notes = pkg.read_footnotes_tree()
        matches = notes.getroot().xpath(".//w:r[w:t=$text]", namespaces=NS, text=PLAIN_TEXT)
        require(len(matches) == 1, "Plain footnote control was not found")
        renderer._attach_comment_to_anchor(matches[0], PLAIN_COMMENT)
        pkg.write_comments_tree(renderer.comments_tree)
        pkg.write_footnotes_tree(notes)
        pkg.save(str(output))


def comment_inventory(path):
    """Inspect actual serialized package: one entry per comment definition."""
    with ZipFile(path) as archive:
        require(archive.testzip() is None, "Invalid ZIP checksum")
        comments = etree.fromstring(archive.read("word/comments.xml"))
        hosts = {
            name: etree.fromstring(archive.read("word/" + name + ".xml"))
            for name in ("document", "footnotes")
        }
    inventory = []
    for comment in comments.findall(W + "comment"):
        id_ = comment.get(W + "id")
        parts = [
            (name, tuple(len(host.xpath(f".//w:{tag}[@w:id=$id]", namespaces=NS, id=id_))
                         for tag in ("commentRangeStart", "commentRangeEnd", "commentReference")))
            for name, host in hosts.items()
        ]
        occupied = [(name, counts) for name, counts in parts if any(counts)]
        require(len(occupied) == 1 and occupied[0][1] == (1, 1, 1),
                f"Incomplete or ambiguous anchors for synthetic comment {id_}")
        inventory.append({"id": id_, "part": occupied[0][0],
                          "label": comment.find(".//" + W + "t").text})
    require(len({c["id"] for c in inventory}) == len(inventory), "Duplicate comment ID")
    return inventory


def generate(output_dir):
    output_dir = Path(output_dir)
    # Never overwrite previously saved/Word-edited probes.
    output_dir.mkdir(parents=True, exist_ok=False)
    with TemporaryDirectory() as tmp:
        raw = Path(tmp) / "raw.docx"
        revised = Path(tmp) / "revisions.docx"
        source = output_dir / FILES[0]
        make_source(raw, source)
        results = render_changes(source, revised)
        for output, placement in zip(FILES[1:], ("current", "reference", "paragraph", "production")):
            decorate(revised, output_dir / output, results, placement)
        # Production-only edge fixture: mixed run with exactly one note
        # in its paragraph, plus two independent proposals on another note.
        edge_source = Path(tmp) / "edge-original.docx"
        edge_revised = Path(tmp) / "edge-revisions.docx"
        make_source(raw, edge_source, mixed_reference=True)
        edge_results = render_changes(edge_source, edge_revised, multiple_edits=True)
        decorate(edge_revised, output_dir / EDGE_FILE, edge_results, "production")
    return {name: comment_inventory(output_dir / name) for name in (*FILES, EDGE_FILE)}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", required=True, type=Path)
    args = parser.parse_args()
    inventory = generate(args.output_dir)
    for name, comments in inventory.items():
        print(name)
        for comment in comments:
            print(f"  {comment['id']}: {comment['part']} - {comment['label']}")
    print("XML controls passed. Actual display/accept/reject must be tested in Word.")


if __name__ == "__main__":
    main()
