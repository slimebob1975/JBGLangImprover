"""Resolve a *comment* anchor for an already applied footnote text revision.

Word ignores comment references inside notes. We never modify the note or
split, copy, move or recreate its reference. Ambiguity is a comment skip,
not a reason to alter the revision or guess from a displayed note number.
"""
from dataclasses import dataclass
import re

from lxml import etree

try:
    from app.src.JBGContentClassifier import HiddenTextResolver, generated_kind_for_style
    from app.src.JBGAboutSectionRenderer import AboutSectionRenderer
    from app.src.JBGDocxPackage import W_NS, OD_REL_NS, REL_NS
except ModuleNotFoundError:
    from JBGContentClassifier import HiddenTextResolver, generated_kind_for_style
    from JBGAboutSectionRenderer import AboutSectionRenderer
    from JBGDocxPackage import W_NS, OD_REL_NS, REL_NS

W = "{" + W_NS + "}"
FOOTNOTES = "word/footnotes.xml"
DOCUMENT = "word/document.xml"
REFERENCE = "footnote_reference"
PARAGRAPH = "footnote_reference_paragraph"
_FALSE_VALUES = {"0", "false", "off"}
_STRUCTURAL_REVISION_TAGS = {
    W + name for name in ("ins", "del", "moveFrom", "moveTo", "cellIns", "cellDel", "cellMerge")
}
_MOVE_RANGE_STARTS = {W + name for name in ("moveFromRangeStart", "moveToRangeStart",
                                              "customXmlMoveFromRangeStart", "customXmlMoveToRangeStart")}
_MOVE_RANGE_ENDS = {tag.replace("Start", "End") for tag in _MOVE_RANGE_STARTS}
_RUN_TEXT = {W + name for name in ("t", "tab", "br", "cr", "noBreakHyphen", "softHyphen")}
_PLAIN_PARAGRAPH_MARKS = {
    W + name for name in ("pPr", "commentRangeStart", "commentRangeEnd",
                          "bookmarkStart", "bookmarkEnd", "proofErr")
}


class FootnoteCommentAnchorError(ValueError):
    """Fixed diagnostic only; never includes document text or model output."""


@dataclass(frozen=True)
class FootnoteCommentAnchor:
    tree: etree._ElementTree
    paragraph: etree._Element
    run: etree._Element
    placement: str


def _require(condition, code):
    if not condition:
        raise FootnoteCommentAnchorError(code)


def _matching_numeric_ids(elements, id_):
    """Count even noncanonical lexical forms (e.g. 07 and +7) as duplicates."""
    id_number = int(id_)
    matches = []
    for node in elements:
        try:
            if int(node.get(W + "id")) == id_number:
                matches.append(node)
        except (TypeError, ValueError):
            continue
    return matches


def _paragraph(element):
    return next(element.iterancestors(W + "p"), None)


def _has_structural_revision(properties):
    return properties is not None and any(n.tag in _STRUCTURAL_REVISION_TAGS for n in properties.iter())


def _validate_revision(package, result):
    target = result.plan.target
    note_id = target.footnote_id
    _require(target.part_name == FOOTNOTES and result.anchor_part_name == FOOTNOTES,
             "footnote_comment_wrong_part")
    # Use the real target ID, not the extractor's ordinal element_id or
    # a guessed rendered superscript. Special separator IDs are excluded.
    _require(isinstance(note_id, str) and re.fullmatch(r"[1-9][0-9]*", note_id) is not None,
             "footnote_comment_invalid_note_id")
    _require(package.part_exists(FOOTNOTES), "footnote_comment_missing_note")
    root = package.read_footnotes_tree().getroot()
    notes = _matching_numeric_ids(root.findall(W + "footnote"), note_id)
    _require(root.tag == W + "footnotes" and len(notes) == 1
             and notes[0].get(W + "id") == note_id
             and notes[0].get(W + "type", "normal") == "normal",
             "footnote_comment_missing_or_ambiguous_note")
    note = notes[0]

    def unique_revision(kind, id_):
        _require(kind in ("ins", "del") and isinstance(id_, str)
                 and re.fullmatch(r"0|[1-9][0-9]*", id_) is not None,
                 "footnote_comment_invalid_revision")
        matches = _matching_numeric_ids(root.iter(W + kind), id_)
        _require(len(matches) == 1 and matches[0].get(W + "id") == id_
                 and next(matches[0].iterancestors(W + "footnote"), None) is note,
                 "footnote_comment_missing_or_ambiguous_revision")
        return matches[0]

    start = unique_revision(result.anchor_kind, result.anchor_revision_id)
    end_kind = getattr(result, "anchor_end_kind", None)
    end_id = getattr(result, "anchor_end_revision_id", None)
    _require(bool(end_kind) == bool(end_id), "footnote_comment_invalid_revision")
    end = unique_revision(end_kind, end_id) if end_id else start
    paragraph = _paragraph(start)
    _require(paragraph is not None and _paragraph(end) is paragraph,
             "footnote_comment_revision_range_invalid")
    # Do not silently relocate a comment for a broken segmented result.
    order = list(paragraph.iter())
    _require(order.index(start) <= order.index(end), "footnote_comment_revision_range_invalid")

    # The same part must actually be the main document's footnotes part.
    rels = package.read_document_rels_tree().getroot()
    matches = [
        r for r in rels.findall("{" + REL_NS + "}Relationship")
        if r.get("Type") == OD_REL_NS + "/footnotes"
    ]
    _require(len(matches) == 1 and matches[0].get("TargetMode", "Internal") == "Internal"
             and matches[0].get("Target") in ("footnotes.xml", "./footnotes.xml", "/word/footnotes.xml"),
             "footnote_comment_unsupported_relationship")
    return note_id


def _stable_body_block(paragraph, body):
    """Allow ordinary body paragraphs or direct cell paragraphs, including
    nested tables. Reject revision-wrapped, text-box, SDT, alternate-content,
    and other unknown ancestry. A pending deleted paragraph/row/cell is not
    a stable anchor even if its reference run is not wrapped in a revision.
    """
    _require(not _has_structural_revision(paragraph.find(W + "pPr")),
             "footnote_comment_unstable_paragraph")
    block = paragraph
    parent = block.getparent()
    while parent is not body:
        _require(parent is not None and parent.tag == W + "tc",
                 "footnote_comment_unsupported_paragraph")
        cell = parent
        row = cell.getparent()
        table = row.getparent() if row is not None else None
        _require(row is not None and row.tag == W + "tr"
                 and table is not None and table.tag == W + "tbl",
                 "footnote_comment_unsupported_paragraph")
        _require(not _has_structural_revision(cell.find(W + "tcPr"))
                 and not _has_structural_revision(row.find(W + "trPr")),
                 "footnote_comment_unstable_table")
        block = table
        parent = table.getparent()
    # Existing automatically generated About section is excluded from review.
    paragraphs, tables = AboutSectionRenderer.find_section_indices(body)
    if block.tag == W + "p":
        _require(body.findall(W + "p").index(block) + 1 not in paragraphs,
                 "footnote_comment_generated_paragraph")
    else:
        _require(body.findall(W + "tbl").index(block) + 1 not in tables,
                 "footnote_comment_generated_paragraph")


def _visible_nonfield_reference(package, body, paragraph, run):
    styles = package.read_styles_tree().getroot() if package.part_exists("word/styles.xml") else None
    resolver = HiddenTextResolver(styles)
    style = paragraph.find(W + "pPr/" + W + "pStyle")
    style_id = style.get(W + "val") if style is not None else resolver.default_paragraph_style
    _require(not resolver.is_run_hidden(run, style_id)
             and not resolver.is_paragraph_fully_hidden(paragraph),
             "footnote_comment_hidden_reference")
    if styles is not None:
        by_id = {s.get(W + "styleId"): s for s in styles.findall(W + "style")}
        seen = set()
        while style_id and style_id in by_id and style_id not in seen:
            seen.add(style_id)
            definition = by_id[style_id]
            name = definition.find(W + "name")
            _require(name is None or not generated_kind_for_style(name.get(W + "val")),
                     "footnote_comment_generated_paragraph")
            parent = definition.find(W + "basedOn")
            style_id = parent.get(W + "val") if parent is not None else None

    # A field may start in a previous paragraph. Never attach inside a field
    # result, or to a paragraph with field instructions/boundaries. Follow
    # both visible and pending revision markup conservatively.
    field_tags = {W + "fldChar", W + "fldSimple", W + "instrText", W + "delInstrText"}
    _require(not any(n.tag in field_tags for n in paragraph.iter()),
             "footnote_comment_field_paragraph")
    _require(not any(n.tag in _MOVE_RANGE_STARTS | _MOVE_RANGE_ENDS for n in paragraph.iter()),
             "footnote_comment_unstable_reference")
    active_moves = set()
    depth = 0
    for node in body.iter():
        if node is paragraph:
            _require(depth == 0, "footnote_comment_field_paragraph")
            _require(not active_moves, "footnote_comment_unstable_reference")
            break
        if node.tag in _MOVE_RANGE_STARTS:
            key = (node.tag, node.get(W + "id"))
            _require(key[1] is not None and key not in active_moves,
                     "footnote_comment_unstable_reference")
            active_moves.add(key)
        elif node.tag in _MOVE_RANGE_ENDS:
            key = (node.tag.replace("End", "Start"), node.get(W + "id"))
            _require(key in active_moves, "footnote_comment_unstable_reference")
            active_moves.remove(key)
        if node.tag == W + "fldChar":
            kind = node.get(W + "fldCharType")
            if kind == "begin":
                depth += 1
            elif kind == "end":
                depth -= 1
                _require(depth >= 0, "footnote_comment_field_paragraph")
            elif kind == "separate":
                _require(depth > 0, "footnote_comment_field_paragraph")
            else:
                raise FootnoteCommentAnchorError("footnote_comment_field_paragraph")


def _plain_paragraph_fallback(paragraph, marker):
    # The broader option was tested in Word, but use it only if there is
    # one unambiguous note in an otherwise simple paragraph. Do not wrap
    # arbitrary fields, hyperlinks, other revisions, drawings or controls.
    if list(paragraph.iter(W + "footnoteReference")) != [marker]:
        return False
    for child in paragraph:
        if child.tag in _PLAIN_PARAGRAPH_MARKS:
            continue
        if child.tag != W + "r":
            return False
        for part in child:
            if part is marker or part.tag in _RUN_TEXT or part.tag in (W + "rPr", W + "commentReference"):
                continue
            return False
    return True


def resolve_footnote_comment_anchor(package, result):
    note_id = _validate_revision(package, result)
    tree = package.read_document_tree()
    root = tree.getroot()
    bodies = root.findall(W + "body")
    _require(root.tag == W + "document" and len(bodies) == 1,
             "footnote_comment_unsupported_document")
    body = bodies[0]
    # Count ALL occurrences, including deleted/revised and unsupported
    # stories in document.xml. One visible candidate is insufficient when
    # another occurrence could reappear on rejection.
    markers = _matching_numeric_ids(root.iter(W + "footnoteReference"), note_id)
    _require(len(markers) == 1 and markers[0].get(W + "id") == note_id,
             "footnote_comment_missing_or_ambiguous_reference")
    marker = markers[0]
    run = marker.getparent()
    paragraph = run.getparent() if run is not None else None
    _require(run is not None and run.tag == W + "r"
             and paragraph is not None and paragraph.tag == W + "p",
             "footnote_comment_unstable_reference")
    _require(marker.get(W + "customMarkFollows", "0").lower() in _FALSE_VALUES,
             "footnote_comment_custom_reference")
    _require(not _has_structural_revision(run.find(W + "rPr")),
             "footnote_comment_unstable_reference")
    _stable_body_block(paragraph, body)
    _visible_nonfield_reference(package, body, paragraph, run)

    content = [child for child in run if child.tag != W + "rPr"]
    if content == [marker]:
        return FootnoteCommentAnchor(tree, paragraph, run, REFERENCE)
    if all(child is marker or child.tag in _RUN_TEXT for child in content):
        if _plain_paragraph_fallback(paragraph, marker):
            return FootnoteCommentAnchor(tree, paragraph, run, PARAGRAPH)
    raise FootnoteCommentAnchorError("footnote_comment_no_safe_anchor")
