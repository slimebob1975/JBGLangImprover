from copy import deepcopy
from dataclasses import dataclass
from datetime import datetime, timezone
from typing import Optional

from lxml import etree

try:
    from app.src.JBGDocxPackage import W_NS, DocxPackage
    from app.src.JBGFootnoteCommentAnchor import (
        DOCUMENT, FOOTNOTES, REFERENCE, FootnoteCommentAnchorError, resolve_footnote_comment_anchor,
    )
except ModuleNotFoundError:
    from JBGDocxPackage import W_NS, DocxPackage
    from JBGFootnoteCommentAnchor import (
        DOCUMENT, FOOTNOTES, REFERENCE, FootnoteCommentAnchorError, resolve_footnote_comment_anchor,
    )


XML_NS = "http://www.w3.org/XML/1998/namespace"


@dataclass
class CommentRenderResult:
    plan: object
    applied: bool
    message: str
    comment_id: Optional[int] = None
    anchor_placement: Optional[str] = None


class CommentsRenderer:
    SUPPORTED_ANCHOR_PARTS = {"word/document.xml"}

    def __init__(self, package: DocxPackage, logger, author: str = "JBG Klarspråkningstjänst", initials: str = "JBG"):
        self.package = package
        self.logger = logger
        self.author = author
        self.initials = initials

        self.comments_tree = self.package.read_comments_tree(create_if_missing=True)
        self.comments_root = self.comments_tree.getroot()

        self.package.ensure_office_relationship("comments", "comments.xml")
        self.package.ensure_content_type_override(
            "word/comments.xml",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
        )

        self.comment_id_counter = self._get_next_comment_id()

    # ------------------------------------------------------------------
    # Publikt API
    # ------------------------------------------------------------------

    def apply_comments_for_results(self, render_results) -> list[CommentRenderResult]:
        results: list[CommentRenderResult] = []

        for render_result in render_results:
            plan = render_result.plan

            if not render_result.applied:
                results.append(CommentRenderResult(
                    plan=plan,
                    applied=False,
                    message="Skipped because tracked change was not applied",
                    comment_id=None,
                ))
                continue

            motivation = getattr(plan, "motivation", None)
            if not motivation:
                results.append(CommentRenderResult(
                    plan=plan,
                    applied=False,
                    message="No motivation on plan",
                    comment_id=None,
                ))
                continue

            anchor_part_name = getattr(render_result, "anchor_part_name", None)
            anchor_kind = getattr(render_result, "anchor_kind", None)
            anchor_revision_id = getattr(render_result, "anchor_revision_id", None)

            if not anchor_revision_id:
                results.append(CommentRenderResult(
                    plan=plan,
                    applied=False,
                    message="RenderResult has no anchor_revision_id",
                    comment_id=None,
                ))
                continue

            if plan.target.element_type == "footnote":
                # Validate the actual applied revision and reference in the
                # edited package before touching either comments or document.
                results.append(self._apply_footnote_motivation(render_result))
                continue

            is_story_plan = plan.target.element_type in {"header", "footer"}
            if not self._is_supported_anchor_part(anchor_part_name, is_story_plan):
                results.append(CommentRenderResult(
                    plan=plan,
                    applied=False,
                    message=(
                        "CommentsRenderer supports document and "
                        f"header/footer parts, got {anchor_part_name}"
                    ),
                    comment_id=None,
                ))
                continue

            try:
                anchor_element, host_tree = self._find_anchor_by_revision_id(
                    part_name=anchor_part_name,
                    anchor_kind=anchor_kind,
                    revision_id=anchor_revision_id,
                )
                if anchor_element is None or host_tree is None:
                    raise ValueError(
                        f"Could not find anchor {anchor_kind} with revision id={anchor_revision_id} "
                        f"in {anchor_part_name}"
                    )

                end_kind = getattr(render_result, "anchor_end_kind", None)
                end_id = getattr(render_result, "anchor_end_revision_id", None)
                end_element = anchor_element
                if end_kind and end_id:
                    tag = "ins" if end_kind == "ins" else "del"
                    end_matches = host_tree.getroot().xpath(
                        f".//w:{tag}[@w:id='{end_id}']",
                        namespaces={"w": W_NS},
                    )
                    if not end_matches:
                        raise ValueError("Could not locate final revision of segmented change")
                    end_element = end_matches[0]
                comment_id = self._attach_comment_to_anchor(
                    anchor_element, motivation, end_element=end_element
                )

                # Skriv alltid comments.xml
                self.package.write_comments_tree(self.comments_tree)

                # Skriv tillbaka rätt host-part
                self._write_host_tree(anchor_part_name, host_tree)

                results.append(CommentRenderResult(
                    plan=plan,
                    applied=True,
                    message="Comment applied",
                    comment_id=comment_id,
                ))
            except Exception as ex:
                results.append(CommentRenderResult(
                    plan=plan,
                    applied=False,
                    message=str(ex),
                    comment_id=None,
                ))

        return results

    def _apply_footnote_motivation(self, render_result) -> CommentRenderResult:
        plan = render_result.plan
        try:
            anchor = resolve_footnote_comment_anchor(self.package, render_result)
        except FootnoteCommentAnchorError as ex:
            return CommentRenderResult(plan, False, str(ex))
        except (OSError, ValueError, etree.XMLSyntaxError):
            return CommentRenderResult(plan, False, "footnote_comment_anchor_unavailable")

        # Never suggest a displayed note number from the internal XML ID.
        # Include the exact proposal so multiple edits to the same note can
        # be distinguished even when Word highlights the same reference.
        location = ("Fotnot vid hänvisningen" if anchor.placement == REFERENCE
                    else "Fotnot i detta stycke (se hänvisningen)")
        text = f"{location}: {plan.motivation}\nFöre: {plan.old_text}\nEfter: {plan.new_text}"

        # The existing comments tree is shared across results. Keep the two
        # changed parts consistent even if serialization of a comment fails.
        original_comments = deepcopy(self.comments_tree)
        original_counter = self.comment_id_counter
        comments_bytes = self.package.read_bytes("word/comments.xml")
        document_bytes = self.package.read_bytes(DOCUMENT)
        persistence_started = False
        try:
            # Reserve IDs of existing anchors too (including any dangling
            # main-document/footnote markers), not only comment definitions.
            for root in (anchor.tree.getroot(), self.package.read_footnotes_tree().getroot()):
                for tag in ("commentRangeStart", "commentRangeEnd", "commentReference"):
                    for node in root.iter(f"{{{W_NS}}}{tag}"):
                        try:
                            self.comment_id_counter = max(
                                self.comment_id_counter, int(node.get(f"{{{W_NS}}}id")) + 1
                            )
                        except (TypeError, ValueError):
                            continue

            if anchor.placement == REFERENCE:
                comment_id = self._attach_comment_to_anchor(anchor.run, text)
            else:
                comment_id = self._attach_paragraph_comment(anchor.paragraph, text)
            persistence_started = True
            self.package.write_document_tree(anchor.tree)
            self.package.write_comments_tree(self.comments_tree)
        except Exception:
            self.comments_tree = original_comments
            self.comments_root = original_comments.getroot()
            self.comment_id_counter = original_counter
            if persistence_started:
                # Restore exact original bytes, not a reconstruction; if
                # rollback itself fails, let the job fail rather than save an
                # inconsistent package. Do not log exception payloads.
                try:
                    self.package.write_bytes(DOCUMENT, document_bytes)
                    self.package.write_bytes("word/comments.xml", comments_bytes)
                except Exception:
                    raise RuntimeError("footnote_comment_rollback_failed") from None
            return CommentRenderResult(plan, False, "footnote_comment_write_failed")

        self.logger.info("Footnote motivation anchor: %s", anchor.placement)
        return CommentRenderResult(plan, True, "Comment applied", comment_id, anchor.placement)

    # ------------------------------------------------------------------
    # Hitta anchor i aktuellt träd
    # ------------------------------------------------------------------

    def _find_anchor_by_revision_id(
        self,
        part_name: str,
        anchor_kind: str,
        revision_id: str,
    ) -> tuple[Optional[etree._Element], Optional[etree._ElementTree]]:
        tree = self._read_host_tree(part_name)
        root = tree.getroot()

        tag = "ins" if anchor_kind == "ins" else "del"
        xpath = f".//w:{tag}[@w:id='{revision_id}']"
        matches = root.xpath(xpath, namespaces={"w": W_NS})

        if not matches:
            return None, None

        return matches[0], tree

    def _read_host_tree(self, part_name: str) -> etree._ElementTree:
        if part_name == "word/document.xml":
            return self.package.read_document_tree()
        if part_name == "word/footnotes.xml":
            return self.package.read_footnotes_tree(create_if_missing=False)
        if self._is_word_xml_part(part_name):
            return self.package.read_xml_tree(part_name)
        raise ValueError(f"Unsupported anchor host part: {part_name}")

    def _write_host_tree(self, part_name: str, tree: etree._ElementTree) -> None:
        if part_name == "word/document.xml":
            self.package.write_document_tree(tree)
            return
        if part_name == "word/footnotes.xml":
            self.package.write_footnotes_tree(tree)
            return
        if self._is_word_xml_part(part_name):
            self.package.write_xml_tree(part_name, tree)
            return
        raise ValueError(f"Unsupported anchor host part: {part_name}")

    @classmethod
    def _is_supported_anchor_part(
        cls,
        part_name: Optional[str],
        is_story_plan: bool = False,
    ) -> bool:
        return bool(
            part_name in cls.SUPPORTED_ANCHOR_PARTS
            or (is_story_plan and part_name != FOOTNOTES and cls._is_word_xml_part(part_name))
        )

    @staticmethod
    def _is_word_xml_part(part_name: Optional[str]) -> bool:
        if not part_name or not part_name.endswith(".xml"):
            return False
        return part_name.startswith("word/") and ".." not in part_name.split("/")

    # ------------------------------------------------------------------
    # Huvudlogik
    # ------------------------------------------------------------------

    def _attach_comment_to_anchor(
        self,
        anchor_element: etree._Element,
        motivation: str,
        end_element: Optional[etree._Element] = None,
    ) -> int:
        end_element = end_element if end_element is not None else anchor_element
        paragraph = self._find_ancestor_paragraph(anchor_element)
        if paragraph is None:
            raise ValueError("Anchor element is not inside a paragraph")

        parent = anchor_element.getparent()
        if parent is None or self._find_ancestor_paragraph(end_element) is not paragraph:
            raise ValueError("Segmented comment endpoints must share a paragraph")
        if end_element.getparent() is not parent:
            # Revisions can straddle a direct paragraph run and a hyperlink.
            # Word comment-range markers must not be inserted as siblings in
            # unrelated containers. Enclose the minimal top-level paragraph
            # children instead; never move or reconstruct the hyperlink.
            # This deliberately broadens the COMMENT highlight only, not the
            # edited text or its revision scope.
            def top_level(element):
                current = element
                while current.getparent() is not paragraph:
                    current = current.getparent()
                    if current is None:
                        return None
                if current is not element and current.tag != f"{{{W_NS}}}hyperlink":
                    return None
                return current

            first_top = top_level(anchor_element)
            last_top = top_level(end_element)
            if first_top is None or last_top is None:
                raise ValueError("Segmented comment endpoints have unsupported containers")
            parent = paragraph
            anchor_element, end_element = first_top, last_top

        if parent.index(end_element) < parent.index(anchor_element):
            raise ValueError("Segmented comment endpoints are reversed")

        comment_id = self._create_comment(motivation)

        start = etree.Element(f"{{{W_NS}}}commentRangeStart")
        start.set(f"{{{W_NS}}}id", str(comment_id))

        end = etree.Element(f"{{{W_NS}}}commentRangeEnd")
        end.set(f"{{{W_NS}}}id", str(comment_id))

        ref_run = etree.Element(f"{{{W_NS}}}r")
        ref = etree.SubElement(ref_run, f"{{{W_NS}}}commentReference")
        ref.set(f"{{{W_NS}}}id", str(comment_id))

        first_index = parent.index(anchor_element)
        last_index = parent.index(end_element)
        parent.insert(last_index + 1, end)
        parent.insert(last_index + 2, ref_run)
        parent.insert(first_index, start)

        return comment_id

    def add_paragraph_comment(self, paragraph: etree._Element, text: str) -> int:
        """
        Förankrar en kommentar kring hela stycket (G4.1), för iakttagelser som
        inte hör till en viss ändring. Skriver comments.xml; anroparen skriver
        tillbaka värddelen där stycket finns.
        """
        comment_id = self._attach_paragraph_comment(paragraph, text)
        self.package.write_comments_tree(self.comments_tree)
        return comment_id

    def _attach_paragraph_comment(self, paragraph: etree._Element, text: str) -> int:
        """Attach without writing either package part."""
        if paragraph is None or paragraph.tag != f"{{{W_NS}}}p":
            raise ValueError("Paragraph comment requires a w:p element")

        comment_id = self._create_comment(text)

        start = etree.Element(f"{{{W_NS}}}commentRangeStart")
        start.set(f"{{{W_NS}}}id", str(comment_id))
        end = etree.Element(f"{{{W_NS}}}commentRangeEnd")
        end.set(f"{{{W_NS}}}id", str(comment_id))
        ref_run = etree.Element(f"{{{W_NS}}}r")
        ref = etree.SubElement(ref_run, f"{{{W_NS}}}commentReference")
        ref.set(f"{{{W_NS}}}id", str(comment_id))

        ppr = paragraph.find(f"{{{W_NS}}}pPr")
        paragraph.insert(0 if ppr is None else paragraph.index(ppr) + 1, start)
        paragraph.append(end)
        paragraph.append(ref_run)

        return comment_id

    def _find_ancestor_paragraph(self, element: etree._Element) -> Optional[etree._Element]:
        current = element
        while current is not None:
            if current.tag == f"{{{W_NS}}}p":
                return current
            current = current.getparent()
        return None

    # ------------------------------------------------------------------
    # Kommentarobjekt
    # ------------------------------------------------------------------

    def _create_comment(self, text: str) -> int:
        comment_id = self.comment_id_counter
        self.comment_id_counter += 1

        comment = etree.SubElement(self.comments_root, f"{{{W_NS}}}comment")
        comment.set(f"{{{W_NS}}}id", str(comment_id))
        comment.set(f"{{{W_NS}}}author", self.author)
        comment.set(f"{{{W_NS}}}initials", self.initials)
        comment.set(f"{{{W_NS}}}date", self._current_word_timestamp())

        # En rad per stycke i kommentaren; enradiga kommentarer ser ut som förut.
        for line in (text.split("\n") if text else [""]):
            p = etree.SubElement(comment, f"{{{W_NS}}}p")
            r = etree.SubElement(p, f"{{{W_NS}}}r")
            t = etree.SubElement(r, f"{{{W_NS}}}t")
            t.set(f"{{{XML_NS}}}space", "preserve")
            t.text = line

        return comment_id

    def _get_next_comment_id(self) -> int:
        max_id = -1
        for comment in self.comments_root.findall(f"{{{W_NS}}}comment"):
            try:
                max_id = max(max_id, int(comment.get(f"{{{W_NS}}}id")))
            except Exception:
                continue
        return max_id + 1

    def _current_word_timestamp(self) -> str:
        return datetime.now(timezone.utc).replace(microsecond=0).isoformat()
