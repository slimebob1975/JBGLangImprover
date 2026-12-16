"""One exact source-coordinate stream for footnote extraction and anchoring.

This is not the editable paragraph model. It projects the same descendant
w:t and w:noBreakHyphen nodes in XML order for both stages. Preserve every
character, including leading/trailing whitespace. Do not insert synthetic
paragraph separators, tabs or line breaks, or normalize this stream.
"""

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def iter_footnote_source_nodes(footnote):
    """Yield the non-empty source nodes and their exact projected text."""
    text_tag = f"{{{W_NS}}}t"
    hyphen_tag = f"{{{W_NS}}}noBreakHyphen"
    for node in footnote.iter(text_tag, hyphen_tag):
        text = "-" if node.tag == hyphen_tag else (node.text or "")
        if text:
            yield node, text
