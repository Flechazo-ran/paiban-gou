"""Set the citation marks ``[1]``, ``[1,3-5]``, ``[1]15-19`` of a Word paragraph as superscript.

A mark can be split over several runs ("[2" + "," + "3]"), or hide in a run that also holds a tab or a
footnote mark. So the text of neighbouring ``w:t`` nodes is joined before it is matched (a bookmark in
between does not matter; a line break, a tab, a field boundary, a picture or a note mark does), and
the runs are split at the edges of each mark at text-node level: the other children of a run keep their
order and number. Marks that are already superscript stay as they are. The matching itself is
``layout.citations.split_citations``, the same function the Markdown path uses.
"""
from __future__ import annotations

from lxml import etree

from thesis_format.analyze.docx_reader import W
from thesis_format.build.docx_text import segment_text, segments, style_range
from thesis_format.layout.citations import CITATION_RE, split_citations
from thesis_format.layout.xmlutil import el

#: ``w:rPr`` children that come after ``w:vertAlign`` in the schema sequence
_AFTER_VERT_ALIGN = {"rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath"}


def has_citation(text: str) -> bool:
    return CITATION_RE.search(text) is not None


def set_vert_align(run: etree._Element, value: str) -> None:
    rpr = run.find(W + "rPr")
    if rpr is None:
        rpr = el("rPr")
        run.insert(0, rpr)
    for old in rpr.findall(W + "vertAlign"):
        rpr.remove(old)
    mark = el("vertAlign", val=value)
    for child in rpr:
        if etree.QName(child).localname in _AFTER_VERT_ALIGN:
            child.addprevious(mark)
            return
    rpr.append(mark)


def _is_superscript(run: etree._Element) -> bool:
    mark = run.find(f"{W}rPr/{W}vertAlign")
    return mark is not None and mark.get(W + "val") == "superscript"


def _make_superscript(run: etree._Element) -> bool:
    """Set the run as superscript; False (no change) when it already is."""
    if _is_superscript(run):
        return False
    set_vert_align(run, "superscript")
    return True


def _marks(text: str) -> list[tuple[int, int]]:
    out, pos = [], 0
    for piece, is_mark in split_citations(text):
        if is_mark:
            out.append((pos, pos + len(piece)))
        pos += len(piece)
    return out


def _covered_by_superscript(segment: list[etree._Element], lo: int, hi: int) -> bool:
    """Is every text node of the range already in a superscript run? Then nothing is split."""
    pos = 0
    for t in segment:
        length = len(t.text or "")
        if pos < hi and pos + length > lo and not _is_superscript(t.getparent()):
            return False
        pos += length
    return True


def _next_mark(p: etree._Element):
    for index, segment in enumerate(segments(p)):
        for lo, hi in _marks(segment_text(segment)):
            if not _covered_by_superscript(segment, lo, hi):
                return index, lo, hi
    return None


def superscript_citations(p: etree._Element) -> int:
    """Set every citation mark of the paragraph as superscript; return how many runs changed."""
    changed = 0
    while (found := _next_mark(p)) is not None:
        changed += style_range(p, *found, _make_superscript)
    return changed
