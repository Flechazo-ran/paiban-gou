"""Edit the text of a paragraph while keeping everything else in it (runs, objects, bookmarks, comment anchors).

Two ways to address text:

* by *character offset* of :func:`paiban_gou.analyze.docx_reader.para_text` (a tab or a line break is one
  character): :func:`delete_range`, used for the hand-typed numbers of headings;
* by *segment*: a segment is a stretch of ``w:t`` nodes with nothing between them that ends a text flow
  (no line break, tab, field boundary, picture, note or comment mark). Markers such as bookmarks do not
  end a segment. :func:`style_range` splits runs inside a segment, at text nodes, so a run that also
  holds a tab, a picture or a footnote mark keeps those children, in order, in the piece they follow.

Nothing here moves an element across another one, so bookmarks, comment ranges, hyperlinks and field
results stay exactly where the author put them.
"""
from __future__ import annotations

import copy
from typing import Callable, Iterator

from lxml import etree

from paiban_gou.analyze.docx_reader import M, MC, W, is_on, text_items
from paiban_gou.layout.xmlutil import el, text_run

_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
#: elements that end a text flow: a match for "[1]" must not run across them
_BARRIERS = tuple(W + t for t in ("br", "tab", "cr", "ptab", "fldChar", "instrText", "drawing", "pict", "object",
                                  "footnoteReference", "endnoteReference", "commentReference", "sym", "noBreakHyphen"))
_SKIP = (W + "txbxContent", M + "oMath", MC + "Fallback", W + "pPr", W + "rPr", W + "delText")


def set_text(t: etree._Element, text: str) -> None:
    t.text = text
    t.set(_XML_SPACE, "preserve")


def delete_range(p: etree._Element, start: int, end: int) -> None:
    """Remove the characters ``start <= i < end`` of the paragraph text."""
    emptied: list[etree._Element] = []
    pos = 0
    for node, text in text_items(p):
        lo, hi = pos, pos + len(text)
        pos = hi
        if hi <= start or lo >= end:
            continue
        run = node.getparent()
        if node.tag == W + "t":
            set_text(node, text[: max(0, start - lo)] + text[min(len(text), end - lo):])
        else:
            run.remove(node)
        emptied.append(run)
    for run in emptied:
        if run.getparent() is not None and not _has_content(run):
            run.getparent().remove(run)


def _has_content(run: etree._Element) -> bool:
    for child in run:
        if child.tag == W + "rPr":
            continue
        if child.tag == W + "t" and not (child.text or ""):
            continue
        return True
    return False


def insert_text_at_start(p: etree._Element, text: str) -> etree._Element:
    """A new plain run at the very start of the paragraph content (after ``w:pPr``)."""
    run = text_run(text)
    ppr = p.find(W + "pPr")
    if ppr is None:
        p.insert(0, run)
    else:
        ppr.addnext(run)
    return run


def insert_text_before_first_text(p: etree._Element, text: str) -> etree._Element:
    """A new plain run right in front of the first piece of text (behind any bookmark start, comment-range start
    or other marker that stands before it), so a range that began in front of the text now includes the new words.
    A paragraph without text gets the run at its start."""
    first = next((node for node, _ in text_items(p) if node.tag == W + "t"), None)
    run = text_run(text)
    if first is None:
        ppr = p.find(W + "pPr")
        p.insert(0 if ppr is None else 1, run)
        return run
    top = first
    while top.getparent() is not p:
        top = top.getparent()
    top.addprevious(run)
    return run


def replace_text(p: etree._Element, new_text: str) -> None:
    """Make the paragraph read ``new_text`` *in place*.

    The first piece of text takes the new words; every other piece is emptied. No node moves, so a
    bookmark around the title still surrounds it, a comment range still spans it, and a hyperlink or
    field result that held the first words still holds them. A paragraph without any text gets a new run.
    """
    items = text_items(p)
    first = next((node for node, _ in items if node.tag == W + "t"), None)
    if first is None:
        delete_range(p, 0, len("".join(text for _, text in items)))
        insert_text_at_start(p, new_text)
        return
    runs = []
    for node, _ in items:
        if node is first:
            set_text(node, new_text)
        elif node.tag == W + "t":
            set_text(node, "")
            runs.append(node.getparent())
        else:
            runs.append(node.getparent())
            node.getparent().remove(node)
    for run in runs:
        if run.getparent() is not None and not _has_content(run):
            run.getparent().remove(run)


# ----- segments of text nodes ------------------------------------------------------------------------

def _field_wrapper(node: etree._Element):
    for ancestor in node.iterancestors():
        if ancestor.tag == W + "fldSimple":
            return ancestor
    return None


def segments(p: etree._Element) -> list[list[etree._Element]]:
    """The ``w:t`` nodes of a paragraph, grouped into stretches without a barrier between them."""
    out: list[list[etree._Element]] = []
    current: list[etree._Element] = []
    key = None

    def walk(node: etree._Element) -> Iterator[etree._Element]:
        for child in node:
            if child.tag in _SKIP:
                continue
            yield child
            yield from walk(child)

    for node in walk(p):
        if node.tag in _BARRIERS:
            current, key = [], None
        elif node.tag == W + "t":
            wrapper = _field_wrapper(node)
            if current and wrapper is not key:
                current = []
            if not current:
                out.append(current)
            current.append(node)
            key = wrapper
    return out


def segment_text(segment: list[etree._Element]) -> str:
    return "".join(t.text or "" for t in segment)


def _tail_into_new_run(run: etree._Element, first_moved: etree._Element | None, tail_text_node: etree._Element | None) -> None:
    """A new run after ``run`` with ``run``'s properties; it takes ``tail_text_node`` (if any) and every child after ``first_moved``."""
    new = el("r")
    rpr = run.find(W + "rPr")
    if rpr is not None:
        new.append(copy.deepcopy(rpr))
    if tail_text_node is not None:
        new.append(tail_text_node)
    if first_moved is not None:
        moving = [first_moved] + list(first_moved.itersiblings())
        for node in moving:
            new.append(node)
    run.addnext(new)


def _boundary(segment: list[etree._Element], offset: int) -> None:
    """Make ``offset`` (a character position in the segment text) the edge of a run."""
    pos = 0
    for t in segment:
        length = len(t.text or "")
        if pos <= offset < pos + length or (t is segment[-1] and offset == pos + length):
            k = offset - pos
            run = t.getparent()
            if k == 0:
                before = [c for c in t.itersiblings(preceding=True) if c.tag != W + "rPr"]
                if before:
                    _tail_into_new_run(run, t, None)
            elif k >= length:
                followers = list(t.itersiblings())
                if followers:
                    _tail_into_new_run(run, followers[0], None)
            else:
                tail = copy.deepcopy(t)
                set_text(tail, (t.text or "")[k:])
                set_text(t, (t.text or "")[:k])
                _tail_into_new_run(run, t.getnext(), tail)
            return
        pos += length


def style_range(p: etree._Element, index: int, lo: int, hi: int, apply: Callable[[etree._Element], bool]) -> int:
    """Call ``apply(run)`` on the runs that hold the characters ``lo <= i < hi`` of segment ``index``.

    Runs are split at the edges first. Returns how many runs ``apply`` changed.
    """
    for offset in (lo, hi):
        _boundary(segments(p)[index], offset)
    pos, changed, seen = 0, 0, []  # the runs are kept in a list: ``id()`` of a proxy that was freed can be reused
    for t in segments(p)[index]:
        length = len(t.text or "")
        run = t.getparent()
        if lo <= pos and pos + length <= hi and length and not any(run is done for done in seen):
            seen.append(run)
            changed += 1 if apply(run) else 0
        pos += length
    return changed


def replace_range(p: etree._Element, index: int, lo: int, hi: int, new: str) -> None:
    """Write ``new`` in place of the characters ``lo <= i < hi`` of segment ``index``.

    The first text node that holds any of those characters takes ``new`` (so the format of the first run
    stays), the other nodes lose their part of the range. No node moves: a bookmark, a comment range,
    a hyperlink or a field boundary around the text stays where it is. A run left without content goes.
    """
    pos, first, emptied = 0, True, []
    for t in segments(p)[index]:
        text = t.text or ""
        start, end = pos, pos + len(text)
        pos = end
        if end <= lo or start >= hi:
            continue
        keep_before, keep_after = text[: max(0, lo - start)], text[min(len(text), hi - start):]
        set_text(t, keep_before + (new if first else "") + keep_after)
        first = False
        if not (t.text or ""):
            emptied.append(t.getparent())
    for run in emptied:
        if run.getparent() is not None and not _has_content(run):
            run.getparent().remove(run)


def is_bold_off(node: etree._Element) -> bool:
    return not is_on(node)


def set_bold(run: etree._Element) -> bool:
    """Make the run bold: ``w:b`` and ``w:bCs`` right after ``w:rStyle``; an explicit ``b=0`` is switched on.

    Returns False when the run already was bold.
    """
    rpr = run.find(W + "rPr")
    if rpr is None:
        rpr = el("rPr")
        run.insert(0, rpr)
    changed = False
    for tag in ("b", "bCs"):
        mark = rpr.find(W + tag)
        if mark is None:
            anchor = rpr.find(W + "rStyle") if tag == "b" else rpr.find(W + "b")
            new = el(tag)
            if anchor is None:
                rpr.insert(0, new)
            else:
                anchor.addnext(new)
            changed = True
        elif is_bold_off(mark):
            mark.attrib.pop(W + "val", None)
            changed = True
    return changed


#: rPr children that come after w:sz / w:szCs in the schema
_AFTER_SIZE = {W + t for t in ("highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em",
                               "lang", "eastAsianLayout", "specVanish", "oMath")}


def set_size(run: etree._Element, size_pt: float) -> bool:
    """Give the run its own size ``w:sz`` / ``w:szCs`` (in schema order). Returns True."""
    rpr = run.find(W + "rPr")
    if rpr is None:
        rpr = el("rPr")
        run.insert(0, rpr)
    for tag in ("sz", "szCs"):
        for old in rpr.findall(W + tag):
            rpr.remove(old)
    half = str(int(round(size_pt * 2)))
    marks = [el("sz", val=half), el("szCs", val=half)]
    after = next((c for c in rpr if c.tag in _AFTER_SIZE), None)
    for mark in marks:
        if after is None:
            rpr.append(mark)
        else:
            after.addprevious(mark)
    return True
