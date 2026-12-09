"""Read helpers for .docx bodies, shared by ``analyze`` and ``build``.

Everything works on the lxml elements of python-docx. A "block" is a direct child of
``w:body`` that is a paragraph, a table or a content control; its ``index`` in
structure.json is its 1-based position among those blocks.
"""
from __future__ import annotations

import re
from typing import Iterator, Optional

from docx.document import Document
from lxml import etree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
V = "{urn:schemas-microsoft-com:vml}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
O = "{urn:schemas-microsoft-com:office:office}"

BLOCK_TAGS = (W + "p", W + "tbl", W + "sdt")
#: direct children of ``w:body`` that are no block but must survive: they only mark a place or a range
BODY_MARKER_TAGS = tuple(W + t for t in ("bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd",
                                         "proofErr", "permStart", "permEnd"))
#: galleries of content controls that hold a generated page (the build writes its own)
DISCARDABLE_GALLERIES = {"table of contents", "cover pages"}
_SPACE_RE = re.compile(r"[\s　]+")
_HEADING_NAME_RE = re.compile(r"^(?:heading|标题)\s*([1-9])$", re.IGNORECASE)


_OFF_VALUES = ("0", "false", "off")


def is_on(node: Optional[etree._Element]) -> bool:
    """An OOXML on/off property (``w:b``, ``w:tblHeader``, ``w:cantSplit``…): absent is off; present without a
    value or with ``true``/``1``/``on`` is on; ``false``/``0``/``off`` is off."""
    return node is not None and node.get(W + "val", "true").lower() not in _OFF_VALUES


def body_blocks(doc: Document) -> list[etree._Element]:
    """Paragraphs, tables and content controls directly under ``w:body``, in order."""
    return [c for c in doc.element.body if c.tag in BLOCK_TAGS]


def norm(text: str) -> str:
    """Text without any whitespace (including the full-width space)."""
    return _SPACE_RE.sub("", text)


def _items(node: etree._Element, marks: bool) -> Iterator[tuple[etree._Element, str]]:
    """``(element, text)`` for every piece of visible text below ``node``, in document order."""
    for child in node:
        tag = child.tag
        if tag == W + "t":
            yield child, child.text or ""
        elif tag == W + "tab":
            yield child, "\t"
        elif tag == W + "br" and child.get(W + "type") in (None, "textWrapping"):
            yield child, "\n"
        elif tag == W + "noBreakHyphen":
            yield child, "-"
        elif tag in (M + "oMath", M + "oMathPara"):
            if marks:
                yield child, "[公式]"  # a display formula counts once, empty or not
        elif tag in (W + "drawing", W + "pict"):
            if marks:
                yield child, "[文本框]" if is_text_box(child) else "[图]"
        elif tag == W + "object":
            if marks:
                yield child, "[公式]" if is_formula_object(child) else "[对象]"
        elif tag in (W + "txbxContent", W + "pPr", W + "rPr", W + "instrText", W + "delText", MC + "Fallback"):
            continue
        else:
            yield from _items(child, marks)


def text_items(p: etree._Element) -> list[tuple[etree._Element, str]]:
    """The text-carrying nodes of a paragraph (``w:t``, ``w:tab``, ``w:br``, ``w:noBreakHyphen``) with their text."""
    return list(_items(p, False))


def para_text(p: etree._Element, *, marks: bool = False) -> str:
    """The visible text of a paragraph (hyperlinks and field results included).

    Text boxes are not part of the paragraph's own text. With ``marks`` a formula, a picture or
    an object shows as ``[公式]``, ``[图]`` or ``[对象]``, which makes a structure.json line readable.
    """
    return "".join(text for _, text in _items(p, marks))


def runs_of(p: etree._Element) -> list[etree._Element]:
    """The ``w:r`` runs of a paragraph, without those inside text boxes and formulas."""
    return [r for r in p.iter(W + "r") if not _inside(r, p, (W + "txbxContent", M + "oMath"))]


def _inside(node: etree._Element, root: etree._Element, tags: tuple[str, ...]) -> bool:
    parent = node.getparent()
    while parent is not None and parent is not root:
        if parent.tag in tags:
            return True
        parent = parent.getparent()
    return False


def is_text_box(node: etree._Element) -> bool:
    """A ``w:drawing`` or ``w:pict`` that holds a text box (or a shape with text), not a picture."""
    return next(node.iter(W + "txbxContent"), None) is not None


def has_visible_content(p: etree._Element) -> bool:
    """Text, a picture, an object, a formula or a note/comment mark: the paragraph is not just blank.

    Things inside a text box do not count; the text box itself (its anchor) does.
    """
    if para_text(p).strip():
        return True
    for tag in (W + "drawing", W + "pict", W + "object", M + "oMath", M + "oMathPara",
                W + "footnoteReference", W + "endnoteReference", W + "commentReference", W + "sym"):
        if any(not in_textbox(node) for node in p.iter(tag)):
            return True
    return False


_ANCHOR_TAGS = tuple(W + t for t in ("bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "fldChar",
                                     "instrText", "fldSimple", "permStart", "permEnd"))


#: hidden bookmarks Word and WPS write by themselves: _GoBack is where the cursor was when the file was saved
_SELF_BOOKMARKS = ("_GoBack",)


def has_anchor(p: etree._Element) -> bool:
    """A bookmark, comment range or field boundary: a blank paragraph that holds one must not be thrown away.
    The cursor bookmark (_GoBack) does not count: WPS puts it into whatever paragraph the cursor was in."""
    own = {node.get(W + "id") for node in p.iter(W + "bookmarkStart") if node.get(W + "name") in _SELF_BOOKMARKS}
    for node in p.iter():
        if node.tag not in _ANCHOR_TAGS:
            continue
        if node.tag in (W + "bookmarkStart", W + "bookmarkEnd") and node.get(W + "id") in own:
            continue
        return True
    return False


def is_discardable_sdt(sdt: etree._Element) -> bool:
    gallery = sdt.find(f"{W}sdtPr/{W}docPartObj/{W}docPartGallery")
    return gallery is not None and gallery.get(W + "val", "").lower() in DISCARDABLE_GALLERIES


def is_formula_object(run: etree._Element) -> bool:
    """A run holding an equation editor object: MathType (``Equation.DSMT4``), Word's old editor
    (``Equation.3``) or WPS (``Equation.KSEE3``). Other embedded objects are pictures, not formulas."""
    for ole in run.iter(O + "OLEObject"):
        prog_id = ole.get("ProgID", "")
        if prog_id.startswith("Equation.") or "DSMT" in prog_id or prog_id.startswith("MathType"):
            return True
    return False


def formula_children(p: etree._Element) -> list[etree._Element]:
    """Direct children that are a formula: ``m:oMath``, ``m:oMathPara`` or a run holding an equation object."""
    found = []
    for child in p:
        if child.tag in (M + "oMath", M + "oMathPara"):
            found.append(child)
        elif child.tag == W + "r" and child.find(W + "object") is not None and is_formula_object(child):
            found.append(child)
    return found


def in_textbox(node: etree._Element) -> bool:
    return any(a.tag == W + "txbxContent" for a in node.iterancestors())


class StyleIndex:
    """Style id -> name, ``basedOn`` chain and outline level of the source style sheet."""

    def __init__(self, styles_root: etree._Element):
        self._styles = {s.get(W + "styleId"): s for s in styles_root.findall(W + "style")}

    def name(self, style_id: Optional[str]) -> str:
        style = self._styles.get(style_id or "")
        name = style.find(W + "name") if style is not None else None
        return name.get(W + "val", "") if name is not None else ""

    def _chain(self, style_id: Optional[str]) -> Iterator[etree._Element]:
        seen: set[str] = set()
        while style_id and style_id in self._styles and style_id not in seen:
            seen.add(style_id)
            style = self._styles[style_id]
            yield style
            based = style.find(W + "basedOn")
            style_id = based.get(W + "val") if based is not None else None

    def outline_level(self, style_id: Optional[str]) -> Optional[int]:
        """1-based outline level (``w:outlineLvl`` 0-8) or None; the heading name counts as level N."""
        for style in self._chain(style_id):
            name = style.find(W + "name")
            match = _HEADING_NAME_RE.match(name.get(W + "val", "")) if name is not None else None
            if match:
                return int(match.group(1))
            level = style.find(f"{W}pPr/{W}outlineLvl")
            if level is not None:
                return _level(level)
        return None

    def run_property(self, style_id: Optional[str], tag: str) -> Optional[etree._Element]:
        """First ``w:rPr/<tag>`` found along the ``basedOn`` chain of a paragraph style."""
        for style in self._chain(style_id):
            found = style.find(f"{W}rPr/{W}{tag}")
            if found is not None:
                return found
        return None


def _level(element: etree._Element) -> Optional[int]:
    value = int(element.get(W + "val", "9"))
    return value + 1 if 0 <= value <= 8 else None


def paragraph_style_id(p: etree._Element) -> Optional[str]:
    style = p.find(f"{W}pPr/{W}pStyle")
    return style.get(W + "val") if style is not None else None


def heading_level(p: etree._Element, styles: StyleIndex) -> Optional[int]:
    """1-based level from the paragraph's own outline level, else from its style; None for body text."""
    direct = p.find(f"{W}pPr/{W}outlineLvl")
    if direct is not None:
        return _level(direct)
    return styles.outline_level(paragraph_style_id(p))


def fields_of(p: etree._Element) -> list[tuple[str, list[etree._Element]]]:
    """``(instruction, result runs)`` of every field in a paragraph, complex (``fldChar``) and simple (``fldSimple``).

    The instruction is stripped ("REF _Ref1 \\h"); a field inside another field's result is listed on its own.
    """
    found: list[tuple[str, list[etree._Element]]] = []
    stack: list[dict] = []
    for node in p.iter():
        if node.tag == W + "fldSimple":
            found.append((node.get(W + "instr", "").strip(), list(node.iter(W + "r"))))
        elif node.tag == W + "fldChar":
            kind = node.get(W + "fldCharType")
            if kind == "begin":
                stack.append({"instr": "", "result": False, "runs": []})
            elif kind == "separate" and stack:
                stack[-1]["result"] = True
            elif kind == "end" and stack:
                top = stack.pop()
                found.append((top["instr"].strip(), top["runs"]))
        elif node.tag == W + "instrText" and stack and not stack[-1]["result"]:
            stack[-1]["instr"] += node.text or ""
        elif node.tag == W + "r":
            for entry in stack:
                if entry["result"]:
                    entry["runs"].append(node)
    return found


def field_kinds(p: etree._Element) -> set[str]:
    """Upper-case field names in a paragraph: ``{"SEQ", "REF"}``."""
    return {instr.split(None, 1)[0].upper() for instr, _ in fields_of(p) if instr}
