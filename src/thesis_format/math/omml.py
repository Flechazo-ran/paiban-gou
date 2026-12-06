"""Helpers that build OMML elements with lxml.

Element and attribute names follow ECMA-376 Part 1, section 22.1 (Office Math).
"""

from __future__ import annotations

from lxml import etree

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
NSMAP = {"m": M_NS, "w": W_NS}
MATH_FONT = "Cambria Math"


def qn(tag: str) -> str:
    """Return the Clark-notation name of an element in the OMML namespace."""
    return f"{{{M_NS}}}{tag}"


def el(tag: str, *children: etree._Element, val: str | int | None = None) -> etree._Element:
    """Build `<m:tag m:val=val>` with the given children."""
    node = etree.Element(qn(tag))
    if val is not None:
        node.set(qn("val"), str(val))
    for child in children:
        node.append(child)
    return node


def run(
    text: str,
    sty: str | None = None,
    nor: bool = False,
    aln: bool = False,
) -> etree._Element:
    """Build an `m:r` run.

    sty: `p` (upright), `b`, `i`, `bi`; None keeps Word's default (italic letters).
    nor: normal text (used for `\\text`); takes precedence over sty. Normal text
        carries no font of its own, so it follows the body font of the document.
        Every other run is set in Cambria Math.
    aln: alignment point of an equation array row.
    """
    r = el("r")
    if nor or sty or aln:
        pr = el("rPr")
        if nor:
            pr.append(el("nor"))
        elif sty:
            pr.append(el("sty", val=sty))
        if aln:
            pr.append(el("aln"))
        r.append(pr)
    if not nor:
        wpr = etree.SubElement(r, f"{{{W_NS}}}rPr")
        fonts = etree.SubElement(wpr, f"{{{W_NS}}}rFonts")
        fonts.set(f"{{{W_NS}}}ascii", MATH_FONT)
        fonts.set(f"{{{W_NS}}}hAnsi", MATH_FONT)
    t = etree.SubElement(r, qn("t"))
    t.text = text
    t.set(f"{{{XML_NS}}}space", "preserve")
    return r


def mark_alignment(children: list[etree._Element]) -> list[etree._Element]:
    """Mark the start of `children` as an alignment point (`m:aln`).

    If the first child is a plain run, the marker goes into its `m:rPr`.
    Otherwise an empty marker run is put in front.
    """
    if children and children[0].tag == qn("r"):
        first = children[0]
        pr = first.find(qn("rPr"))
        if pr is None:
            pr = el("rPr")
            first.insert(0, pr)
        pr.append(el("aln"))
        return children
    marker = run("", aln=True)
    return [marker, *children]


def omath(children: list[etree._Element]) -> etree._Element:
    """Wrap converted children into the root `m:oMath` element."""
    root = etree.Element(qn("oMath"), nsmap=NSMAP)
    for child in children:
        root.append(child)
    etree.cleanup_namespaces(root, top_nsmap=NSMAP)
    return root
