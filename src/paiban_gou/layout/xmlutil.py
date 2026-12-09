"""Small helpers for building WordprocessingML elements."""
from __future__ import annotations

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def el(tag: str, *children, **attrs) -> etree._Element:
    """Create ``<w:tag w:key="value">`` (``tag`` may carry its own prefix)."""
    element = OxmlElement(tag if ":" in tag else f"w:{tag}")
    for key, value in attrs.items():
        if value is None:
            continue
        name = key.rstrip("_")
        element.set(qn(name if ":" in name else f"w:{name}"), str(value))
    for child in children:
        element.append(child)
    return element


def text_run(text: str, *, bold=False, italic=False, superscript=False,
             color: str | None = None, font: str | None = None,
             style: str | None = None, size_pt: float | None = None) -> etree._Element:
    """A run with a single ``w:t`` and only the semantic direct formats (``size_pt``: a size of its own)."""
    rpr = el("rPr")
    if style:
        rpr.append(el("rStyle", val=style))
    if font:
        rpr.append(el("rFonts", ascii=font, hAnsi=font, eastAsia=font, cs=font))
    if bold:
        rpr.append(el("b"))
    if italic:
        rpr.append(el("i"))
    if color:
        rpr.append(el("color", val=color))
    if size_pt is not None:
        half = int(round(size_pt * 2))
        rpr.append(el("sz", val=half))
        rpr.append(el("szCs", val=half))
    if superscript:
        rpr.append(el("vertAlign", val="superscript"))
    run = el("r")
    if len(rpr):
        run.append(rpr)
    t = el("t")
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    run.append(t)
    return run


def set_east_asia_hint(p: etree._Element) -> None:
    """Give every run of the paragraph ``<w:rFonts w:hint="eastAsia"/>``, as the template does for its headings.

    The hint only decides which font the characters shared by both scripts (the spaces after a heading number)
    use: they take the Chinese font and width. Digits and letters still take the Latin font, so the run gets no
    other font attribute. A run that already has ``rFonts`` (a symbol font) keeps it as it is. ``rFonts`` is
    written right after ``rStyle``, where the schema puts it. Runs in text boxes are left alone.
    """
    hint = qn("w:hint")
    for run in p.iter(qn("w:r")):
        if any(a.tag == qn("w:txbxContent") for a in run.iterancestors()):
            continue
        rpr = run.find(qn("w:rPr"))
        if rpr is None:
            rpr = el("rPr")
            run.insert(0, rpr)
        if rpr.find(qn("w:rFonts")) is not None:
            continue
        fonts = el("rFonts", hint="eastAsia")
        style = rpr.find(qn("w:rStyle"))
        if style is None:
            rpr.insert(0, fonts)
        else:
            style.addnext(fonts)


def tab_run() -> etree._Element:
    return el("r", el("tab"))


def new_paragraph(style_id: str | None = None) -> etree._Element:
    p = el("p")
    if style_id:
        p.append(el("pPr", el("pStyle", val=style_id)))
    return p


def add_to_ppr(p: etree._Element, child: etree._Element) -> None:
    """Append ``child`` to the paragraph's ``pPr`` (created when missing).

    Only for elements whose place is still valid when they come last in ``pPr``: nothing
    is reordered. For others, insert at the schema position yourself.
    """
    ppr = p.find(qn("w:pPr"))
    if ppr is None:
        ppr = el("pPr")
        p.insert(0, ppr)
    ppr.append(child)


def append_to_body(doc, element: etree._Element) -> etree._Element:
    """Insert ``element`` at the end of the body, before the body-level sectPr."""
    body = doc.element.body
    sect = body.find(qn("w:sectPr"))
    if sect is None:
        body.append(element)
    else:
        sect.addprevious(element)
    return element


def text_of(element: etree._Element) -> str:
    """All ``w:t`` text below ``element`` (``itertext`` misbehaves on python-docx element classes)."""
    return "".join(element.xpath(".//w:t/text()"))
