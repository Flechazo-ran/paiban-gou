"""Footnotes: collect while building, write ``footnotes.xml`` at the end."""
from __future__ import annotations

from docx.document import Document
from docx.opc.constants import CONTENT_TYPE, RELATIONSHIP_TYPE
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from lxml import etree

from thesis_format.layout.styles import style_id
from thesis_format.layout.xmlutil import M_NS, el, text_run

_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


class FootnoteCollector:
    def __init__(self) -> None:
        self.entries: list[list[etree._Element]] = []

    def add(self, nodes: list[etree._Element]) -> int:
        """Register a footnote (its runs and formulas) and return its id (ids start at 1)."""
        self.entries.append(list(nodes))
        return len(self.entries)

    def reference_run(self, footnote_id: int) -> etree._Element:
        return el(
            "r",
            el("rPr", el("rStyle", val=style_id("footnote_ref"))),
            el("footnoteReference", id=footnote_id),
        )

    def __bool__(self) -> bool:
        return bool(self.entries)


def _separator(kind: str, fid: int) -> etree._Element:
    mark = el("separator") if kind == "separator" else el("continuationSeparator")
    p = el("p", el("pPr", el("spacing", after=0, line=240, lineRule="auto")), el("r", mark))
    return el("footnote", p, type=kind, id=fid)


def attach_footnotes(doc: Document, collector: FootnoteCollector) -> None:
    """Create the footnotes part and relate it to the document (no-op when empty)."""
    if not collector:
        return
    root = etree.Element(f"{{{_W}}}footnotes", nsmap={"w": _W, "m": M_NS})
    root.append(_separator("separator", -1))
    root.append(_separator("continuationSeparator", 0))
    for i, nodes in enumerate(collector.entries, start=1):
        p = el(
            "p",
            el("pPr", el("pStyle", val=style_id("footnote_text"))),
            el("r", el("rPr", el("rStyle", val=style_id("footnote_ref"))), el("footnoteRef")),
            text_run(" "),
        )
        for node in nodes:
            p.append(node)
        root.append(el("footnote", p, id=i))
    blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    package = doc.part.package
    part = Part(PackURI("/word/footnotes.xml"), CONTENT_TYPE.WML_FOOTNOTES, blob, package)
    doc.part.relate_to(part, RELATIONSHIP_TYPE.FOOTNOTES)
