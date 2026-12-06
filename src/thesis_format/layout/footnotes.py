"""Footnotes: collect while building, write ``footnotes.xml`` at the end."""
from __future__ import annotations

from docx.document import Document
from docx.opc.constants import CONTENT_TYPE, RELATIONSHIP_TYPE
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from lxml import etree

from thesis_format.layout.styles import style_id
from thesis_format.layout.xmlutil import M_NS, W_NS, el, text_run

#: Children of ``w:settings`` that follow ``w:footnotePr`` in the CT_Settings sequence.
_AFTER_FOOTNOTE_PR = frozenset(
    "endnotePr compat docVars rsids mathPr attachedSchema themeFontLang clrSchemeMapping "
    "doNotIncludeSubdocsInStats doNotAutoCompressPictures forceUpgrade captions readModeInkLockDown "
    "smartTagType schemaLibrary shapeDefaults doNotEmbedSmartTags decimalSymbol listSeparator".split()
)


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
    """Create the footnotes part, relate it to the document and declare it in settings.xml.

    Does nothing when there are no footnotes. Run ``apply_settings`` first: it rebuilds settings.xml.
    """
    if not collector:
        return
    root = etree.Element(f"{{{W_NS}}}footnotes", nsmap={"w": W_NS, "m": M_NS})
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
    _add_footnote_pr(doc)


def _add_footnote_pr(doc: Document) -> None:
    """Insert ``w:footnotePr`` into settings.xml at its schema position."""
    root = doc.settings.element
    pr = el("footnotePr", el("footnote", id=-1), el("footnote", id=0))
    for child in root:
        if etree.QName(child).localname in _AFTER_FOOTNOTE_PR:
            child.addprevious(pr)
            return
    root.append(pr)
