"""Reference list entries: ``[n]`` + tab + text, hanging indent by number of digits."""
from __future__ import annotations

from docx.document import Document
from lxml import etree

from thesis_format.layout.styles import reference_style_id
from thesis_format.layout.xmlutil import append_to_body, new_paragraph, tab_run, text_run
from thesis_format.profile import Profile


def add_reference(doc: Document, profile: Profile, n: int, nodes: list[etree._Element]) -> None:
    tier = profile.references.tier_index(n)
    p = new_paragraph(reference_style_id(tier))
    p.append(text_run(profile.references.label.format(n=n)))
    p.append(tab_run())  # first line and wrapped lines start at the same position
    for node in nodes:
        p.append(node)
    append_to_body(doc, p)
