"""Sections: page setup, page number format, header and footer.

Every section is closed explicitly with :func:`close_section`. The ``sectPr``
goes into the last paragraph of the section (not into an extra empty paragraph),
because an empty paragraph in front of the section break can change whether the
next page keeps the space-before of its first paragraph.
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Optional

from docx.document import Document
from docx.oxml.ns import qn
from docx.section import Section
from lxml import etree

from thesis_format.layout.fields import complex_field
from thesis_format.layout.styles import style_id
from thesis_format.layout.xmlutil import el, new_paragraph, tab_run, text_run
from thesis_format.profile import Profile
from thesis_format.report import BuildWarning


@dataclass
class SectionPlan:
    key: str                  # "abstract", "chapter", "references", ...
    header_right: str         # right-hand header text
    num_fmt: str              # "upperRoman" | "decimal" ...
    num_start: Optional[int]  # restart value; None continues the previous section


def page_twips(profile: Profile) -> tuple[int, int]:
    width, height = profile.page.width, profile.page.height
    if abs(width.mm() - 210) < 0.01 and abs(height.mm() - 297) < 0.01:
        return 11906, 16838  # the exact A4 values Word writes
    return width.twips(), height.twips()


def _sect_pr(plan: SectionPlan, profile: Profile) -> etree._Element:
    page = profile.page
    width, height = page_twips(profile)
    pg_num = {"fmt": plan.num_fmt}
    if plan.num_start is not None:
        pg_num["start"] = plan.num_start
    return el(
        "sectPr",
        el("type", val="nextPage"),
        el("pgSz", w=width, h=height),
        el(
            "pgMar",
            top=page.margin_top.twips(),
            right=page.margin_right.twips(),
            bottom=page.margin_bottom.twips(),
            left=page.margin_left.twips(),
            header=page.header_distance.twips(),
            footer=page.footer_distance.twips(),
            gutter=page.gutter.twips(),
        ),
        el("pgNumType", **pg_num),
        el("cols", space=720),
    )


def _fill_header(section: Section, profile: Profile, right_text: str) -> None:
    header = section.header
    header.is_linked_to_previous = False
    hdr = header._element
    for p in list(hdr):
        hdr.remove(p)
    p = new_paragraph(style_id("header"))
    p.append(text_run(profile.header.left_text))
    p.append(tab_run())
    p.append(text_run(right_text))
    hdr.append(p)


def _fill_footer(section: Section, profile: Profile) -> None:
    footer = section.footer
    footer.is_linked_to_previous = False
    ftr = footer._element
    for p in list(ftr):
        ftr.remove(p)
    p = new_paragraph(style_id("footer"))
    for run in complex_field("PAGE", "1"):
        p.append(run)
    ftr.append(p)


def close_section(doc: Document, plan: SectionPlan, profile: Profile, *,
                  last: bool, warnings: list[BuildWarning] | None = None) -> Section:
    """Finish the content added so far as one section and set it up."""
    body = doc.element.body
    sect_pr = _sect_pr(plan, profile)
    if last:
        old = body.find(qn("w:sectPr"))
        if old is not None:
            body.remove(old)
        body.append(sect_pr)
    else:
        content = [c for c in body if c.tag != qn("w:sectPr")]
        tail = content[-1] if content else None
        # a paragraph can carry only one sectPr: an empty section gets a paragraph of its own
        if tail is None or tail.tag != qn("w:p") or tail.find(qn("w:pPr") + "/" + qn("w:sectPr")) is not None:
            tail = new_paragraph()
            body.insert(len(content), tail)
        ppr = tail.find(qn("w:pPr"))
        if ppr is None:
            ppr = el("pPr")
            tail.insert(0, ppr)
        ppr.append(sect_pr)
    section = Section(sect_pr, doc.part)
    _fill_header(section, profile, plan.header_right)
    _fill_footer(section, profile)
    if warnings is not None and len(plan.header_right) > profile.header.max_right_chars:
        warnings.append(
            BuildWarning(
                "header",
                f"页眉右侧文字「{plan.header_right}」超过 {profile.header.max_right_chars} 个字，可能一行放不下",
            )
        )
    return section
