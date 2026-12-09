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

from paiban_gou.layout.fields import complex_field
from paiban_gou.layout.styles import style_id
from paiban_gou.layout.xmlutil import el, new_paragraph, tab_run, text_run
from paiban_gou.profile import Profile
from paiban_gou.report import BuildWarning


@dataclass
class SectionPlan:
    key: str                  # the group: "cover" (declaration after the cover), "front" or "body"
    header_right: str         # right-hand header text (the part's or chapter's title)
    num_fmt: str              # "upperRoman" | "decimal" ...
    num_start: Optional[int]  # restart value; None continues the previous section
    show_header: bool = True  # False: an empty header (no text, no border)
    show_number: bool = True  # False: an empty footer (no PAGE field)

    def header_text(self, profile: Profile) -> str:
        """The text the header of this section has: "" when it has none."""
        return profile.header.text(self.header_right) if self.show_header else ""


def plan_section(profile: Profile, group: str, header_right: str, previous_group: Optional[str]) -> SectionPlan:
    """The plan of a section of ``group``: "cover" has neither header nor page number; "front" pages are numbered
    with front_format and have a header when header.in_front; "body" pages with body_format. The page number
    restarts at 1 where the group changes."""
    numbers = profile.page_numbers
    fmt = numbers.body_format if group == "body" else numbers.front_format
    start = 1 if group != previous_group and group != "cover" else None
    show_header = group == "body" or (group == "front" and profile.header.in_front)
    return SectionPlan(group, header_right, fmt, start, show_header=show_header, show_number=group != "cover")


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


def _fill_header(section: Section, profile: Profile, plan: SectionPlan) -> None:
    header = section.header
    header.is_linked_to_previous = False
    hdr = header._element
    for p in list(hdr):
        hdr.remove(p)
    if not plan.show_header:  # a plain paragraph: the header style would draw its bottom border
        hdr.append(new_paragraph())
        return
    p = new_paragraph(style_id("header"))
    if profile.header.centered:
        p.append(text_run(profile.header.center_text))
    else:
        p.append(text_run(profile.header.left_text))
        p.append(tab_run())
        p.append(text_run(plan.header_right))
    hdr.append(p)


def _fill_footer(section: Section, profile: Profile, plan: SectionPlan) -> None:
    footer = section.footer
    footer.is_linked_to_previous = False
    ftr = footer._element
    for p in list(ftr):
        ftr.remove(p)
    p = new_paragraph(style_id("footer"))
    if plan.show_number:
        for run in complex_field("PAGE", "1"):
            p.append(run)
    ftr.append(p)


def fill_section(sect_pr: etree._Element, doc: Document, profile: Profile, plan: SectionPlan) -> Section:
    """Set up a section break that is already in the document (one kept inside a copied cover): its page number
    format and its own header and footer as ``plan`` says; its page set-up stays."""
    for old in sect_pr.findall(qn("w:pgNumType")):
        old.set(qn("w:fmt"), plan.num_fmt)
        if plan.num_start is None:
            old.attrib.pop(qn("w:start"), None)
        else:
            old.set(qn("w:start"), str(plan.num_start))
    if sect_pr.find(qn("w:pgNumType")) is None:
        number = el("pgNumType", fmt=plan.num_fmt)
        cols = sect_pr.find(qn("w:cols"))
        if cols is not None:
            cols.addprevious(number)
        else:
            sect_pr.append(number)
    section = Section(sect_pr, doc.part)
    _fill_header(section, profile, plan)
    _fill_footer(section, profile, plan)
    return section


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
    _fill_header(section, profile, plan)
    _fill_footer(section, profile, plan)
    if (warnings is not None and plan.show_header and not profile.header.centered
            and len(plan.header_right) > profile.header.max_right_chars):
        warnings.append(
            BuildWarning(
                "header",
                f"页眉右侧文字「{plan.header_right}」超过 {profile.header.max_right_chars} 个字，可能一行放不下",
            )
        )
    return section
