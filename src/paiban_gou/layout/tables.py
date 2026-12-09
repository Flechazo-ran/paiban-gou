"""Three-line tables (顶线、表头线、底线), with repeating header rows.

Both the table borders and every cell border are written, because a cell-level
border overrides the table-level one: clearing only the table borders would
leave cell borders visible, and drawing rules only on the table would be
overridden by cell-level ``nil``.
"""
from __future__ import annotations

import math
from dataclasses import dataclass, field
from typing import Optional

from docx.document import Document
from lxml import etree

from paiban_gou.layout.styles import style_id
from paiban_gou.layout.xmlutil import W_NS, append_to_body, el, new_paragraph
from paiban_gou.profile import Length, Profile

W = f"{{{W_NS}}}"


@dataclass
class TableCell:
    nodes: list[etree._Element] = field(default_factory=list)  # runs for the cell paragraph
    colspan: int = 1
    vmerge: Optional[str] = None  # "restart" (first cell of a merge) | "continue"


def _eighths(length: Length) -> int:
    return int(round(length.pt() * 8))


def _edge(tag: str, eighths: int | None) -> etree._Element:
    if not eighths:
        return el(tag, val="nil")
    return el(tag, val="single", sz=eighths, space=0, color="auto")


def _boundaries(profile: Profile, n_rows: int, header_rows: int) -> list[int]:
    """Line weight (1/8 pt) on each horizontal boundary 0..n_rows; 0 = no line."""
    lines = [0] * (n_rows + 1)
    if 0 < header_rows < n_rows:
        lines[header_rows] = _eighths(profile.table.header_rule)
    lines[0] = _eighths(profile.table.top_rule)
    lines[n_rows] = _eighths(profile.table.bottom_rule)
    return lines


def add_three_line_table(doc: Document, profile: Profile, rows: list[list[TableCell]],
                         header_rows: int, widths: list[int] | None = None) -> etree._Element:
    n_cols = sum(c.colspan for c in rows[0])
    if widths is None:
        each = profile.page.text_width.twips() // n_cols
        widths = [each] * n_cols
    lines = _boundaries(profile, len(rows), header_rows)

    tbl = el(
        "tbl",
        el(
            "tblPr",
            el("tblW", w=sum(widths), type="dxa"),
            el("jc", val="center"),
            el(
                "tblBorders",
                _edge("top", lines[0]),
                _edge("left", None),
                _edge("bottom", lines[-1]),
                _edge("right", None),
                _edge("insideH", None),
                _edge("insideV", None),
            ),
            el("tblLayout", type="fixed"),
        ),
        el("tblGrid", *[el("gridCol", w=w) for w in widths]),
    )
    for r, cells in enumerate(rows):
        trpr = el("trPr", el("cantSplit"))
        if profile.table.row_height is not None:
            trpr.append(el("trHeight", val=profile.table.row_height.twips(), hRule="atLeast"))
        if r < header_rows:
            trpr.append(el("tblHeader"))
        tr = el("tr", trpr)
        col = 0
        for cell in cells:
            width = sum(widths[col : col + cell.colspan])
            col += cell.colspan
            tcpr = el("tcPr", el("tcW", w=width, type="dxa"))
            if cell.colspan > 1:
                tcpr.append(el("gridSpan", val=cell.colspan))
            if cell.vmerge == "restart":
                tcpr.append(el("vMerge", val="restart"))
            elif cell.vmerge == "continue":
                tcpr.append(el("vMerge"))
            tcpr.append(
                el(
                    "tcBorders",
                    _edge("top", lines[r]),
                    _edge("left", None),
                    _edge("bottom", lines[r + 1]),
                    _edge("right", None),
                )
            )
            tcpr.append(el("vAlign", val="center"))
            p = new_paragraph(style_id("table_text"))
            for node in cell.nodes:
                p.append(node)
            tr.append(el("tc", tcpr, p))
        tbl.append(tr)
    keep_rows_together(tbl, profile)
    append_to_body(doc, tbl)
    return tbl


def text_height_pt(profile: Profile) -> float:
    page = profile.page
    return page.height.pt() - page.margin_top.pt() - page.margin_bottom.pt()


def kept_whole(tbl: etree._Element, profile: Profile) -> bool:
    """Whether ``tbl`` is short enough to be kept on one page (profile.table.keep_whole_up_to)."""
    return estimated_height_pt(tbl, profile) <= profile.table.keep_whole_up_to * text_height_pt(profile)


def _text_em(text: str) -> float:
    """Width of ``text`` in ems: a CJK character is one, anything else about half."""
    return sum(1.0 if ord(ch) > 0x2E7F else 0.5 for ch in text)


def estimated_height_pt(tbl: etree._Element, profile: Profile) -> float:
    """A rough height of ``tbl`` (rows only): every row is as high as its fullest cell, wrapped at the cell width,
    one line of table text at least, and no lower than the profile's minimum row height."""
    spec = profile.styles["table_text"]
    line = spec.size * 1.3  # single spacing of a CJK font
    minimum = profile.table.row_height.pt() if profile.table.row_height is not None else 0.0
    total = 0.0
    for row in tbl.findall(W + "tr"):
        tallest = line
        for cell in row.findall(W + "tc"):
            width = cell.find(f"{W}tcPr/{W}tcW")
            dxa = width is not None and width.get(W + "type", "dxa") == "dxa" and width.get(W + "w", "").isdigit()
            width_em = int(width.get(W + "w")) / 20 / spec.size if dxa else 0.0  # unknown width: one line a paragraph
            lines = 0
            for p in cell.findall(W + "p"):
                em = _text_em("".join(t.text or "" for t in p.iter(W + "t")))
                lines += max(1, math.ceil(em / width_em)) if width_em >= 1 else 1
            tallest = max(tallest, lines * line)
        total += max(tallest, minimum)
    return total


def keep_rows_together(tbl: etree._Element, profile: Profile) -> bool:
    """For a short table (profile.table.keep_whole_up_to of the text height at most): ``keepNext`` on the paragraphs of every row
    but the last, so the table is moved to the next page whole instead of being split (the caption already keeps
    with the table). A longer table is left to break where the page ends: moving it whole would leave a large gap.
    Returns whether the rows were kept together.

    Only the rows of ``tbl`` itself: a nested table is part of its cell. The mark goes right after ``pStyle``,
    where the schema wants it; the last row has none, or the table would be held to the paragraph after it."""
    if not kept_whole(tbl, profile):
        return False
    rows = tbl.findall(W + "tr")
    for row in rows[:-1]:
        for cell in row.findall(W + "tc"):
            for p in cell.findall(W + "p"):
                ppr = p.find(W + "pPr")
                if ppr is None:
                    ppr = el("pPr")
                    p.insert(0, ppr)
                if ppr.find(W + "keepNext") is not None:
                    continue
                style = ppr.find(W + "pStyle")
                if style is not None:
                    style.addnext(el("keepNext"))
                else:
                    ppr.insert(0, el("keepNext"))
    return True
