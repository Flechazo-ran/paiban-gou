"""Display equations: centred formula with a right-aligned number.

Normal layout: one paragraph with a centre tab (75 mm) and a right tab (150 mm),
``<tab> formula <tab> number``. A formula wider than ``equation.wide_threshold``
no longer fits that layout, so it is placed in a borderless 3-column table
(empty | formula | number).
"""
from __future__ import annotations

import re

from docx.document import Document
from docx.oxml.ns import qn
from lxml import etree

from thesis_format.layout.styles import EQUATION_GAP_ID, style_id
from thesis_format.layout.xmlutil import append_to_body, el, new_paragraph, tab_run, text_run
from thesis_format.math.latex_to_omml import UnsupportedMath, latex_to_omml
from thesis_format.profile import Profile
from thesis_format.report import BuildWarning

RED = "FF0000"
_STYLED = {"text", "mathrm", "mathbf", "mathit", "mathcal", "mathbb", "operatorname", "boldsymbol", "bm"}
_FRAC = {"frac", "dfrac", "tfrac", "binom"}


# ----- width estimate (heuristic; the real width needs a renderer) ----------

def _group(s: str, i: int) -> tuple[str, int]:
    while i < len(s) and s[i].isspace():
        i += 1
    if i >= len(s):
        return "", i
    if s[i] != "{":
        return s[i], i + 1
    depth, j = 0, i
    while j < len(s):
        depth += {"{": 1, "}": -1}.get(s[j], 0)
        j += 1
        if depth == 0:
            return s[i + 1 : j - 1], j
    return s[i + 1 :], len(s)


def _row_units(s: str) -> float:
    i, total = 0, 0.0
    while i < len(s):
        c = s[i]
        if c == "\\":
            m = re.match(r"\\([A-Za-z]+|.)", s[i:])
            if m is None:  # a lone trailing backslash
                break
            name = m.group(1)
            i += len(m.group(0))
            if name in _FRAC:
                a, i = _group(s, i)
                b, i = _group(s, i)
                total += max(units(a), units(b))
            elif name == "sqrt":
                if i < len(s) and s[i] == "[":
                    close = s.find("]", i)
                    i = close + 1 if close != -1 else len(s)  # unclosed "[": ignore the rest
                a, i = _group(s, i)
                total += units(a) + 1
            elif name in _STYLED:
                a, i = _group(s, i)
                total += units(a)
            elif name in ("begin", "end"):
                _, i = _group(s, i)
            elif name in ("left", "right", "big", "Big", "bigg", "Bigg", ",", ";", ":", "!", " "):
                if name in ("left", "right"):
                    total += 0.5
            elif name == "quad":
                total += 1.5
            elif name == "qquad":
                total += 3
            else:
                total += 1
        elif c in "^_":
            a, i = _group(s, i + 1)
            total += 0.7 * units(a)
        elif c.isspace() or c in "{}&":
            i += 1
        else:
            total += 1
            i += 1
    return total


def units(latex: str) -> float:
    """Width of the widest row, in symbol units (one symbol = one unit)."""
    rows = re.split(r"\\\\", latex)
    return max(_row_units(r) for r in rows)


def estimate_width_mm(latex: str, profile: Profile) -> float:
    return units(latex) * profile.equation.est_char_width.mm()


def is_wide(latex: str, profile: Profile) -> bool:
    return estimate_width_mm(latex, profile) > profile.equation.wide_threshold.mm()


# ----- conversion with fallback ---------------------------------------------

def math_nodes(latex: str, *, display: bool, location: str,
               warnings: list[BuildWarning]) -> tuple[list[etree._Element], bool]:
    """``(nodes, converted)``: OMML for ``latex``, or on failure the original text in red and a warning."""
    try:
        return [latex_to_omml(latex, display=display)], True
    except UnsupportedMath as exc:
        warnings.append(
            BuildWarning(
                "math",
                f"公式无法转换（不支持 {exc.node}），已保留 LaTeX 原文并标红，请在 WPS 里手动输入：{latex.strip()}",
                location,
            )
        )
        shown = f"$${latex.strip()}$$" if display else f"${latex.strip()}$"
        return [text_run(shown, color=RED)], False


# ----- layout -----------------------------------------------------------------

def _no_border_table(widths_twips: list[int]) -> etree._Element:
    nil = {"val": "nil"}
    # zero left/right cell margins: the number in the right column then ends exactly at the
    # right edge of the text block (like the right tab stop) and a long number keeps its line
    no_margin = el("tblCellMar", el("left", w=0, type="dxa"), el("right", w=0, type="dxa"))
    return el(
        "tbl",
        el(
            "tblPr",
            el("tblW", w=sum(widths_twips), type="dxa"),
            el("jc", val="center"),
            el("tblBorders", *[el(side, **nil) for side in ("top", "left", "bottom", "right", "insideH", "insideV")]),
            el("tblLayout", type="fixed"),
            no_margin,
        ),
        el("tblGrid", *[el("gridCol", w=w) for w in widths_twips]),
    )


def _cell(width: int, style_key: str, nodes: list[etree._Element]) -> etree._Element:
    p = new_paragraph(style_id(style_key))
    for node in nodes:
        p.append(node)
    tc_borders = el("tcBorders", *[el(side, val="nil") for side in ("top", "left", "bottom", "right")])
    return el("tc", el("tcPr", el("tcW", w=width, type="dxa"), tc_borders, el("vAlign", val="center")), p)


def add_equation(doc: Document, profile: Profile, latex: str, number: str | None, *,
                 location: str, warnings: list[BuildWarning]) -> None:
    nodes, converted = math_nodes(latex, display=True, location=location, warnings=warnings)
    # the width estimate is meaningless for text that failed to convert: keep the normal layout
    if not (converted and is_wide(latex, profile)):
        p = new_paragraph(style_id("equation"))
        p.append(tab_run())
        for node in nodes:
            p.append(node)
        if number:
            p.append(tab_run())
            p.append(text_run(number))
        append_to_body(doc, p)
        return

    body = doc.element.body
    previous = [c for c in body if c.tag != qn("w:sectPr")][-1:] or [None]
    if previous[0] is not None and previous[0].tag == qn("w:tbl"):
        # two adjacent tables would be merged into one by Word: separate them with a 1 pt paragraph
        append_to_body(doc, new_paragraph(EQUATION_GAP_ID))
    widths = [w.twips() for w in profile.equation.table_widths]
    table = _no_border_table(widths)
    number_nodes = [text_run(number)] if number else []
    table.append(
        el(
            "tr",
            el("trPr", el("cantSplit")),
            _cell(widths[0], "equation_cell", []),
            _cell(widths[1], "equation_cell", nodes),
            _cell(widths[2], "equation_number", number_nodes),
        )
    )
    append_to_body(doc, table)
