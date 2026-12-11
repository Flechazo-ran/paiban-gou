"""Block-level formatting of a Word draft copy: headings, references, equations, tables, pictures.

Every function changes the paragraph or table in place and leaves its content (text, pictures,
formulas, objects, fields, bookmarks, comment anchors) where it is. Text is changed inside its
own range (``docx_text``), never by deleting a paragraph's content and writing it again.
"""
from __future__ import annotations

import copy
import re
from dataclasses import dataclass, field
from typing import Iterable, Optional

from lxml import etree

from paiban_gou.analyze import docx_patterns as pat
from paiban_gou.analyze.docx_reader import M, W, WP, formula_children, in_textbox, is_on, is_text_box, norm, para_text
from paiban_gou.build.docx_clean import StyleMap, clean_paragraph
from paiban_gou.build.docx_text import (
    delete_range, insert_text_before_first_text, replace_text, segment_text, segments, set_bold, set_size, style_range,
)
from paiban_gou.layout.equations import _cell, _no_border_table, display_math, table_widths, truncation_warning
from paiban_gou.layout.styles import reference_style_id, style_id
from paiban_gou.layout.tables import _boundaries, _edge, keep_rows_together
from paiban_gou.layout.xmlutil import el, tab_run, text_run
from paiban_gou.profile import Profile

#: children of a paragraph that mark a place or a range and have no text of their own
_ANCHORS = {"bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "proofErr", "permStart", "permEnd"}


# ----- headings and titles -------------------------------------------------------------------------

def renumber_heading(p: etree._Element, level: int, label: str, separator: str) -> tuple[str, str]:
    """Replace the hand-typed number of a heading by ``label`` + ``separator``.

    Returns ``(the hand-typed number or "", the heading text without any number)``.
    """
    text = para_text(p)
    number, rest = pat.strip_heading_number(text, level)
    delete_range(p, 0, len(text) - len(rest))
    insert_text_before_first_text(p, f"{label}{separator}")  # inside the bookmark that surrounds the title
    return number, rest.strip()


def retitle(p: etree._Element, text: str) -> None:
    """A fixed title (参考文献, 致谢, 结论): the text is exactly ``text``, written inside the old range."""
    replace_text(p, text)


def split_appendix_title(p: etree._Element) -> tuple[str, str]:
    """Turn the paragraph "附录A 标题" into the paragraph "标题" (the label is cut off); returns ``(letter, title)``.

    The paragraph itself becomes the title, so a hyperlink, bookmark or comment in the title stays with it.
    """
    text = para_text(p)
    match = pat.APPENDIX_RE.match(text.strip())
    lead = len(text) - len(text.lstrip())
    delete_range(p, 0, lead + match.start(2))
    return match.group(1), match.group(2).strip()


# ----- keywords ------------------------------------------------------------------------------------

def bold_keywords_label(p: etree._Element, size_pt: float | None = None) -> None:
    """"关键词：" / "Keywords:" in bold (the rest of the line is not), in ``size_pt`` when given.

    The label is found in the first stretch of text that has any (a bookmark or a field in front of it
    does not shift it), and only that range is split out of its runs.
    """
    for index, segment in enumerate(segments(p)):
        text = segment_text(segment)
        if not text.strip():
            continue
        lead = len(text) - len(text.lstrip())
        match = pat.KEYWORDS_RE.match(text.lstrip()) or pat.KEYWORDS_EN_RE.match(text.lstrip())
        if match:
            style_range(p, index, lead, lead + match.end(), set_bold)
            if size_pt is not None:
                style_range(p, index, lead, lead + match.end(), lambda run: set_size(run, size_pt))
        return


# ----- references ----------------------------------------------------------------------------------

def format_reference(p: etree._Element, profile: Profile, styles: StyleMap, fallback: int) -> int:
    """Style one reference entry and write its ``[n]`` label + tab. Returns the number ``n`` it carries.

    A hand-typed ``[n]`` is kept as it is (the body citations point at it); an entry without one
    (a Word auto-numbered list) gets ``fallback``, its position in the list.
    """
    text = para_text(p)
    match = pat.REFERENCE_LABEL_RE.match(text)
    number = int(match.group(1)) if match else fallback
    clean_paragraph(p, reference_style_id(profile.references.tier_index(number)), styles)
    delete_range(p, 0, match.end() if match else 0)
    ppr = p.find(W + "pPr")
    for node in (tab_run(), text_run(profile.references.label.format(n=number))):
        ppr.addnext(node)
    return number


# ----- equations -----------------------------------------------------------------------------------

@dataclass
class EquationParts:
    """A paragraph that is one formula and (maybe) its number: ``blanks formula blanks number``."""

    formula: etree._Element
    blanks: list[etree._Element] = field(default_factory=list)  # runs of nothing but spaces and tabs
    number_runs: list[etree._Element] = field(default_factory=list)  # runs after the formula
    number: str = ""  # their text without blanks
    anchors: list[etree._Element] = field(default_factory=list)  # bookmarks, comment ranges


def _plain_text_run(node: etree._Element) -> bool:
    # an ``m:rPr`` in a ``w:r`` is what WPS writes after a formula: it has no meaning there
    return node.tag == W + "r" and all(c.tag in (W + "rPr", M + "rPr", W + "t", W + "tab") for c in node)


def equation_parts(p: etree._Element) -> Optional[EquationParts]:
    """The structure of a one-line equation paragraph, or None when it is anything else.

    Exactly one formula node; plain runs of blanks and tabs; after the formula at most a number
    that reads like (2-1), （2-1）, (3), (A-1) or (2.1); bookmarks and comment ranges anywhere.
    A field, a footnote mark, a second formula or text before the formula: None.
    """
    formulas = formula_children(p)
    if len(formulas) != 1:
        return None
    parts = EquationParts(formulas[0])
    seen_formula = False
    for child in p:
        tag = etree.QName(child).localname
        if child.tag == W + "pPr":
            continue
        if child is parts.formula:
            seen_formula = True
        elif tag in _ANCHORS:
            parts.anchors.append(child)
        elif _plain_text_run(child):
            text = "".join(t.text or "" for t in child.iter(W + "t"))
            if not norm(text):
                parts.blanks.append(child)
            elif seen_formula:
                parts.number_runs.append(child)
            else:
                return None
        else:
            return None
    parts.number = norm("".join(t.text or "" for r in parts.number_runs for t in r.iter(W + "t")))
    if parts.number and not pat.EQUATION_NUMBER_RE.match(parts.number):
        return None
    return parts

_GLUED_NUMBER_RE = re.compile(r"（\s*(?:[A-Z]\s*[-.－–]\s*)?\d+(?:\s*[-.－–]\s*\d+)?\s*）$")
_NUMBER_RUN_PARTS = {W + "rPr", M + "rPr", W + "t"}  # what an ``m:r`` holding only a number may have inside
_MATH_RUN_PARTS = {W + "rPr", M + "rPr", M + "t"}


def _split_tab_runs(p: etree._Element, formula: etree._Element) -> None:
    """After the formula, a plain run that holds a tab *and* text (WPS: Tab then （1）) becomes one run per kind.

    The rPr is copied to each new run; the ``m:rPr`` WPS leaves in a ``w:r`` is dropped. Runs that are already
    only tabs or only text are not touched.
    """
    after = False
    for child in list(p):
        if child is formula:
            after = True
            continue
        if not after or not _plain_text_run(child):
            continue
        groups: list[tuple[str, list[etree._Element]]] = []
        for node in child:
            if node.tag not in (W + "t", W + "tab"):
                continue
            if groups and groups[-1][0] == node.tag:
                groups[-1][1].append(node)
            else:
                groups.append((node.tag, [node]))
        if len(groups) < 2:
            continue
        rpr = child.find(W + "rPr")
        previous = child
        for _, nodes in groups:
            part = el("r", *([copy.deepcopy(rpr)] if rpr is not None else []), *nodes)
            previous.addnext(part)
            previous = part
        p.remove(child)


def _number_inside(formula: etree._Element) -> Optional[tuple[etree._Element, list[etree._Element], str]]:
    """``(the m:oMath, the m:r to take out, the number)`` when the formula *ends* in a run that is only a number.

    The run is the last child of the one ``m:oMath``, every ``m:t`` of it together reads as a number, and blank
    runs right before it go with it. A number in a fraction, a script or a bracket, one written together with the
    formula text (``=c（2）``), a formula that would be left empty, or a display formula of several ``m:oMath``: None.
    """
    omaths = [formula] if formula.tag == M + "oMath" else [c for c in formula if c.tag == M + "oMath"]
    if len(omaths) != 1 or (formula.tag == M + "oMathPara" and any(c.tag not in (M + "oMath", M + "oMathParaPr") for c in formula)):
        return None
    omath = omaths[0]
    last = omath[-1] if len(omath) else None
    if last is None or last.tag != M + "r" or not all(c.tag in _MATH_RUN_PARTS for c in last):
        return None
    text = "".join(t.text or "" for t in last.iter(M + "t"))
    if not pat.EQUATION_NUMBER_RE.match(norm(text)):
        return None
    taken = [last]
    for node in reversed(list(omath)[:-1]):
        blank = node.tag == M + "r" and all(c.tag in _MATH_RUN_PARTS for c in node) \
            and not norm("".join(t.text or "" for t in node.iter(M + "t")))
        if not blank:
            break
        taken.append(node)
    if not any(norm(t.text or "") for t in omath.iter(M + "t") if t.getparent() not in taken):
        return None
    return omath, taken, text.strip()


def prepare_equation(p: etree._Element) -> list[tuple[str, str, str]]:
    """Bring a one-formula paragraph into the shape the rest of the program reads: ``formula tab number``.

    1. A run holding a tab and the number (WPS: Tab then （1）) is split into a tab run and a text run.
    2. A number written as the last run *inside* the formula (WPS: （2） typed right after it) is taken out and put
       after the formula behind a tab; blank runs right before it go too. Nothing else of the formula changes.
    3. A number-like ending that stays in the formula (written together with its text, or in a fraction) is not moved.

    Returns ``("moved" | "inside", the number, message)`` for 2 and 3. Running it again on a prepared paragraph does nothing.
    """
    formulas = formula_children(p) if p.tag == W + "p" else []
    if len(formulas) != 1:
        return []
    formula = formulas[0]
    _split_tab_runs(p, formula)
    parts = equation_parts(p)
    if parts is None or parts.number_runs or formula.tag not in (M + "oMath", M + "oMathPara"):
        return []
    found = _number_inside(formula)
    if found is not None:
        omath, taken, number = found
        for node in taken:
            omath.remove(node)
        tab = tab_run()
        formula.addnext(tab)
        tab.addnext(text_run(number))
        return [("moved", number, f"编号{number}写在公式里面，已移到公式外面")]
    texts = [t.text or "" for t in formula.iter(M + "t")]
    glued = _GLUED_NUMBER_RE.search("".join(texts)) if texts else None
    if glued or (texts and pat.EQUATION_NUMBER_RE.match(norm(texts[-1]))):
        shown = glued.group(0) if glued else norm(texts[-1])
        return [("inside", shown, f"公式末尾的「{shown}」像是编号，但它连在公式里（和公式文字连在一起，或在分式、上下标里面），"
                           "程序没有把它移出来，请在 WPS 里把编号放到公式外面")]
    return []


def number_text(number: str, fmt: Optional[str] = "（{chapter}-{n}）") -> tuple[Optional[str], Optional[str]]:
    """``(the number as it should be written, a warning)`` for the typed ``number`` such as ``(2-1)``.

    The brackets are those of ``fmt`` (``numbering.equation``): with the default, a half-width ``(2-1)`` becomes
    ``（2-1）`` (spec 3.3 item 19); with ``({chapter}-{n})`` a full-width one becomes ``(2-1)``. A number written with
    a dot, ``(2.1)``, is left as it is: the text of the thesis refers to it ("式(2.1)") and would not change with it.
    With ``fmt`` None (the school does not number formulas) the number is kept exactly as it was typed.
    """
    if fmt is None:
        return number, None
    match = pat.EQUATION_NUMBER_RE.match(number)
    inner = match.group(1)
    if re.search(r"\d\s*[.]\s*\d", inner):
        return None, (f"公式编号 {number} 用的是点号，和学校要求的{fmt.format(chapter=2, n=1)}不同，没有改"
                      f"（正文里「式{number}」不会跟着变），请统一")
    opening = re.split(r"\{chapter\}|\{n\}", fmt, maxsplit=1)[0]  # with or without {chapter}
    closing = fmt.split("{n}")[-1]
    return f"{opening}{inner}{closing}", None


def has_formula(element: etree._Element) -> bool:
    """Does a paragraph (or a table) hold a formula? An ``equation`` role needs one."""
    paragraphs = [element] if element.tag == W + "p" else list(element.iter(W + "p"))
    return any(formula_children(p) for p in paragraphs)


def layout_equation(p: etree._Element, profile: Profile, styles: StyleMap) -> list[str]:
    """One-line formula with its number: ``<tab> formula <tab> number`` in the equation style (centre tab, right tab).

    Only when the structure is confirmed (:func:`equation_parts`): then the blanks go, one tab is put
    before the formula and one between formula and number, and a half-width number gets full-width
    brackets. Anything else keeps its paragraph as it is, gets the style, and a warning.
    Returns the warnings (empty when nothing needs a second look).
    """
    clean_paragraph(p, style_id("equation"), styles)
    parts = equation_parts(p)
    if parts is None:
        return ["公式段落的结构不是「一个公式、空白或制表符、一个编号」（有域、第二个公式或其他内容），"
                "只套了公式样式，编号和位置没有动，请在 WPS 里核对"]
    warnings: list[str] = []
    if parts.formula.tag == M + "oMathPara":
        if parts.number_runs:
            warnings.append("显示公式（oMathPara）的段落里还有编号文字，没有动，请在 WPS 里核对")
        return warnings
    for blank in parts.blanks:
        p.remove(blank)
    parts.formula.addprevious(tab_run())
    if parts.number_runs:
        text, warning = number_text(parts.number, profile.numbering.equation)
        warnings += [warning] if warning else []
        tab = tab_run()
        parts.formula.addnext(tab)
        if text:
            for run in parts.number_runs:
                p.remove(run)
            tab.addnext(text_run(text))
        else:
            after = tab
            for run in parts.number_runs:
                after.addnext(run)
                after = run
    return warnings


def omml_width_mm(p: etree._Element, profile: Profile) -> Optional[float]:
    """Rough width of the formula of a paragraph: one symbol is ``equation.est_char_width`` wide.

    None when the width cannot be estimated (an equation object such as MathType has no text to count).
    """
    formulas = formula_children(p)
    if not formulas or not all(f.tag in (M + "oMath", M + "oMathPara") for f in formulas):
        return None
    symbols = sum(len("".join(t.itertext())) for f in formulas for t in f.iter(M + "t"))
    return symbols * profile.equation.est_char_width.mm()


def equation_numbers(paragraphs: Iterable[etree._Element], fmt: Optional[str] = "（{chapter}-{n}）") -> list[str]:
    """The numbers (as they will be written) of the formula paragraphs, for the one width of all wide-formula tables."""
    found = []
    for p in paragraphs:
        parts = equation_parts(p) if p.tag == W + "p" else None
        if parts is not None and parts.number:
            text, _ = number_text(parts.number, fmt)
            if text:
                found.append(text)
    return found


def wide_equation_table(p: etree._Element, profile: Profile, styles: StyleMap,
                        numbers: Iterable[str] = ()) -> Optional[tuple[etree._Element, list[str]]]:
    """A numbered formula (or one too wide for the tab layout) in the borderless three-column table (empty | formula | number).

    A formula beside a number in one line is laid out in the *inline* style by Word and WPS (limits of a sum at the
    side, small fractions); alone in its cell it stays a display formula, so it is put in an ``m:oMathPara``.
    Returns ``(the table that replaces the paragraph, warnings)`` (a number written with a dot is kept and reported), or None when the paragraph is not a plain
    "formula + number" paragraph with an ``m:oMath`` or ``m:oMathPara`` (nothing is changed then). The formula and any
    bookmark or comment range go to the middle cell; the number is written like :func:`layout_equation` does.
    ``numbers`` are the numbers of the whole document (:func:`equation_numbers`): the columns follow the longest.
    A formula estimated wider than the middle column gets a truncation warning.
    """
    parts = equation_parts(p)
    if parts is None or parts.formula.tag not in (M + "oMath", M + "oMathPara") or p.find(W + "pPr") is None:
        return None
    text, warning = number_text(parts.number, profile.numbering.equation) if parts.number else (None, None)
    number_nodes = [text_run(text)] if text else [copy.deepcopy(r) for r in parts.number_runs]
    middle = [c for c in p if c.tag != W + "pPr" and c not in parts.blanks and c not in parts.number_runs]
    middle = [display_math(c) if c is parts.formula else c for c in middle]  # in a cell of its own it is a display formula
    widths = table_widths(profile, [*numbers, text or parts.number])
    width = omml_width_mm(p, profile)
    message = truncation_warning(text or parts.number or None, width, widths[1]) if width is not None else None
    table = _no_border_table(widths)
    row = el("tr", el("trPr", el("cantSplit")), _cell(widths[0], "equation_cell", []),
             _cell(widths[1], "equation_cell", middle), _cell(widths[2], "equation_number", number_nodes))
    table.append(row)
    return table, [m for m in (warning, message) if m]


def restyle_equation_table(tbl: etree._Element, profile: Profile, styles: StyleMap) -> list[str]:
    """A formula laid out in a table (formula cell, number cell): no borders, equation cell styles, full-width number.

    The structure is checked first: one row of two or three cells, exactly one formula, the number in
    the last cell as plain text. Otherwise the table is left alone and the warning says so.
    """
    rows = tbl.findall(W + "tr")
    cells = [c for row in rows for c in row.findall(W + "tc")]
    paragraphs = [[p for p in c.findall(W + "p")] for c in cells]
    holding = [i for i, ps in enumerate(paragraphs) if any(formula_children(p) for p in ps)]
    formulas = sum(len(formula_children(p)) for ps in paragraphs for p in ps)  # nodes, not paragraphs: two in one paragraph are two
    number_cell = cells[-1] if cells else None
    number_paragraphs = paragraphs[-1] if cells else []
    number = norm("".join(para_text(p) for p in number_paragraphs))
    valid = (len(rows) == 1 and 2 <= len(cells) <= 3 and formulas == 1 and len(holding) == 1 and holding[0] != len(cells) - 1
             and all(len(ps) == 1 for ps in paragraphs) and (not number or pat.EQUATION_NUMBER_RE.match(number))
             and all(_plain_text_run(c) or etree.QName(c).localname in _ANCHORS or c.tag == W + "pPr"
                     for c in number_paragraphs[0]))
    if not valid:
        return ["公式所在的表格结构不是「一行：（空格）、公式、编号」，没有改动，请在 WPS 里核对"]
    warnings: list[str] = []
    old = tbl.find(W + "tblPr")
    kept = [copy.deepcopy(c) for c in old if etree.QName(c).localname in ("tblW", "tblLayout", "tblCellMar", "tblLook")] \
        if old is not None else []
    new = el("tblPr", *kept)
    new.append(el("jc", val="center"))
    nil = {"val": "nil"}
    new.append(el("tblBorders", *[el(side, **nil) for side in ("top", "left", "bottom", "right", "insideH", "insideV")]))
    _sorted_children(new, _TBLPR_ORDER)
    if old is not None:
        tbl.remove(old)
    tbl.insert(0, new)
    for n, cell in enumerate(cells):
        tcpr = cell.find(W + "tcPr")
        if tcpr is None:
            tcpr = el("tcPr")
            cell.insert(0, tcpr)
        for tag in ("tcBorders", "vAlign"):
            for node in tcpr.findall(W + tag):
                tcpr.remove(node)
        tcpr.append(el("tcBorders", *[el(side, **nil) for side in ("top", "left", "bottom", "right")]))
        tcpr.append(el("vAlign", val="center"))
        _sorted_children(tcpr, _TCPR_ORDER)
        is_number = cell is number_cell
        for p in cell.findall(W + "p"):
            clean_paragraph(p, style_id("equation_number" if is_number else "equation_cell"), styles)
            if is_number and number:
                text, warning = number_text(number, profile.numbering.equation)
                warnings += [warning] if warning else []
                if text:
                    replace_text(p, text)
    return warnings


# ----- pictures ------------------------------------------------------------------------------------

def wide_pictures(p: etree._Element, profile: Profile) -> list[float]:
    """Widths (mm) of the *inline* pictures that are wider than the text block (floating ones are reported elsewhere)."""
    limit = profile.page.text_width.mm()
    widths = [int(e.get("cx", "0")) / 36000 for inline in p.iter(WP + "inline") if not in_textbox(inline) and not _in_text_box_drawing(inline)
              for e in inline.findall(WP + "extent")]
    return [w for w in widths if w > limit + 0.5]


def _in_text_box_drawing(node: etree._Element) -> bool:
    """Is ``node`` part of a drawing that is a text box (the box itself is no picture)?"""
    return any(a.tag == W + "drawing" and is_text_box(a) for a in node.iterancestors())


def floating_pictures(p: etree._Element) -> int:
    return sum(1 for anchor in p.iter(WP + "anchor") if not in_textbox(anchor) and not _in_text_box_drawing(anchor)
               and next(anchor.iter(W + "txbxContent"), None) is None)


# ----- tables --------------------------------------------------------------------------------------

_TBLPR_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize",
                "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook"]
_TCPR_ORDER = ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar",
               "textDirection", "tcFitText", "vAlign", "hideMark"]
_TRPR_ORDER = ["cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter", "cantSplit", "trHeight", "tblHeader",
               "tblCellSpacing", "jc", "hidden"]


def _sorted_children(parent: etree._Element, order: list[str]) -> None:
    rank = {name: n for n, name in enumerate(order)}
    children = sorted(parent, key=lambda c: rank.get(etree.QName(c).localname, len(order)))
    for child in children:
        parent.append(child)


def marked_header_rows(tbl: etree._Element) -> int:
    rows = tbl.findall(W + "tr")
    count = 0
    while count < len(rows) and is_on(rows[count].find(f"{W}trPr/{W}tblHeader")):
        count += 1
    return count


def header_row_count(tbl: etree._Element) -> int:
    """How many leading rows are the header.

    The rows the author marked as header (``tblHeader`` that is on: a ``w:val`` of false/0/off is not a mark); at least one. Then a row is added when the last header row
    groups columns (a cell that spans columns *and* the next row has more cells than this one: the
    sub-headings) or when a vertical merge that starts in the header continues into the next row.
    At least one body row is left.
    """
    rows = tbl.findall(W + "tr")
    count = max(marked_header_rows(tbl), 1)
    while count < len(rows):
        last_cells = rows[count - 1].findall(W + "tc")
        spans = any(c.find(f"{W}tcPr/{W}gridSpan") is not None for c in last_cells)
        more_below = len(rows[count].findall(W + "tc")) > len(last_cells)
        continued = any(
            c.find(f"{W}tcPr/{W}vMerge") is not None and c.find(f"{W}tcPr/{W}vMerge").get(W + "val") != "restart"
            for c in rows[count].findall(W + "tc")
        )
        if not ((spans and more_below) or continued):
            break
        count += 1
    return min(count, max(len(rows) - 1, 1))


#: what may stand in an empty cell: the paragraph properties, anchors, and runs that hold nothing but white space
_BLANK_PARAGRAPH_CHILDREN = {"pPr", "bookmarkStart", "bookmarkEnd", "proofErr", "commentRangeStart", "commentRangeEnd"}


def _cell_is_blank(cell: etree._Element) -> bool:
    """No text, no picture, formula, field, tab or break: only paragraphs of white space (and anchors)."""
    for child in cell:
        if child.tag == W + "tcPr":
            continue
        if child.tag != W + "p":
            return False
        for node in child:
            name = etree.QName(node).localname
            if name in _BLANK_PARAGRAPH_CHILDREN:
                continue
            if name == "r" and all(etree.QName(c).localname in ("rPr", "t") and (c.tag != W + "t" or not (c.text or "").strip())
                                   for c in node):
                continue
            return False
    return True


def group_runs(tbl: etree._Element, header_rows: int) -> list[tuple[int, int]]:
    """The runs of rows ``(first, last)`` whose first-column cells merge: a label cell and the blank cells under it.

    Only the body (not the header rows) and only the first column. A blank cell joins the label above it when its
    row has something in another column. Nothing merges when the first column has fewer than two labels (one group
    is no grouping), or when the table already merges or spans in the first column (the author's structure stays).
    """
    rows = tbl.findall(W + "tr")
    first: list[Optional[etree._Element]] = []
    for row in rows:
        cells = row.findall(W + "tc")
        usable = cells and row.find(f"{W}trPr/{W}gridBefore") is None and row.find(f"{W}tblPrEx") is None
        first.append(cells[0] if usable else None)
    body = range(header_rows, len(rows))
    if any(first[r] is not None and first[r].find(f"{W}tcPr/{W}vMerge") is not None for r in body) \
            or any(first[r] is not None and first[r].find(f"{W}tcPr/{W}gridSpan") is not None for r in body) \
            or any(first[r] is None for r in body):
        return []
    labels = [r for r in body if not _cell_is_blank(first[r])]
    if len(labels) < 2:
        return []
    runs = []
    for start in labels:
        end = start
        while end + 1 < len(rows) and _cell_is_blank(first[end + 1]) \
                and any(not _cell_is_blank(c) for c in rows[end + 1].findall(W + "tc")[1:]):
            end += 1
        if end > start:
            runs.append((start, end))
    return runs


def fit_to_text_width(tbl: etree._Element, profile: Profile) -> Optional[tuple[int, int]]:
    """Make the table as wide as the text block: ``tblW`` is the text width, the layout is fixed, there is no indent, and
    the columns (``gridCol``) and every cell (``tcW``) are scaled in proportion, a table that is wider than the text
    block is made narrower the same way. A floating table is left alone (it has its own position). Returns ``(width
    before, width after)`` in twips, or None when nothing was changed."""
    props = tbl.find(W + "tblPr")
    grid = tbl.find(W + "tblGrid")
    if props is None or grid is None or props.find(W + "tblpPr") is not None:
        return None
    cols = [int(c.get(W + "w") or 0) for c in grid.findall(W + "gridCol")]
    before = sum(cols)
    target = profile.page.text_width.twips()
    if not cols or before <= 0:
        return None
    scaled = [round(c * target / before) for c in cols]
    scaled[-1] += target - sum(scaled)  # rounding goes into the last column: the table is exactly as wide as the text
    for col, width in zip(grid.findall(W + "gridCol"), scaled):
        col.set(W + "w", str(width))
    for row in tbl.findall(W + "tr"):
        trpr = row.find(W + "trPr")
        skipped = trpr.find(W + "gridBefore") if trpr is not None else None
        index = int(skipped.get(W + "val", "0")) if skipped is not None else 0
        for cell in row.findall(W + "tc"):
            tcpr = cell.find(W + "tcPr")
            if tcpr is None:
                tcpr = el("tcPr")
                cell.insert(0, tcpr)
            span = tcpr.find(W + "gridSpan")
            n = int(span.get(W + "val", "1")) if span is not None else 1
            for old in tcpr.findall(W + "tcW"):
                tcpr.remove(old)
            tcpr.append(el("tcW", w=sum(scaled[index:index + n]), type="dxa"))
            _sorted_children(tcpr, _TCPR_ORDER)
            index += n
    for tag in ("tblW", "tblInd", "tblLayout"):
        for old in props.findall(W + tag):
            props.remove(old)
    props.append(el("tblW", w=target, type="dxa"))
    props.append(el("tblInd", w=0, type="dxa"))
    props.append(el("tblLayout", type="fixed"))
    _sorted_children(props, _TBLPR_ORDER)
    return before, target


def restyle_table(tbl: etree._Element, profile: Profile, styles: StyleMap, *, merged: Optional[list[int]] = None) -> int:
    """Three-line borders, centred table, one cell style (cell text size comes from the style).

    Only what the spec lists changes (6.1): the borders (table and every cell), the alignment, the cell
    paragraph style; plus the table style reference (the style sheet is replaced) and ``tblHeader`` on
    the header rows (7). Floating position, indent, widths, merges and content stay, unless the profile asks for tables as
    wide as the text (``table.width: text``: ``fit_to_text_width``). Shading goes: no background colour in a table (the user's decision).
    Returns the number of header rows that were used.

    The body's first column is the one structural change (a thesis convention): a group label written on
    the first row of its group only is merged down over the blank cells under it (``vMerge``), centred in the cell
    like every cell of the table (the cell style is centred, ``vAlign`` is centre). The rules follow the merged
    block: no line inside it, and the cells of the block carry the top rule of its first row and the
    bottom rule of its last row. ``merged``, when given, receives the number of blank cells merged (once per table
    that was changed), so the caller can warn.
    """
    rows = tbl.findall(W + "tr")
    header_rows = header_row_count(tbl)
    block_of: dict[int, tuple[int, int]] = {}
    count = 0
    for start, end in group_runs(tbl, header_rows):
        for r in range(start, end + 1):
            block_of[r] = (start, end)
            if r > start:
                count += 1
    if merged is not None and count:
        merged.append(count)
    lines = _boundaries(profile, len(rows), header_rows)
    old = tbl.find(W + "tblPr")
    kept = [copy.deepcopy(c) for c in old if etree.QName(c).localname not in ("tblStyle", "tblBorders", "jc", "shd")] \
        if old is not None else []
    new = el("tblPr", *kept)
    if new.find(W + "tblpPr") is None:  # a floating table is positioned by its own properties
        new.append(el("jc", val="center"))
    new.append(el("tblBorders", _edge("top", lines[0]), _edge("left", None), _edge("bottom", lines[-1]),
                  _edge("right", None), _edge("insideH", None), _edge("insideV", None)))
    _sorted_children(new, _TBLPR_ORDER)
    if old is not None:
        tbl.remove(old)
    tbl.insert(0, new)
    for r, row in enumerate(rows):
        trpr = row.find(W + "trPr")
        for mark in (trpr.findall(W + "tblHeader") if trpr is not None else []):
            trpr.remove(mark)  # written again below for the header rows, plain (no value)
        if r < header_rows:
            if trpr is None:
                trpr = el("trPr")
                anchor = row.find(W + "tblPrEx")
                if anchor is not None:
                    anchor.addnext(trpr)
                else:
                    row.insert(0, trpr)
            trpr.append(el("tblHeader"))
            _sorted_children(trpr, _TRPR_ORDER)
        if profile.table.row_height is not None:  # the school's minimum row height replaces the draft's
            if trpr is None:
                trpr = el("trPr")
                anchor = row.find(W + "tblPrEx")
                if anchor is not None:
                    anchor.addnext(trpr)
                else:
                    row.insert(0, trpr)
            for old_height in trpr.findall(W + "trHeight"):
                trpr.remove(old_height)
            trpr.append(el("trHeight", val=profile.table.row_height.twips(), hRule="atLeast"))
            _sorted_children(trpr, _TRPR_ORDER)
        for cell in row.findall(W + "tc"):
            tcpr = cell.find(W + "tcPr")
            if tcpr is None:
                tcpr = el("tcPr")
                cell.insert(0, tcpr)
            for tag in ("tcBorders", "vAlign"):
                for node in tcpr.findall(W + tag):
                    tcpr.remove(node)
            top, bottom = lines[r], lines[r + 1]
            if r in block_of and cell is row.find(W + "tc"):  # the first cell of a merged block
                start, end = block_of[r]
                top, bottom = lines[start], lines[end + 1]
                for node in tcpr.findall(W + "vMerge"):
                    tcpr.remove(node)
                tcpr.append(el("vMerge", val="restart") if r == start else el("vMerge"))
            tcpr.append(el("tcBorders", _edge("top", top), _edge("left", None),
                           _edge("bottom", bottom), _edge("right", None)))
            tcpr.append(el("vAlign", val="center"))
            _sorted_children(tcpr, _TCPR_ORDER)
    for p in tbl.iter(W + "p"):
        if not in_textbox(p):
            clean_paragraph(p, style_id("table_text"), styles, keep_numbering=True)
    if profile.table.width == "text":
        fit_to_text_width(tbl, profile)
    keep_rows_together(tbl, profile)
    for shading in list(tbl.iter(W + "shd")):  # cells, rows (tblPrEx), nested tables: no background colour
        shading.getparent().remove(shading)
    return header_rows
