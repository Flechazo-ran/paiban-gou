"""续表: split the tables that break across pages, using a PDF exported from the very same file.

Where a page ends is known only once WPS or Word has laid the document out, so this is a step after the build: the
user opens the formatted copy, updates the fields, exports a PDF, and this module reads from that PDF on which page
each row of each table landed. A table that breaks is cut into two at the first row of the next page: the upper part
gets the bottom rule, the lower part a line of its own (numbering.table_continued, on a new page) and a copy of the
header rows.

The cut adds a line on the next page, so what follows in the same section moves down and the later breaks of that
section are no longer where the PDF says. Only the first break of each section is made; the others wait for a new PDF
(``ContinuedResult.deferred``). Sections start on a new page, so a cut never moves the breaks of another section.

The file may have been saved by WPS, which renames the style ids (TableText becomes 31): tables are found by their
header rows (``w:tblHeader``) and the label in the paragraph above them, styles by their names.
"""
from __future__ import annotations

import copy
import io
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

from docx import Document
from lxml import etree

from paiban_gou.analyze import docx_patterns as pat
from paiban_gou.analyze.docx_reader import W, norm, para_text
from paiban_gou.build.docx_blocks import marked_header_rows
from paiban_gou.contents import UPDATE_HOW
from paiban_gou.errors import BuildError
from paiban_gou.layout.styles import STYLE_IDS, _style
from paiban_gou.layout.tables import _edge, _eighths
from paiban_gou.layout.xmlutil import el, text_run
from paiban_gou.profile import Profile

#: the ends of a match: a row is searched by its whole text, then by its longest cell
_MIN_FRAGMENT = 2
#: no lone row: fewer body rows than this at the foot of a page moves the whole table to the next page, and fewer at
#: the top of the next page cuts the table that many rows earlier (cutting earlier always fits)
MIN_ROWS = 2


@dataclass
class Split:
    label: str  # 表5.1
    page: int  # the page the rest of the table starts on (1-based, as WPS counts the pages of the PDF)
    rows_before: int  # rows of the body (not the header) left on the page before
    rows_after: int


@dataclass
class ContinuedResult:
    output: Optional[Path]  # None: nothing was written (no table breaks)
    splits: list[Split] = field(default_factory=list)
    moved: list[str] = field(default_factory=list)  # labels of tables moved whole to the next page
    deferred: list[str] = field(default_factory=list)  # labels of tables that break but wait for a new PDF
    not_found: list[str] = field(default_factory=list)  # labels of tables the PDF does not show


# -- reading the PDF ------------------------------------------------------------------------------------------------

def pdf_pages(path: Path) -> list[str]:
    """The text of each page, without any whitespace."""
    from pypdf import PdfReader  # imported here: only this command needs it

    try:
        reader = PdfReader(str(path))
        return [norm(page.extract_text() or "") for page in reader.pages]
    except Exception as exc:  # pypdf raises many kinds; the user only needs to know the file cannot be read
        raise BuildError(f"读不了 PDF {path.name}（{exc}）。请用 WPS 或 Word 重新「输出为 PDF」再试") from exc


class _Text:
    """All pages in one string, with the page of every position."""

    def __init__(self, pages: list[str]):
        self.text = "".join(pages)
        self.starts = []
        at = 0
        for page in pages:
            self.starts.append(at)
            at += len(page)

    def page_of(self, pos: int) -> int:
        page = 0
        for n, start in enumerate(self.starts):
            if start <= pos:
                page = n
        return page + 1

    def find(self, needle: str, start: int) -> Optional[tuple[int, int]]:
        if len(needle) < _MIN_FRAGMENT:
            return None
        pos = self.text.find(needle, start)
        return None if pos < 0 else (pos, pos + len(needle))


# -- the tables of the document -------------------------------------------------------------------------------------

@dataclass
class _Table:
    element: etree._Element
    label: str  # 表5.1
    title: str  # the caption without its label: 数据集统计
    section: int
    header: int  # header rows
    continues: bool  # the rest of a table already split (a continuation line above it)
    lead: Optional[etree._Element]  # the caption or continuation paragraph above it


def _text(node: etree._Element) -> str:
    return "".join(t.text or "" for t in node.iter(W + "t"))


def _label_regex(fmt: str) -> re.Pattern:
    from paiban_gou.check.rules_numbering import label_regex

    return label_regex(fmt)


def _tables(doc, profile: Profile) -> list[_Table]:
    body = doc.element.body
    caption_rx = _label_regex(profile.numbering.table)
    found: list[_Table] = []
    section = 0
    previous: Optional[etree._Element] = None  # the last paragraph with text
    last_label, last_title = "", ""
    for child in body:
        if child.tag == W + "p":
            if child.find(f"{W}pPr/{W}sectPr") is not None:
                section += 1
            if norm(_text(child)):
                previous = child
            continue
        if child.tag != W + "tbl" or marked_header_rows(child) == 0:
            continue
        rows = child.findall(W + "tr")
        header = marked_header_rows(child)
        if header >= len(rows):
            continue
        lead_text = norm(para_text(previous)) if previous is not None else ""
        if pat.CONTINUED_RE.match(lead_text) and last_label:
            found.append(_Table(child, last_label, last_title, section, header, True, previous))
        else:
            match = caption_rx.match(lead_text)
            if not match:
                continue  # a table without a caption above it (the symbol list): not numbered, left alone
            last_label = match.group(0)
            last_title = _after_label(para_text(previous), len(last_label))
            found.append(_Table(child, last_label, last_title, section, header, False, previous))
        previous = None
    return found


def _after_label(text: str, chars: int) -> str:
    """``text`` after its first ``chars`` characters that are not blank (the label), stripped: the caption's title,
    with the spaces inside it kept (Smart Grid, not SmartGrid)."""
    seen = 0
    for pos, ch in enumerate(text):
        if seen == chars:
            return text[pos:].strip()
        if not ch.isspace():
            seen += 1
    return ""


def _row_keys(row: etree._Element) -> list[str]:
    """What to look for in the PDF for one row: its whole text, then its cells from the longest."""
    cells = [norm(_text(c)) for c in row.findall(W + "tc")]
    whole = "".join(cells)
    return [whole] + sorted((c for c in cells if c and c != whole), key=len, reverse=True)


def _locate(text: _Text, table: _Table, start: int) -> tuple[Optional[list[int]], int]:
    """The page of each row of ``table`` (None when a row is not in the PDF), and where the search goes on."""
    if table.lead is not None:
        hit = text.find(norm(para_text(table.lead)), start)
        if hit:
            start = hit[1]
    pages = []
    for row in table.element.findall(W + "tr"):
        hit = None
        for key in _row_keys(row):
            hit = text.find(key, start)
            if hit:
                break
        if hit is None:
            return None, start
        pages.append(text.page_of(hit[0]))
        start = hit[1]
    return pages, start


# -- changing the document ------------------------------------------------------------------------------------------

def _grid_columns(row: etree._Element) -> list[tuple[int, etree._Element]]:
    out, col = [], 0
    for cell in row.findall(W + "tc"):
        out.append((col, cell))
        span = cell.find(f"{W}tcPr/{W}gridSpan")
        col += int(span.get(W + "val", "1")) if span is not None else 1
    return out


def _set_bottom(row: etree._Element, eighths: int) -> None:
    for cell in row.findall(W + "tc"):
        tcpr = cell.find(W + "tcPr")
        if tcpr is None:
            tcpr = el("tcPr")
            cell.insert(0, tcpr)
        borders = tcpr.find(W + "tcBorders")
        if borders is None:
            borders = el("tcBorders")
            tcpr.append(borders)
        new = _edge("bottom", eighths)
        old = borders.find(W + "bottom")
        if old is not None:
            old.addprevious(new)
            borders.remove(old)
        else:
            after = borders.find(W + "right") if borders.find(W + "right") is not None else borders.find(W + "end")
            if after is not None:
                after.addprevious(new)
            else:
                borders.append(new)


def _strip_anchors(node: etree._Element) -> None:
    """A copy of the header rows must not repeat bookmarks or comment ranges (their ids would clash)."""
    for tag in ("bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "commentReference"):
        for mark in list(node.iter(W + tag)):
            parent = mark.getparent()
            if tag == "commentReference" and parent.tag == W + "r":
                parent.getparent().remove(parent)
            else:
                parent.remove(mark)


def _restart_merges(first: etree._Element, above: list[etree._Element]) -> None:
    """A vertical merge that went on across the cut starts again in the first row of the rest, with its text."""
    for col, cell in _grid_columns(first):
        merge = cell.find(f"{W}tcPr/{W}vMerge")
        if merge is None or merge.get(W + "val") == "restart":
            continue
        source = None
        for row in reversed(above):
            for c, other in _grid_columns(row):
                if c == col:
                    m = other.find(f"{W}tcPr/{W}vMerge")
                    if m is None or m.get(W + "val") == "restart":
                        source = other
                    break
            if source is not None:
                break
        merge.set(W + "val", "restart")
        if source is not None:
            for p in list(cell.findall(W + "p")):
                cell.remove(p)
            for p in source.findall(W + "p"):
                cell.append(copy.deepcopy(p))
            _strip_anchors(cell)


def _style_id_by_name(doc, name: str) -> Optional[str]:
    for style in doc.styles.element.findall(W + "style"):
        title = style.find(W + "name")
        if title is not None and title.get(W + "val") == name:
            return style.get(W + "styleId")
    return None


def _continued_style(doc, profile: Profile) -> str:
    """The id of the continuation line's style in this file; written into it when the file has none."""
    key = profile.style_key("table_continued")
    spec = profile.styles[key]
    found = _style_id_by_name(doc, spec.name)
    if found:
        return found
    taken = {s.get(W + "styleId") for s in doc.styles.element.findall(W + "style")}
    sid, n = STYLE_IDS["table_continued"], 2
    while sid in taken:
        sid, n = f"{STYLE_IDS['table_continued']}{n}", n + 1
    doc.styles.element.append(_style(sid, spec, profile, based_on=None))
    return sid


def _continuation_line(doc, profile: Profile, label: str, title: str) -> etree._Element:
    fmt = profile.numbering.table_continued
    number = label
    prefix = profile.numbering.table.split("{", 1)[0]
    if prefix and number.startswith(prefix):
        number = number[len(prefix):]
    text = fmt.format(label=label, number=number, title=title)
    p = el("p", el("pPr", el("pStyle", val=_continued_style(doc, profile)), el("pageBreakBefore")))
    p.append(text_run(text))
    return p


def _split(doc, profile: Profile, table: _Table, cut: int) -> None:
    """Cut ``table`` before its row ``cut`` (counted with the header rows)."""
    tbl = table.element
    rows = tbl.findall(W + "tr")
    rest = el("tbl")
    for child in tbl:
        if child.tag in (W + "tblPr", W + "tblGrid"):
            rest.append(copy.deepcopy(child))
    for row in rows[:table.header]:
        header = copy.deepcopy(row)
        _strip_anchors(header)
        rest.append(header)
    for row in rows[cut:]:
        rest.append(row)  # moved, with everything in it
    _restart_merges(rows[cut], rows[table.header:cut])
    _set_bottom(rows[cut - 1], _eighths(profile.table.bottom_rule))
    line = _continuation_line(doc, profile, table.label, table.title)
    tbl.addnext(line)
    line.addnext(rest)


def _move_whole(table: _Table) -> None:
    """Only the header fits on the page: the caption (or continuation line) starts the next page instead."""
    lead = table.lead
    ppr = lead.find(W + "pPr")
    if ppr is None:
        ppr = el("pPr")
        lead.insert(0, ppr)
    if ppr.find(W + "pageBreakBefore") is None:
        style = ppr.find(W + "pStyle")
        mark = el("pageBreakBefore")
        if style is not None:
            style.addnext(mark)
        else:
            ppr.insert(0, mark)


# -- the whole step -------------------------------------------------------------------------------------------------

def continue_tables(source: Path, pdf: Path, profile: Profile, output: Path) -> ContinuedResult:
    """Split the tables of ``source`` that break in ``pdf``; write ``output`` when something changed."""
    if profile.numbering.table_continued is None:
        raise BuildError(f"{profile.name} 的配置没有写续表的写法（numbering.table_continued），程序不知道怎么写续表标题")
    doc = Document(io.BytesIO(source.read_bytes()))
    tables = _tables(doc, profile)
    result = ContinuedResult(None)
    if not tables:
        return result
    text = _Text(pdf_pages(pdf))
    start = 0
    cut_sections: set[int] = set()
    plans = []
    for table in tables:
        pages, after = _locate(text, table, start)
        if pages is None:
            result.not_found.append(table.label)
            continue
        start = after
        body = pages[table.header:]
        breaks = [n for n in range(1, len(body)) if body[n] > body[n - 1]]
        if body and pages[table.header - 1] < body[0]:  # the header alone at the foot of a page
            breaks = [0]
        if not breaks:
            continue
        if table.section in cut_sections:
            result.deferred.append(table.label)
            continue
        cut_sections.add(table.section)
        plans.append((table, breaks[0], body))
        if len(breaks) > 1:  # longer than two pages: the next cut is made from a new PDF
            result.deferred.append(table.label)
    if len(result.not_found) == len(tables):
        raise BuildError(f"在 {pdf.name} 里一张表也没找到，它和 {source.name} 对不上。"
                         f"请用 WPS 打开 {source.name}，{UPDATE_HOW}后「输出为 PDF」，再运行一遍")
    for table, at, body in plans:
        if 0 < at < MIN_ROWS:  # a header and one row at the foot of a page: the whole table goes on
            at = 0
        elif len(body) - at < MIN_ROWS and at - (MIN_ROWS - (len(body) - at)) >= MIN_ROWS:
            at -= MIN_ROWS - (len(body) - at)  # one row alone on the next page: cut earlier, so two go there
        if at == 0:
            _move_whole(table)
            result.moved.append(table.label)
        else:
            _split(doc, profile, table, table.header + at)
            result.splits.append(Split(table.label, body[at], at, len(body) - at))
    if plans:
        output.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(output))
        result.output = output
    return result
