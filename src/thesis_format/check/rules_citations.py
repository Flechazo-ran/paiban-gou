"""Citation check (spec 8): order of first citation, text against list, headings, superscript."""
from __future__ import annotations

from typing import Iterator

from lxml import etree

from thesis_format.analyze import docx_patterns as pat
from thesis_format.analyze.docx_reader import W, text_items
from thesis_format.check.context import Block, Context
from thesis_format.check.report import ERROR, WARNING
from thesis_format.layout.citations import CITATION_RE, citation_numbers, is_reversed_range

_HEADINGS = {"heading_1", "heading_2", "heading_3", "conclusion", "references_heading", "acknowledgement",
             "appendix_heading", "appendix_title"}
#: where a citation counts (a table caption may carry one, spec 3.2; the old contents list and the reference list do not count)
_SCANNED = {"body", "list_item", "abstract", "abstract_en", "figure_caption", "table_caption", "table", "symbol_table"}


def _paragraphs(ctx: Context, block: Block, scanned: set) -> Iterator[etree._Element]:
    """The paragraphs of a block, each followed by the footnotes it refers to (a footnote is scanned once, where it is
    first referred to: its citations count once and are reported once)."""
    for p in block.paragraphs():
        yield p
        for ref in p.iter(W + "footnoteReference"):
            note_id = ref.get(W + "id")
            if note_id not in scanned:
                scanned.add(note_id)
                yield from ctx.footnote_paragraphs(note_id)


def _marks(p: etree._Element) -> Iterator[tuple[str, list[etree._Element]]]:
    """Every citation mark of a paragraph with the runs that hold its characters."""
    pieces = text_items(p)
    text = "".join(t for _, t in pieces)
    owners = [node.getparent() for node, t in pieces for _ in t]
    for match in CITATION_RE.finditer(text):
        yield match.group(0), list(dict.fromkeys(owners[match.start():match.end()]))


class _Order:
    """The numbers have to be cited for the first time as 1, 2, 3 ... One mistake (a number cited too early) would make
    every later first citation of a smaller number wrong too, so only the first deviation is reported, and the numbers
    that trail behind it are merged into one finding."""

    def __init__(self) -> None:
        self.seen: set[int] = set()
        self.biggest = 0
        self.jump: int | None = None  # the number that was cited too early
        self.late: list[int] = []  # smaller numbers whose first citation came after it
        self.late_where = ""

    def first_cited(self, n: int, where: str, report) -> None:
        expected = next(i for i in range(1, n + 2) if i not in self.seen)  # the smallest number not cited yet
        self.seen.add(n)
        if self.jump is None:
            if n > expected:
                self.jump = n
                before = f"前面引用到的最大编号是 [{self.biggest}]" if self.biggest else "前面还没有引用"
                report.add(ERROR, "citation.order", f"引用 [{n}] 跳号：{before}，应先引用 [{expected}]", where)
        elif n < self.jump:
            self.late_where = self.late_where or where
            self.late.append(n)
        self.biggest = max(self.biggest, n)

    def finish(self, report) -> None:
        if not self.late:
            return
        parts = []
        for n in sorted(self.late):
            if parts and n == parts[-1][1] + 1:
                parts[-1][1] = n
            else:
                parts.append([n, n])
        shown = "、".join(f"[{a}]" if a == b else f"[{a}]～[{b}]" for a, b in parts)
        report.add(ERROR, "citation.order", f"{shown} 的首次引用都在 [{self.jump}] 之后，编号要按第一次出现的顺序递增", self.late_where)


def check_citations(ctx: Context) -> None:
    if not ctx.has_roles:
        return
    report = ctx.report
    cited: dict[int, str] = {}  # reference number -> where it is first cited
    order = _Order()
    scanned: set = set()  # ids of the footnotes already scanned
    for block in ctx.blocks:
        if block.role in _HEADINGS:
            for p in block.paragraphs():
                for match in CITATION_RE.finditer("".join(t for _, t in text_items(p))):
                    report.add(ERROR, "citation.in_heading", f"标题里不能有引用：{match.group(0)}", block.where)
            continue
        if block.role not in _SCANNED:
            continue
        for p in _paragraphs(ctx, block, scanned):
            for mark, runs in _marks(p):
                if is_reversed_range(mark):
                    report.add(ERROR, "citation.reversed_range", f"引用 {mark} 的范围写反了", block.where)
                    continue
                if not all(ctx.resolver.run_format(r, p).superscript for r in runs):
                    report.add(ERROR, "citation.not_superscript", f"引用 {mark} 没有设成上标", block.where)
                for n in citation_numbers(mark):
                    if n not in cited:
                        cited[n] = block.where
                        order.first_cited(n, block.where, report)
    order.finish(report)
    _check_list(ctx, cited)


def _check_list(ctx: Context, cited: dict[int, str]) -> None:
    report = ctx.report
    entries = [b for b in ctx.blocks if b.role == "reference_item"]
    if not entries:
        if cited:
            report.add(WARNING, "citation.no_list", "没有找到参考文献列表，没法核对引用编号和文献条数")
        return
    labels = []
    for i, entry in enumerate(entries, start=1):
        match = pat.REFERENCE_LABEL_RE.match(entry.text)
        labels.append(int(match.group(1)) if match else None)
        if labels[-1] != i:
            shown = f"[{labels[-1]}]" if labels[-1] else "没有编号"
            report.add(ERROR, "reference.numbering", f"参考文献列表的编号不连续：第 {i} 条是{shown}", entry.where)
    listed = {n for n in labels if n}
    for n, where in cited.items():
        if n in listed:
            continue
        if n > len(entries):
            report.add(ERROR, "citation.out_of_range", f"引用编号 [{n}] 超出文献条数（共 {len(entries)} 条）", where)
        else:
            report.add(ERROR, "citation.missing_entry", f"引用了 [{n}]，参考文献列表里没有这一条", where)
    for entry, label in zip(entries, labels):
        if label and label not in cited:
            report.add(ERROR, "citation.uncited", f"参考文献 [{label}] 没有在正文里被引用", entry.where)
