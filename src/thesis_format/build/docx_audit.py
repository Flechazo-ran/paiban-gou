"""Check, after a build, that the text of the draft is all in the output: no paragraph lost, added, changed or moved.

``python -m thesis_format.build.docx_audit structure.json output.docx [--lists figures,tables]`` prints every difference
and exits with 1 when there is any (0 when the text is the same). The expected order is the one the build writes: the
abstract and the English abstract, the symbol list, the chapters, then the references, appendices and acknowledgement
as the profile orders them. Headings, reference entries, equations and the generated pages are not compared:
the build changes them on purpose.

What the audit covers, and what it does not (it prints this too, so "一致" is not read as "everything is the same"):
it compares the *text* of paragraphs and of table cells. Pictures, formulas, embedded objects and the anchors
(bookmarks, comment ranges, hyperlinks, notes) are not text: ``build`` checks those with ``verify_package`` and the
relationship checks, and a person looks at them in WPS.
"""
from __future__ import annotations

import argparse
import difflib
import sys
from pathlib import Path

from docx import Document

from thesis_format.analyze.docx_reader import BLOCK_TAGS, W, in_textbox, para_text
from thesis_format.build.from_docx import _collect_items, _group, _split_front
from thesis_format.profile import Profile, load_profile
from thesis_format.structure import load_structure, resolve_source

#: roles whose paragraph text the build leaves as it is, and the styles they get
TEXT_ROLES = ("body", "list_item", "abstract", "abstract_en", "keywords", "keywords_en", "figure_caption", "table_caption")
TEXT_STYLES = {"ThesisBody", "ThesisBodyMath", "ThesisBodyAfterTable", "ThesisAppendixBody", "ThesisKeywords",
               "FigureCaption", "TableCaption"}


def _cells(table) -> list[str]:
    return [para_text(p) for p in table.iter(W + "p") if not in_textbox(p)]


def expected_in_output_order(structure_path: Path, profile: Profile, lists: list[str] | None = None):
    """``(paragraph texts, table cell texts per table)`` the output should hold, in the order the build writes them."""
    structure = load_structure(structure_path)
    doc = Document(str(resolve_source(structure, structure_path)))
    blocks = [c for c in doc.element.body if c.tag in BLOCK_TAGS]
    kept, _, _ = _collect_items(structure, blocks, doc)
    lists = list(structure.options.lists if lists is None else lists)
    front, rest = _split_front(kept)
    units = _group(rest)
    ordered = []  # lists of items, in output order
    for key in profile.front_order:
        if key in front:
            ordered.append(front[key])
        elif key == "symbols" and "symbols" in lists:
            ordered += [[u.lead, *u.items] for u in units if u.key == "symbols"]
    ordered += [[u.lead, *u.items] for u in units if u.key == "chapter"]
    for key in profile.back_order:
        wanted = {"references": "references", "appendix": "appendix", "acknowledgement": "acknowledgement"}.get(key)
        ordered += [[u.lead, *u.items] for u in units if u.key == wanted]
    items = [item for group in ordered for item in group]
    texts = [para_text(i.element) for i in items if i.role in TEXT_ROLES]
    tables = [_cells(i.element) for i in items if i.role in ("table", "symbol_table")]
    return texts, tables


def actual_in_output(output: Path):
    body = Document(str(output)).element.body
    texts, tables = [], []
    for child in body:
        if child.tag == W + "p":
            style = child.find(f"{W}pPr/{W}pStyle")
            if style is not None and style.get(W + "val") in TEXT_STYLES:
                texts.append(para_text(child))
        elif child.tag == W + "tbl":
            first = child.find(f".//{W}p/{W}pPr/{W}pStyle")
            if first is not None and first.get(W + "val") == "TableText":  # the equation tables have their own cell styles
                tables.append(_cells(child))
    return texts, tables


def _short(texts: list[str]) -> str:
    shown = "；".join(t if len(t) <= 30 else t[:29] + "…" for t in texts[:3])
    return shown + (f"（共 {len(texts)} 段）" if len(texts) > 3 else "")


def audit(structure_path: Path, output: Path, profile: Profile, lists: list[str] | None = None) -> list[str]:
    """Differences between the text the draft should leave in the output and the text that is there (empty: the same)."""
    expected, expected_tables = expected_in_output_order(structure_path, profile, lists)
    actual, actual_tables = actual_in_output(output)
    problems = []
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, expected, actual, autojunk=False).get_opcodes():
        if tag != "equal":
            problems.append(f"正文段落不一致：初稿第 {i1 + 1}～{i2} 段「{_short(expected[i1:i2])}」，副本第 {j1 + 1}～{j2} 段「{_short(actual[j1:j2])}」")
    if len(expected_tables) != len(actual_tables):
        problems.append(f"表格数不一致：初稿 {len(expected_tables)} 张，副本 {len(actual_tables)} 张")
    for n, (before, after) in enumerate(zip(expected_tables, actual_tables), start=1):
        if before != after:
            problems.append(f"第 {n} 张表格的单元格文字不一致：初稿 {before}，副本 {after}")
    return problems


COVERAGE = ("覆盖：段落文字（正文、列表项、摘要、关键词、图题、表题）和表格单元格文字，按输出顺序逐个比较。"
            "不覆盖：图片、公式、嵌入对象、书签、批注范围、超链接、脚注，它们由 build 的包检查负责，也要在 WPS 里人工核对。")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="python -m thesis_format.build.docx_audit",
                                     description="核对排版副本里的文字和初稿一致（顺序、单元格都核对），有差异时退出码是 1")
    parser.add_argument("structure")
    parser.add_argument("output")
    parser.add_argument("--school", default="bigc")
    parser.add_argument("--lists", help="build 时用的 --lists（和 structure.json 里的不同时才需要）")
    args = parser.parse_args(argv)
    lists = [x for x in args.lists.split(",") if x] if args.lists is not None else None
    problems = audit(Path(args.structure), Path(args.output), load_profile(args.school), lists)
    for problem in problems:
        print(problem)
    texts, tables = expected_in_output_order(Path(args.structure), load_profile(args.school), lists)
    print(COVERAGE)
    print(f"文字对账：{len(texts)} 段、{len(tables)} 张表格，{'有 ' + str(len(problems)) + ' 处差异' if problems else '一致'}")
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
