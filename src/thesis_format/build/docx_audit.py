"""Check, after a build, that the text of the draft is all in the output: no paragraph lost, added, changed or moved.

``python -m thesis_format.build.docx_audit structure.json output.docx [--lists figures,tables]`` prints every difference
and exits with 1 when there is any (0 when the text is the same). The expected order is the one the build writes: the
abstract and the English abstract, the symbol list, the chapters, then the references, appendices and acknowledgement
as the profile orders them. Headings are compared without their number (hand-typed in the draft, generated in the output); the fixed titles,
reference entries, equations and the generated pages are not compared: the build changes them on purpose. The red placeholders the build
writes for a missing part (``thesis_format.placeholders``) are generated content, not text of the draft, and are left out of the comparison.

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

from thesis_format.analyze import docx_patterns as pat
from thesis_format.analyze.docx_reader import BLOCK_TAGS, W, in_textbox, para_text
from thesis_format.build.docx_renumber import renumber
from thesis_format.build.from_docx import _collect_items, _group, _split_front
from thesis_format.errors import BuildError
from thesis_format.placeholders import is_placeholder
from thesis_format.profile import Profile, load_profile
from thesis_format.structure import StructureError, load_structure, resolve_source

#: roles whose paragraph text the build leaves as it is, and the styles they get
TEXT_ROLES = ("body", "list_item", "abstract", "abstract_en", "keywords", "keywords_en", "figure_caption", "table_caption")
TEXT_STYLES = {"ThesisBody", "ThesisBodyMath", "ThesisBodyAfterTable", "ThesisAppendixBody", "ThesisKeywords",
               "FigureCaption", "TableCaption"}


def _cells(table) -> list[str]:
    return [para_text(p) for p in table.iter(W + "p") if not in_textbox(p)]


#: output styles of the headings the audit compares (the generated titles also use Heading1; they are told apart by their text)
HEADING_STYLES = {"Heading2": 2, "Heading3": 3, "AppendixTitle": 0}


def _ordered_groups(structure_path: Path, profile: Profile, lists: list[str] | None):
    """``(kind, items)`` in output order; kind is the part: front, symbols, chapter, references, appendix, acknowledgement."""
    structure = load_structure(structure_path)
    doc = Document(str(resolve_source(structure, structure_path)))
    blocks = [c for c in doc.element.body if c.tag in BLOCK_TAGS]
    kept, _, _ = _collect_items(structure, blocks, doc)
    lists = list(structure.options.lists if lists is None else lists)
    front, rest = _split_front(kept)
    units = _group(rest)
    renumber(doc, units, profile)  # the output holds the new numbers: the expected text is the draft's, numbered the same way
    ordered = []  # lists of items, in output order
    for key in profile.front_order:
        if key in front:
            ordered.append(("front", front[key]))
        elif key == "symbols" and "symbols" in lists:
            ordered += [("symbols", [u.lead, *u.items]) for u in units if u.key == "symbols"]
    ordered += [("chapter", [u.lead, *u.items]) for u in units if u.key == "chapter"]
    for key in profile.back_order:
        wanted = {"references": "references", "appendix": "appendix", "acknowledgement": "acknowledgement"}.get(key)
        ordered += [(wanted, [u.lead, *u.items]) for u in units if u.key == wanted]
    return ordered


def _ordered_items(structure_path: Path, profile: Profile, lists: list[str] | None):
    return [item for _, group in _ordered_groups(structure_path, profile, lists) for item in group]


def expected_headings(structure_path: Path, profile: Profile, lists: list[str] | None = None) -> list[tuple[int, str]]:
    """``(level, text)`` of the headings of the draft without their hand-typed number, in output order.

    Compared: chapter, section and subsection headings and appendix titles. The fixed titles (结论, 参考文献, 致谢,
    摘要) are written again from the profile on purpose, so they are not compared.
    """
    found = []
    for kind, group in _ordered_groups(structure_path, profile, lists):
        for item in group:
            if not (kind == "symbols" and item is group[0]):  # the symbol list title is written again from the profile
                found += _expected_heading(item)
    return found


def _expected_heading(item) -> list[tuple[int, str]]:
    text = para_text(item.element).strip()
    if item.role in ("heading_1", "heading_2", "heading_3"):
        level = int(item.role[-1])
        return [(level, pat.strip_heading_number(text, level)[1].strip())]
    if item.role == "appendix_title":
        return [(0, text)]
    if item.role == "appendix_heading":
        title = pat.APPENDIX_RE.match(text)
        if title and title.group(2).strip():
            return [(0, title.group(2).strip())]
    return []


def expected_in_output_order(structure_path: Path, profile: Profile, lists: list[str] | None = None):
    """``(paragraph texts, table cell texts per table)`` the output should hold, in the order the build writes them."""
    items = _ordered_items(structure_path, profile, lists)
    texts = [para_text(i.element) for i in items if i.role in TEXT_ROLES]
    tables = [_cells(i.element) for i in items if i.role in ("table", "symbol_table")]
    return texts, tables


def actual_headings(output: Path, profile: Profile) -> list[tuple[int, str]]:
    """``(level, text)`` of the headings in the output without their generated number."""
    found = []
    conclusion = profile.parts["conclusion"].title
    for child in Document(str(output)).element.body.iterfind(W + "p"):
        style = child.find(f"{W}pPr/{W}pStyle")
        name = style.get(W + "val") if style is not None else ""
        text = para_text(child).strip()
        if name in HEADING_STYLES:
            level = HEADING_STYLES[name]
            found.append((level, pat.strip_heading_number(text, level)[1].strip() if level else text))
        elif name == "Heading1" and pat.CHAPTER_RE.match(text):
            rest = pat.strip_heading_number(text, 1)[1].strip()
            if rest != conclusion:
                found.append((1, rest))
    return found


def actual_in_output(output: Path):
    body = Document(str(output)).element.body
    texts, tables = [], []
    for child in body:
        if child.tag == W + "p":
            style = child.find(f"{W}pPr/{W}pStyle")
            if style is not None and style.get(W + "val") in TEXT_STYLES and not is_placeholder(para_text(child)):
                texts.append(para_text(child))  # a placeholder is written by the program, not part of the draft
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
    for path in (structure_path, output):
        if not path.is_file():
            raise BuildError(f"文件不存在：{path}，请检查路径")
    expected, expected_tables = expected_in_output_order(structure_path, profile, lists)
    actual, actual_tables = actual_in_output(output)
    problems = []
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, expected, actual, autojunk=False).get_opcodes():
        if tag != "equal":
            problems.append(f"正文段落不一致：初稿第 {i1 + 1}～{i2} 段「{_short(expected[i1:i2])}」，副本第 {j1 + 1}～{j2} 段「{_short(actual[j1:j2])}」")
    wanted, got = expected_headings(structure_path, profile, lists), actual_headings(output, profile)
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, wanted, got, autojunk=False).get_opcodes():
        if tag != "equal":
            problems.append(f"标题不一致：初稿第 {i1 + 1}～{i2} 个标题「{_short([t for _, t in wanted[i1:i2]])}」，"
                            f"副本第 {j1 + 1}～{j2} 个标题「{_short([t for _, t in got[j1:j2]])}」（去掉编号后比较）")
    if len(expected_tables) != len(actual_tables):
        problems.append(f"表格数不一致：初稿 {len(expected_tables)} 张，副本 {len(actual_tables)} 张")
    for n, (before, after) in enumerate(zip(expected_tables, actual_tables), start=1):
        if before != after:
            problems.append(f"第 {n} 张表格的单元格文字不一致：初稿 {before}，副本 {after}")
    return problems


COVERAGE = ("覆盖：段落文字（正文、列表项、摘要、关键词、图题、表题）、章节标题（去掉编号后）和表格单元格文字，按输出顺序逐个比较；"
            "图、表、公式重新编号后，初稿的文字先按同一套规则换成新编号再比较。"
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
    try:
        problems = audit(Path(args.structure), Path(args.output), load_profile(args.school), lists)
        wanted_texts, wanted_tables = expected_in_output_order(Path(args.structure), load_profile(args.school), lists)
    except (BuildError, StructureError) as exc:
        print(f"没法核对：{exc}")
        return 2
    for problem in problems:
        print(problem)
    texts, tables = wanted_texts, wanted_tables
    print(COVERAGE)
    print(f"标题对账：{len(expected_headings(Path(args.structure), load_profile(args.school), lists))} 个标题（去掉手写编号和生成的编号后比较）")
    print(f"文字对账：{len(texts)} 段、{len(tables)} 张表格，{'有 ' + str(len(problems)) + ' 处差异' if problems else '一致'}")
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
