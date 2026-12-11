"""Automatic numbers: headings, figures, tables, equations and their references."""
from __future__ import annotations

from dataclasses import dataclass, field

from paiban_gou.analyze.markdown_analyzer import APPENDIX_RE, MdBlock
from paiban_gou.errors import MarkdownError
from paiban_gou.profile import Profile


@dataclass
class Numbered:
    #: block index -> label ("第1章", "1.1", "图1-1", "表1-1", "（1-1）", "附录A")
    labels: dict[int, str] = field(default_factory=dict)
    #: "fig:id" / "tbl:id" / "eq:id" -> text used by [@kind:id]
    refs: dict[str, str] = field(default_factory=dict)
    #: equations are numbered only when the school numbers them (numbering.equation is not null) and the thesis has
    #: two or more
    equations_numbered: bool = False


def is_symbol_heading(blocks: list[MdBlock], i: int) -> bool:
    """The "# 主要符号说明" heading is the heading_1 right before the symbol table."""
    return blocks[i].role == "heading_1" and i + 1 < len(blocks) and blocks[i + 1].role == "symbol_table"


def appendix_ordinal(mark: str) -> int:
    """"A" or "1" -> 1: the position of an appendix, whether the draft letters or numbers them."""
    return int(mark) if mark.isdigit() else ord(mark) - ord("A") + 1


def split_appendix(text: str) -> tuple[str, str]:
    """"附录A 数据" -> ("A", "数据"); "附录1 数据" -> ("1", "数据")."""
    match = APPENDIX_RE.match(text)
    assert match, text
    return match.group(1), match.group(2) or ""


def number_blocks(blocks: list[MdBlock], profile: Profile) -> Numbered:
    n = profile.numbering
    out = Numbered()
    out.equations_numbered = n.equation is not None and sum(1 for b in blocks if b.role == "equation") >= 2
    chapter = section = subsection = 0
    scope = ""  # "3" for chapter 3, "A" for appendix A
    counters = {"fig": 0, "tbl": 0, "eq": 0}
    # a kind whose format has {chapter} starts again at 1 in every chapter and appendix; one without it counts on
    formats = {"fig": n.figure, "tbl": n.table, "eq": n.equation}
    restart = [key for key, fmt in formats.items() if n.per_chapter(fmt)]
    appendices = 0
    for i, b in enumerate(blocks):
        if b.role in ("heading_1", "conclusion") and not is_symbol_heading(blocks, i):
            chapter += 1
            section = subsection = 0
            scope = str(chapter)
            counters.update(dict.fromkeys(restart, 0))
            out.labels[b.index] = n.chapter.format(n=chapter)
        elif b.role == "heading_2":
            section += 1
            subsection = 0
            out.labels[b.index] = n.section.format(chapter=chapter, n=section)
        elif b.role == "heading_3":
            subsection += 1
            out.labels[b.index] = n.subsection.format(chapter=chapter, section=section, n=subsection)
        elif b.role == "appendix_heading":
            mark, _ = split_appendix(b.text)
            appendices += 1
            if appendix_ordinal(mark) != appendices:
                raise MarkdownError(b.index, f"附录要按 A、B、C（或 1、2、3）的顺序编号，这里应为"
                                    f"附录{chr(ord('A') + appendices - 1)}（或附录{appendices}）")
            scope = n.appendix_scope(appendices)
            counters.update(dict.fromkeys(restart, 0))
            out.labels[b.index] = n.appendix_label(appendices)
        elif b.role == "figure":
            counters["fig"] += 1
            label = n.figure.format(chapter=scope, n=counters["fig"])
            out.labels[b.index] = label
            if b.ident:
                out.refs[f"fig:{b.ident}"] = label
        elif b.role == "table_caption":
            counters["tbl"] += 1
            label = n.table.format(chapter=scope, n=counters["tbl"])
            out.labels[b.index] = label
            if b.ident:
                out.refs[f"tbl:{b.ident}"] = label
        elif b.role == "equation" and out.equations_numbered:
            counters["eq"] += 1
            label = n.equation.format(chapter=scope, n=counters["eq"])
            out.labels[b.index] = label
            if b.ident:
                out.refs[f"eq:{b.ident}"] = n.equation_ref.format(number=label)
    return out
