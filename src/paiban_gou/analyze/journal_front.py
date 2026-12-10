"""The first chapter of a draft, and the front matter of a journal paper (title, authors, units, fund, author notes).

Both the analysis and the build need the same answers, so that they never contradict each other about one draft:

* where the first chapter begins ("第1章 绪论" or "1 引言", "1. 绪论", "1、绪论");
* whether the blocks in front of it are a journal's front matter, found only by marks a degree thesis does not have
  (基金项目：, 作者简介：, [分类号], E-mail：, a unit line with its postcode, an author line with superscript
  numbers). Missing one is better than hitting a thesis: two different kinds of marks are needed.
"""
from __future__ import annotations

import re
from typing import Iterable, Optional

from lxml import etree

from paiban_gou.analyze import docx_patterns as pat
from paiban_gou.analyze.docx_reader import W, para_text

_SHORT_CHAPTER = 40  # characters: the longest text of a chapter title

#: "1 引言", "1. 绪论", "1、绪论", "2 方法": a number, then a title that begins with a letter or a Chinese character.
#: "1.1 …" is a section; "5 月 3 日" and "3 个样本" are no title.
NUMBERED_CHAPTER_RE = re.compile(r"^\d{1,2}(?:\s*[、.．]\s*|\s+)(?![\d年月日个次种项])[A-Za-z一-鿿]")

#: the marks of a journal's front matter, by kind
_MARKS = {
    "fund": re.compile(r"^\s*[\[【（(]?\s*基金(?:项目)?\s*[\]】）)]?\s*[:：]"),
    "author_note": re.compile(r"^\s*[\[【（(]?\s*作者简介\s*[\]】）)]?\s*[:：]"),
    "class_number": re.compile(r"^\s*(?:[\[【]\s*(?:中图)?分类号\s*[\]】]|中图分类号\s*[:：])"),
    "email": re.compile(r"e-?mail\s*[:：]", re.IGNORECASE),
    "unit": re.compile(r"^\s*\d\s*[.．、]\s*\S.*(?:学院|大学|研究所|研究院|公司|医院|中心).*(?:邮编|邮政编码)"),
}


def looks_like_chapter(text: str) -> bool:
    """A line that is a chapter title by what it says: 第N章 …, or a one-level number and a short title."""
    text = text.strip()
    if not text or pat.TOC_LINE_RE.match(text):
        return False
    if pat.CHAPTER_RE.match(text):
        return len(text) <= 80
    # a title has no comma: "1. 某某学院，北京市…，102600" is the unit line of a paper's authors
    return len(text) <= _SHORT_CHAPTER and not any(c in text for c in "，,；;。") \
        and not text.endswith(tuple(pat.SENTENCE_END)) and bool(NUMBERED_CHAPTER_RE.match(text))


def first_chapter(blocks: list[etree._Element], skip: Iterable[int] = ()) -> Optional[int]:
    """Position of the first block that looks like a chapter title (``skip``: positions to pass over, such as the
    members of a table of contents), or None."""
    skipped = set(skip)
    for pos, block in enumerate(blocks):
        if pos not in skipped and block.tag == W + "p" and looks_like_chapter(para_text(block)):
            return pos
    return None


def _superscript_author_line(p: etree._Element, text: str) -> bool:
    """A short line whose digits are raised: the authors of a paper with their unit numbers (张三1,李四2)."""
    if not text.strip() or len(text) > 80 or text.endswith(tuple(pat.SENTENCE_END)):
        return False
    for run in p.iter(W + "r"):
        raised = run.find(f"{W}rPr/{W}vertAlign")
        if raised is not None and raised.get(W + "val") == "superscript" \
                and re.fullmatch(r"[\d,，*†‡\s]+", "".join(run.itertext())) and "".join(run.itertext()).strip():
            return True
    return False


def journal_marks(blocks: list[etree._Element], positions: Iterable[int]) -> dict[str, list[int]]:
    """The kinds of journal marks found in the blocks at ``positions``, each with the positions it was found at."""
    found: dict[str, list[int]] = {}
    for pos in positions:
        block = blocks[pos]
        if block.tag != W + "p":
            continue
        text = para_text(block)
        for kind, regex in _MARKS.items():
            if regex.search(text):
                found.setdefault(kind, []).append(pos)
        if _superscript_author_line(block, text):
            found.setdefault("authors", []).append(pos)
    return found


def is_journal_front(blocks: list[etree._Element], positions: Iterable[int]) -> bool:
    """Two different kinds of journal marks in the blocks at ``positions``."""
    return len(journal_marks(blocks, positions)) >= 2


#: roles of blocks that were recognised as the abstract and keywords of the thesis: not the journal front matter
_KNOWN_FRONT_ROLES = ("discard", "abstract", "abstract_en", "keywords", "keywords_en")


def journal_front_blocks(blocks: list[etree._Element], roles: list[str], skip: Iterable[int] = ()) -> list[int]:
    """The 1-based numbers of the blocks in front of the first chapter that are kept in the thesis (their role is not
    discard, abstract or keywords) when two kinds of journal marks are among them; else an empty list. ``roles`` are
    the roles of the blocks, in the order of ``blocks``."""
    chapter = first_chapter(blocks, skip)
    if chapter is None:
        return []
    kept = [pos for pos in range(chapter) if roles[pos] not in _KNOWN_FRONT_ROLES]
    if len(journal_marks(blocks, kept)) < 2:
        return []
    return [pos + 1 for pos in kept]


def block_ranges(indexes: list[int]) -> str:
    """[1, 2, 3, 7] -> "第 1～3、7 个块"."""
    parts, start = [], 0
    for n in range(1, len(indexes) + 1):
        if n == len(indexes) or indexes[n] != indexes[n - 1] + 1:
            first, last = indexes[start], indexes[n - 1]
            parts.append(str(first) if first == last else f"{first}～{last}")
            start = n
    return "第 " + "、".join(parts) + " 个块"


def journal_front_message(indexes: list[int]) -> str:
    """What the user is told about the blocks ``journal_front_blocks`` found."""
    return (f"{block_ranges(indexes)}不像学位论文的内容（作者、单位、基金项目……），照原样留在了原位，"
            "请核对，需要去掉就标成 discard 后重排")
