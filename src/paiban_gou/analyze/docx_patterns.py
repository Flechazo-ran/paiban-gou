"""Text patterns of a hand-typed Word draft: numbering, fixed titles, citations of figures and tables."""
from __future__ import annotations

import re
from typing import Optional

_CN = "零〇一二三四五六七八九十百"
_CN_VALUE = {c: n for n, c in enumerate("零一二三四五六七八九")} | {"〇": 0}

CHAPTER_RE = re.compile(rf"^第\s*([0-9]+|[{_CN}]+)\s*章\s*(.*)$", re.S)
SUBSECTION_RE = re.compile(r"^(\d+)\s*[.．]\s*(\d+)\s*[.．]\s*(\d+)(?![.．]?\d)\s*(.*)$", re.S)
SECTION_RE = re.compile(r"^(\d+)\s*[.．]\s*(\d+)(?![.．]?\d)\s*(.*)$", re.S)
#: numbers a heading carries although it is already known to be a heading (by its style)
H1_LOOSE_RE = re.compile(rf"^(?:[{_CN}]+\s*[、.．]|\d+\s*[、.．]|\d+\s+)\s*")
H2_LOOSE_RE = re.compile(rf"^(?:[（(][{_CN}]+[)）]|[{_CN}]+\s*[、.．])\s*")
APPENDIX_RE = re.compile(r"^附录\s*([A-Z]|[1-9]\d?(?![\d.．]))\s*[:：、.．]?\s*(.*)$", re.S)  # 附录A, 附录1
#: the line above the rest of a table split across pages: （续表4.1）, 续表 4-1, 表1-1（续表）, 表4.1 （续）, and with the
#: title after it as BIGC writes it, 表1-1（续表）数据集统计
CONTINUED_RE = re.compile(r"^[（(]?\s*续表\s*([A-Z]|\d+)\s*[-.－–—]\s*\d+\s*[）)]?$"
                          r"|^表\s*([A-Z]|\d+)\s*[-.－–—]\s*\d+\s*[（(]\s*续表?\s*[）)].{0,80}$", re.S)
CAPTION_RE = re.compile(r"^(图|表)\s*([A-Z]|\d+)\s*[-.－–—]\s*(\d+)(\s*)(.*)$", re.S)
#: "图1 标题", "表 1 实验统计": a caption without the hyphen; only trusted next to a figure or a table
LOOSE_CAPTION_RE = re.compile(r"^(图|表)\s*(\d+)(?![\d\-.－–—A-Za-z])\s*(\S.*)$", re.S)
#: the number as the school wants it: 图1-1, 表A-1
SCHOOL_CAPTION_RE = re.compile(r"^(图|表)([A-Z]|\d+)-(\d+)(?!\d)")
REFERENCE_LABEL_RE = re.compile(r"^\s*\[\s*(\d+)\s*\]\s*")
KEYWORDS_RE = re.compile(r"^关键[词字]\s*[:：]?")
KEYWORDS_EN_RE = re.compile(r"^key\s*words?\s*[:：]?", re.IGNORECASE)
LIST_ITEM_RE = re.compile(r"^\s*(?:[（(]\s*\d+\s*[)）]|\d+\s*[)）]|[①-⑳])\s*\S")
#: a formula number written next to a formula: (2-1), （2-1）, (3), (A-1)
EQUATION_NUMBER_RE = re.compile(r"^[（(]\s*((?:[A-Z]\s*[-.－–]\s*)?\d+(?:\s*[-.－–]\s*\d+)?)\s*[)）]$")
#: a hand-made contents line: text, tab or dot leader, page number
TOC_LINE_RE = re.compile(r"^.{1,100}?(?:\.{3,}|…+|·{3,}|\t)\s*[0-9IVXivx]+\s*$")

ABSTRACT_TITLES = {"摘要", "中文摘要"}
ABSTRACT_EN_TITLES = {"abstract", "英文摘要"}
LIST_TITLES = {"目录", "图清单", "表清单", "图目录", "表目录", "插图目录", "附表目录", "插图清单", "附表清单", "图表目录"}
SYMBOL_TITLES = {"主要符号说明", "符号说明", "主要符号表"}
CONCLUSION_TITLES = {"结论", "结论与展望", "总结与展望"}
REFERENCE_TITLES = {"参考文献"}
ACKNOWLEDGEMENT_TITLES = {"致谢"}
DECLARATION_TITLES = {"独创性声明", "学位论文授权使用声明", "学位论文版权使用授权书", "版权使用授权书",
                      "研究生学位论文创新性声明", "学位论文创新性声明", "研究生学位论文版权使用授权声明", "学位论文版权使用授权声明"}
#: words of a filled cover: a draft's first page is kept as its cover only when it has two of them
COVER_WORDS = ("学号", "导师", "指导教师", "学位", "学科", "专业", "作者", "申请人", "学校代码", "分类号", "密级", "培养单位",
               "答辩", "研究方向")
SENTENCE_END = "。！？；;.!?，,：:"


#: what is left of a heading's text when a hand-typed number was not taken off: "1.2.3.4 …", "第三章 …", "三、…", "2 …"
LEFTOVER_NUMBER_RE = re.compile(rf"^\s*(?:第\s*(?:\d+|[{_CN}]+)\s*[章节]|(?:\d+|[{_CN}]+)\s*[、.．]|\d+(?:\s*[.．]\s*\d+)+|\d+\s)")


#: the type mark of a reference entry: [J], [M], [D], [EB/OL]…
REFERENCE_TYPE_RE = re.compile(r"\[[A-Z]{1,2}(?:/[A-Z]{2})?\]")


def fixed_title_core(raw: str) -> tuple[str, bool]:
    """``(the title without its chapter number and blanks, whether it had a number)``: "第五章 结论" -> ("结论", True)."""
    text = raw.strip()
    chapter = CHAPTER_RE.match(text)
    if chapter:
        return re.sub(r"[\s　]+", "", chapter.group(2)), True
    loose = H1_LOOSE_RE.match(text)
    if loose:
        return re.sub(r"[\s　]+", "", text[loose.end():]), True
    return re.sub(r"[\s　]+", "", text), False


def leading_number(text: str) -> Optional[int]:
    """The chapter number a title starts with ("第五章 结论" -> 5, "9 结论" -> 9), or None."""
    numbers = numbers_in(strip_heading_number(text, 1)[0])
    return numbers[0] if numbers else None


def parse_number(text: str) -> Optional[int]:
    """"12" -> 12, "三" -> 3, "十二" -> 12, "二十" -> 20, "一百零五" -> 105; None when it is not a number."""
    if text.isdigit():
        return int(text)
    if not text or any(c not in _CN for c in text):
        return None
    total, current = 0, 0
    for c in text:
        if c == "十":
            total += (current or 1) * 10
            current = 0
        elif c == "百":
            total += (current or 1) * 100
            current = 0
        else:
            current = current * 10 + _CN_VALUE[c]
    return total + current


def numbers_in(text: str) -> list[int]:
    """All numbers in a hand-typed heading number, digits or Chinese numerals: "第三章" -> [3], "1.2" -> [1, 2]."""
    found = (parse_number(token) for token in re.findall(rf"\d+|[{_CN}]+", text))
    return [n for n in found if n is not None]


def chapter_number(text: str) -> Optional[int]:
    match = CHAPTER_RE.match(text.strip())
    return parse_number(match.group(1)) if match else None


def strip_heading_number(text: str, level: int) -> tuple[str, str]:
    """``(hand-typed number, rest)`` of a heading's text; the number is "" when there is none.

    Level 1 knows "第3章", "第三章", "一、", "1 ", "1." and "1、"; level 2 "1.1" and "(一)"; level 3 "1.1.1".
    """
    text = text.lstrip()
    patterns = {
        1: [CHAPTER_RE, H1_LOOSE_RE],
        2: [SECTION_RE, H2_LOOSE_RE],
        3: [SUBSECTION_RE],
    }[level]
    for pattern in patterns:
        match = pattern.match(text)
        if not match:
            continue
        if pattern is CHAPTER_RE:
            return text[: match.start(2)].rstrip(), match.group(2)
        if pattern in (SECTION_RE, SUBSECTION_RE):
            return text[: match.start(match.lastindex)].rstrip(), match.group(match.lastindex)
        return match.group(0).strip(), text[match.end():]
    return "", text
