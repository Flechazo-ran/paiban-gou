"""Citation marks such as [1], [1,3-5] and [1]15-19 (set as superscript)."""
from __future__ import annotations

import re

_DASH = "-–—―－~～"
_NUM = rf"[1-9]\d*(?:\s*[{_DASH}]\s*[1-9]\d*)?"  # reference numbers start at 1: a[0] is not a citation
_RANGE_RE = re.compile(rf"(\d+)\s*[{_DASH}]\s*(\d+)")
#: A page number right after "]": a range "15-19", or one number that is followed by "页",
#: punctuation, whitespace or the end of the text ("[1]2020年" and "[1]3篇" keep the number out).
_PAGES = r"(?:\d+[-–]\d+|\d+(?=页|[^\w]|$))"
#: "[1]", "[1,3-5]", "[1，3–5]" and the page form "[1]15-19"
CITATION_RE = re.compile(rf"\[\s*{_NUM}(?:\s*[,，]\s*{_NUM})*\s*\](?:{_PAGES})?")


def _is_reversed(mark: str) -> bool:
    """True when a range inside the brackets runs backwards, as in ``[3-1]``."""
    bracket = mark[: mark.index("]")]
    return any(int(a) > int(b) for a, b in _RANGE_RE.findall(bracket))


def citation_numbers(mark: str) -> list[int]:
    """The reference numbers a citation mark names, in order: ``[1,3-5]`` -> [1, 3, 4, 5].

    A reversed range names nothing (see :func:`is_reversed_range`); the page numbers after ``]`` are not numbers of references.
    """
    numbers: list[int] = []
    for part in re.split(r"[,，]", mark[mark.index("[") + 1: mark.index("]")]):
        span = _RANGE_RE.fullmatch(part.strip())
        if span:
            low, high = int(span.group(1)), min(int(span.group(2)), int(span.group(1)) + 999)  # a mistyped [1-99999999] stays small
            numbers.extend(range(low, high + 1))
        elif part.strip().isdigit():
            numbers.append(int(part))
    return numbers


def is_reversed_range(mark: str) -> bool:
    """True when a range inside the brackets runs backwards, as in ``[3-1]``."""
    return _is_reversed(mark)


def split_citations(text: str) -> list[tuple[str, bool]]:
    """Split ``text`` into ``(segment, is_superscript)`` pieces, in order.

    Every citation mark is a superscript, wherever it stands (rule 4.7.8). Neighbouring
    marks such as ``[1][2]`` are joined into one piece.
    """
    out: list[tuple[str, bool]] = []

    def add(piece: str, superscript: bool) -> None:
        if out and out[-1][1] == superscript:
            out[-1] = (out[-1][0] + piece, superscript)
        else:
            out.append((piece, superscript))

    pos = 0
    for match in CITATION_RE.finditer(text):
        if _is_reversed(match.group(0)):
            continue
        if match.start() > pos:
            add(text[pos:match.start()], False)
        add(match.group(0), True)
        pos = match.end()
    if pos < len(text):
        add(text[pos:], False)
    return out
