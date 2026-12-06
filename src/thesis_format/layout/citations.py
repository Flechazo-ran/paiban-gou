"""Citation marks such as [1], [1,3-5] and [1]15-19 (set as superscript)."""
from __future__ import annotations

import re

_DASH = "-–—~～"
_NUM = rf"[1-9]\d*(?:\s*[{_DASH}]\s*[1-9]\d*)?"  # reference numbers start at 1: a[0] is not a citation
#: "[1]", "[1,3-5]", "[1，3–5]" and the page form "[1]15-19" (pages directly after "]")
CITATION_RE = re.compile(rf"\[\s*{_NUM}(?:\s*[,，]\s*{_NUM})*\s*\](?:\d+(?:[{_DASH}]\d+)?)?")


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
        if match.start() > pos:
            add(text[pos:match.start()], False)
        add(match.group(0), True)
        pos = match.end()
    if pos < len(text):
        add(text[pos:], False)
    return out
