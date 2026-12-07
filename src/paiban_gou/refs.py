"""What counts as a reference to a figure, table or numbered formula (spec 3.3 rules 30, 31, 34).

One place for the build (``docx_renumber`` follows the references to the new numbers) and the check
(``rules_numbering`` looks for references to numbers that do not exist), so the two never disagree.
"""
from __future__ import annotations

import re

DASH = "-.－–—"
NUM = rf"(?:[A-Z][{DASH}]\d+|\d+(?:[{DASH}]\d+)?)"
ENUM = rf"(?:[A-Z]\s?[{DASH}]\s?)?\d+(?:\s?[{DASH}]\s?\d+)?"

#: "式" starts a formula reference only after the start of the text, a punctuation mark, a space or one of these
#: leading words. "不等式（3）", "等式", "算式", "向量式", "本式", "上式", "下式", "模式1" are not references.
_FORMULA_LEADERS = ("由", "见", "如", "据", "按", "将", "把", "和", "与", "及", "或", "代入")
_PUNCT = r"，。、；：！？,.;:!?（(\[【《“\"'‘\s　—－-"
_LEAD = rf"(?:^|(?<=[{_PUNCT}])|" + "|".join(f"(?<={w})" for w in _FORMULA_LEADERS) + ")"

#: every candidate reference, in one pattern. "附表1" / "附图1" are other objects
REF_RE = re.compile(
    rf"(?<![附A-Za-z0-9])(?P<kind>图|表)(?P<gap>[ 　]?)(?P<num>{NUM})(?![{DASH}]?\d)"
    rf"|(?:(?P<word>公式)|{_LEAD}(?P<word2>式))(?P<egap>[ 　]?)"
    rf"(?:(?P<open>[（(])\s?(?P<enum>{ENUM})\s?[)）]|(?P<bare>{NUM})(?![{DASH}]?\d))")

#: "图1占位：…" in a draft: the author's note that a figure or table goes here, not a reference. With an opening
#: bracket the note runs to the closing bracket, without one to the end of the paragraph.
PLACEHOLDER_RE = re.compile(
    rf"(?:[（(](?P<label_p>(?P<kind_p>[图表])\s*[A-Z\d]+(?:[{DASH}]\d+)?)\s*占位[:：][^)）]*(?:[)）]|$))"
    rf"|(?:(?P<label>(?P<kind>[图表])\s*[A-Z\d]+(?:[{DASH}]\d+)?)\s*占位[:：].*$)", re.S)


def mask_placeholders(text: str) -> str:
    """``text`` with every placeholder note blanked out (same length, so offsets stay valid)."""
    return PLACEHOLDER_RE.sub(lambda m: "·" * len(m.group(0)), text)


def placeholders(text: str) -> list[tuple[str, str]]:
    """``(kind, label)`` of the placeholder notes in ``text``, in order: ``("图", "图1")``."""
    return [(m.group("kind_p") or m.group("kind"), re.sub(r"\s", "", m.group("label_p") or m.group("label")))
            for m in PLACEHOLDER_RE.finditer(text)]


def ref_parts(match: re.Match) -> tuple[str, str, bool]:
    """``(kind, raw number, in brackets)`` of a :data:`REF_RE` match; the kind of a formula is "式"."""
    if match.group("kind"):
        return match.group("kind"), match.group("num"), False
    paren = match.group("open") is not None
    return "式", match.group("enum") if paren else match.group("bare"), paren
