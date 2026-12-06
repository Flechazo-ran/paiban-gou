"""Complex fields (begin / instruction / separate / result / end)."""
from __future__ import annotations

from lxml import etree

from thesis_format.layout.xmlutil import el, text_run


def _fld(kind: str, dirty: bool = False) -> etree._Element:
    return el("r", el("fldChar", fldCharType=kind, dirty="true" if dirty else None))


def tc_field(entry: str, level: int) -> list[etree._Element]:
    """Hidden ``TC`` field: the entry a ``TOC ... \\f`` field collects (it has no visible result)."""

    if '"' in entry:
        raise ValueError(f"TC 条目不能含双引号：{entry!r}")

    def hidden(child: etree._Element) -> etree._Element:
        return el("r", el("rPr", el("vanish")), child)

    instr = el("instrText")
    instr.text = f' TC "{entry}" \\l {level} '
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return [
        hidden(el("fldChar", fldCharType="begin")),
        hidden(instr),
        hidden(el("fldChar", fldCharType="end")),
    ]


def complex_field(instruction: str, placeholder: str, *, dirty: bool = False) -> list[etree._Element]:
    """Runs for a complete field. ``placeholder`` is the cached result text.

    ``dirty`` sets ``w:dirty="true"`` on the begin mark (CT_FldChar in ECMA-376): the
    result is stale and the application should update it when the file is opened.
    """
    instr = el("instrText")
    instr.text = f" {instruction} "
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return [
        _fld("begin", dirty),
        el("r", instr),
        _fld("separate"),
        text_run(placeholder),
        _fld("end"),
    ]
