"""Small edits of a built document, used to plant exactly one known problem."""
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

from thesis_format.analyze.docx_reader import W, body_blocks


def block(doc, index: int):
    """The body block with this 1-based index (the number a report location and structure.json use)."""
    return body_blocks(doc)[index - 1]


def _put(parent, xml: str) -> None:
    node = parse_xml(f'<w:x {nsdecls("w")}>{xml}</w:x>')[0]
    old = parent.find(node.tag)
    if old is not None:
        parent.remove(old)
    parent.append(node)


def text_runs(p) -> list:
    return [r for r in p.iter(qn("w:r")) if r.find(qn("w:t")) is not None]


def set_ppr(doc, index: int, xml: str) -> None:
    """Direct paragraph property, e.g. ``'<w:jc w:val="center"/>'``; replaces the same property if present."""
    p = block(doc, index)
    ppr = p.find(qn("w:pPr"))
    if ppr is None:
        ppr = parse_xml(f'<w:pPr {nsdecls("w")}/>')
        p.insert(0, ppr)
    _put(ppr, xml)


def set_rpr(doc, index: int, xml: str, every: bool = False) -> None:
    """Direct run property on the first text run of the block (on every text run with ``every``)."""
    runs = text_runs(block(doc, index))
    for run in (runs if every else runs[:1]):
        rpr = run.find(qn("w:rPr"))
        if rpr is None:
            rpr = parse_xml(f'<w:rPr {nsdecls("w")}/>')
            run.insert(0, rpr)
        _put(rpr, xml)
