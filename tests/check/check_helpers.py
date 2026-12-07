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


def replace_text(doc, old: str, new: str, nth: int = 1) -> None:
    """Change the text of the ``nth`` ``w:t`` whose text is exactly ``old`` (document order, body only)."""
    seen = 0
    for t in doc.element.body.iter(qn("w:t")):
        if t.text == old:
            seen += 1
            if seen == nth:
                t.text = new
                return
    raise AssertionError(f"no run with the text {old!r}")


def set_run_xml(doc, text: str, xml: str) -> None:
    """Put a run property on the first run whose text is exactly ``text``."""
    for t in doc.element.body.iter(qn("w:t")):
        if t.text == text:
            run = t.getparent()
            rpr = run.find(qn("w:rPr"))
            if rpr is None:
                rpr = parse_xml(f'<w:rPr {nsdecls("w")}/>')
                run.insert(0, rpr)
            _put(rpr, xml)
            return
    raise AssertionError(f"no run with the text {text!r}")


def append_run(doc, index: int, text: str, superscript: bool = False, color: str | None = None) -> None:
    """Append a run at the end of a paragraph block."""
    props = ('<w:vertAlign w:val="superscript"/>' if superscript else "") + (f'<w:color w:val="{color}"/>' if color else "")
    rpr = f"<w:rPr>{props}</w:rPr>" if props else ""
    block(doc, index).append(parse_xml(f'<w:r {nsdecls("w")}>{rpr}<w:t>{text}</w:t></w:r>'))
