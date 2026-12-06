"""Word draft path: the generated heading numbers carry ``w:hint="eastAsia"`` like the template's."""
import re
from pathlib import Path

from docx import Document
from docx_samples import para, run
from lxml import etree

from thesis_format.analyze.docx_reader import W, para_text

NUMBERED = re.compile(r"^(第\d+章|\d+\.\d+(\.\d+)?|附录[A-Z])")
STYLES = ("Heading1", "Heading2", "Heading3")

ORDER_RPR = "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign".split()


def headings(path: Path) -> list[etree._Element]:
    out = []
    for p in Document(str(path)).element.body.iterfind(W + "p"):
        style = p.find(f"{W}pPr/{W}pStyle")
        if style is not None and style.get(W + "val") in STYLES and NUMBERED.match(para_text(p)):
            out.append(p)
    return out


def hint_only(r) -> bool:
    fonts = r.find(f"{W}rPr/{W}rFonts")
    return fonts is not None and {k.split("}")[1]: v for k, v in fonts.attrib.items()} == {"hint": "eastAsia"}


def rpr_children(r) -> list[str]:
    return [c.tag.split("}")[1] for c in r.find(W + "rPr")]


def test_every_numbered_heading_of_the_word_draft_output_has_the_hint_on_every_run(built_draft):
    found = headings(built_draft.output)
    texts = [para_text(p) for p in found]
    assert any(re.match(r"第\d+章  \S", t) for t in texts)
    assert any(re.match(r"\d+\.\d+  \S", t) for t in texts)
    assert any(re.match(r"\d+\.\d+\.\d+  \S", t) for t in texts)
    assert any(re.match(r"第\d+章  结论", t) for t in texts)
    assert any(t.startswith("附录") for t in texts)
    for p in found:
        runs = [r for r in p.iter(W + "r") if r.find(W + "t") is not None]
        assert runs and all(hint_only(r) for r in runs), para_text(p)
        assert p.find(f"{W}pPr/{W}autoSpaceDE") is None and p.find(f"{W}pPr/{W}autoSpaceDN") is None


def test_a_heading_with_a_subscript_gets_the_hint_before_the_vertical_alignment(run_source, tmp_path):
    from test_review_fixes import make

    path = make(tmp_path, para("第1章 绪论", style="Heading1", messy=False),
                para([run("1.1 CO", messy=False) + run("2", sub=True, messy=False) + run(" 排放", messy=False)], messy=False))
    result = run_source(path, partial=True, edits={})
    sub = next(p for p in headings(result.output) if "排放" in para_text(p))
    runs = [r for r in sub.iter(W + "r") if r.find(W + "t") is not None]
    assert all(hint_only(r) for r in runs)
    raised = next(r for r in runs if r.find(f"{W}rPr/{W}vertAlign") is not None)
    order = rpr_children(raised)
    assert order == ["rFonts", "vertAlign"]
    assert order == sorted(order, key=ORDER_RPR.index)


def test_the_number_run_has_no_latin_font_so_the_digits_stay_times_new_roman(built_draft):
    for p in headings(built_draft.output):
        first = next(r for r in p.iter(W + "r") if r.find(W + "t") is not None)
        fonts = first.find(f"{W}rPr/{W}rFonts")
        for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
            assert fonts.get(W + attr) is None
