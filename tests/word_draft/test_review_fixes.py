"""Regression tests for the problems found in the review of P3 and in the first real draft."""
from pathlib import Path

import pytest
from docx import Document
from docx_samples import append_xml, para, run

from thesis_format.analyze.docx_reader import W, para_text

H1 = para("第1章 绪论", style="Heading1", messy=False)


def plain(text, **kw):
    return para(text, messy=False, **kw)


def make(tmp_path: Path, *blocks_xml: str, name: str = "t.docx") -> Path:
    doc = Document()
    for xml in blocks_xml:
        append_xml(doc, xml)
    path = tmp_path / name
    doc.save(str(path))
    return path


def build_tiny(run_source, tmp_path, *blocks_xml, edits=None):
    """Analyze a small draft, confirm what ``edits`` lists (default: nothing is low), build it with --partial."""
    return run_source(make(tmp_path, *blocks_xml), partial=True, edits={} if edits is None else edits)


def out_paragraphs(result):
    return list(Document(str(result.output)).element.body.iterfind(f"{W}p"))


def messages(result, kind=None):
    return [str(w) for w in result.result.warnings if kind is None or w.kind == kind]


# ----- 1: run formatting that carries meaning ---------------------------------------------------------

def rpr_run(rpr: str, text: str = "x") -> str:
    return f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>'


def out_run_props(result, needle: str):
    for p in out_paragraphs(result):
        if needle in para_text(p):
            return [[c.tag.split("}")[1] for c in r.find(W + "rPr")] if r.find(W + "rPr") is not None else []
                    for r in p.iter(W + "r") if needle in "".join(r.itertext())]
    raise AssertionError(needle)


def test_a_run_in_a_symbol_font_keeps_its_font_so_the_private_use_character_is_not_a_box(run_source, tmp_path):
    symbol = rpr_run('<w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:cs="Symbol" w:asciiTheme="majorHAnsi"/><w:color w:val="FF0000"/>',
                     "")
    result = build_tiny(run_source, tmp_path, H1, para([run("这是一个带符号的项目") + symbol + run("，说明。")], messy=False))
    p = next(p for p in out_paragraphs(result) if "" in para_text(p))
    fonts = next(r for r in p.iter(W + "r") if "" in "".join(r.itertext())).find(f"{W}rPr/{W}rFonts")
    assert fonts is not None and fonts.get(W + "ascii") == "Symbol" and fonts.get(W + "hAnsi") == "Symbol"
    assert fonts.get(W + "asciiTheme") is None  # a theme attribute would win over the symbol font
    other = next(r for r in p.iter(W + "r") if "项目" in "".join(r.itertext()))
    assert other.find(f"{W}rPr/{W}rFonts") is None


def test_strikethrough_is_kept_with_a_warning_that_names_the_block(run_source, tmp_path):
    result = build_tiny(run_source, tmp_path, H1,
                        plain("正文"), para([run("保留", messy=False) + rpr_run("<w:strike/><w:color w:val='FF0000'/>", "划掉")
                                            + rpr_run("<w:dstrike/>", "双划")], messy=False))
    props = out_run_props(result, "划掉") + out_run_props(result, "双划")
    assert props == [["strike"], ["dstrike"]]
    found = [m for m in messages(result) if "删除线" in m]
    assert len(found) == 1 and "第 3 个块" in found[0]


def test_highlight_is_removed_with_a_warning_that_names_the_block(run_source, tmp_path):
    result = build_tiny(run_source, tmp_path, H1, para([rpr_run('<w:highlight w:val="yellow"/>', "重点")], messy=False))
    assert out_run_props(result, "重点") == [[]]
    found = [m for m in messages(result) if "荧光笔" in m]
    assert len(found) == 1 and "第 2 个块" in found[0]


def test_strike_that_is_switched_off_is_neither_kept_nor_reported(run_source, tmp_path):
    result = build_tiny(run_source, tmp_path, H1, para([rpr_run('<w:strike w:val="0"/><w:highlight w:val="none"/>', "平常")], messy=False))
    assert out_run_props(result, "平常") == [[]]
    assert not [m for m in messages(result) if "删除线" in m or "荧光笔" in m]


# ----- 2: a soft line break in a heading ---------------------------------------------------------------

def broken(first: str, second: str, **kw) -> str:
    """One paragraph whose text is ``first`` <soft line break> ``second``."""
    return para([f'<w:r><w:t xml:space="preserve">{first}</w:t><w:br/><w:t>{second}</w:t></w:r>'], messy=False, **kw)


def test_hand_typed_numbers_are_removed_from_a_heading_that_has_a_soft_line_break(run_source, tmp_path):
    result = build_tiny(run_source, tmp_path, H1, broken("1.1 研究", "背景"),
                        broken("第二章 方法", "Methods"), broken("2.1 小节", "Section"))
    headings = [para_text(p) for p in out_paragraphs(result) if p.find(f"{W}pPr/{W}pStyle").get(W + "val").startswith("Heading")]
    assert headings == ["第1章  绪论", "1.1  研究\n背景", "第2章  方法\nMethods", "2.1  小节\nSection"]
    assert not [m for m in messages(result, "heading") if "手打编号" in m]


def test_the_number_patterns_see_across_a_soft_line_break():
    from thesis_format.analyze import docx_patterns as pat

    assert pat.strip_heading_number("1.1 研究\n背景", 2) == ("1.1", "研究\n背景")
    assert pat.strip_heading_number("1.1.1 研究\n背景", 3) == ("1.1.1", "研究\n背景")
    assert pat.strip_heading_number("第二章 方法\nMethods", 1) == ("第二章", "方法\nMethods")
    assert pat.APPENDIX_RE.match("附录A 标题\n续").group(2) == "标题\n续"
    assert pat.CAPTION_RE.match("图1-1 标题\n续").group(5) == "标题\n续"


def test_a_heading_whose_number_cannot_be_removed_is_reported(run_source, tmp_path):
    result = build_tiny(run_source, tmp_path, H1, plain("1.2.3.4 过深的编号", style="Heading2"))
    found = [m for m in messages(result, "heading") if "手打编号" in m]
    assert len(found) == 1 and "第 2 个块" in found[0]
