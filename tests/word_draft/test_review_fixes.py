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


# ----- 3: captions -------------------------------------------------------------------------------------

from docx_samples import _small_table  # noqa: E402

from thesis_format.analyze.docx_analyzer import analyze_docx  # noqa: E402

TABLE = _small_table(["类别", "数量"], ["划痕", "3"])
SYMBOL_NOTE = "编号格式与学校要求的图1-1不同，请手动统一"
FIELD_NOTE = "题注由 Word 题注域生成，更新域后编号可能变化，请更新后核对"


def analyzed(tmp_path, *blocks_xml):
    return {b.index: b for b in analyze_docx(make(tmp_path, *blocks_xml), tmp_path / "s.json").structure.blocks}


def picture(tmp_path, png) -> str:
    """The XML of a paragraph with a picture (taken from a scratch document)."""
    scratch = Document()
    scratch.add_paragraph().add_run().add_picture(str(png))
    from lxml import etree
    return etree.tostring(scratch.element.body.find(W + "p"), encoding="unicode")


def fld(instr: str, result: str, rpr: str = "") -> str:
    shown = f"<w:rPr>{rpr}</w:rPr>" if rpr else ""
    return (f'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> {instr} </w:instrText></w:r>'
            f'<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r>{shown}<w:t>{result}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>')


def test_a_table_caption_without_a_hyphen_next_to_its_table_is_a_caption_with_confidence_085(tmp_path):
    """The real draft: a bold "表1 实验统计" right above the table was a heading_3 with confidence 0.4."""
    blocks = analyzed(tmp_path, H1, para([run("表1 实验统计", b=True, messy=False)], messy=False), TABLE)
    assert (blocks[2].role, blocks[2].confidence) == ("table_caption", 0.85)


def test_a_figure_caption_without_a_hyphen_next_to_its_figure_is_a_caption(tmp_path, png):
    blocks = analyzed(tmp_path, H1, picture(tmp_path, png), plain("图 1 网络结构"))
    assert (blocks[3].role, blocks[3].confidence) == ("figure_caption", 0.85)


def test_a_caption_without_a_hyphen_that_is_not_next_to_a_figure_or_table_is_left_to_a_person(tmp_path):
    blocks = analyzed(tmp_path, H1, plain("正文。"), para([run("表1 实验统计", b=True, messy=False)], messy=False), plain("别的正文。"))
    assert blocks[3].role == "heading_3" and blocks[3].confidence < 0.8


def test_a_sentence_that_starts_like_a_loose_caption_next_to_a_table_is_not_a_caption(tmp_path):
    blocks = analyzed(tmp_path, H1, plain("表1 给出了各类缺陷的数量，可以看出划痕最多。"), TABLE)
    assert blocks[2].role == "body"


@pytest.mark.parametrize("text, noted", [("表1 实验统计", True), ("表1-1 实验统计", False), ("表 1-1 实验统计", True),
                                          ("表1.1 实验统计", True), ("表A-1 实验统计", False)])
def test_a_caption_number_that_is_not_in_the_form_of_the_school_is_reported_and_not_rewritten(run_source, tmp_path, text, noted):
    result = build_tiny(run_source, tmp_path, H1, plain(text), TABLE)
    assert [m for m in messages(result) if SYMBOL_NOTE in m] != [] if noted else not [m for m in messages(result) if SYMBOL_NOTE in m]
    assert text in [para_text(p) for p in out_paragraphs(result)]


@pytest.mark.parametrize("caption", [
    run("表 ", messy=False) + fld("SEQ 表 \\* ARABIC", "1") + run(" 实验统计", messy=False),
    run("图 ", messy=False) + fld("STYLEREF 1 \\s", "2") + run("-", messy=False) + fld("SEQ 图 \\* ARABIC \\s 1", "1") + run(" 结构", messy=False),
])
def test_a_caption_made_by_word_with_a_seq_or_styleref_field_is_a_caption_and_is_reported(run_source, tmp_path, caption):
    blocks = analyzed(tmp_path, H1, plain("正文。"), para([caption], messy=False), plain("别的正文。"))
    assert blocks[3].role in ("table_caption", "figure_caption") and blocks[3].confidence >= 0.8
    result = build_tiny(run_source, tmp_path / "b", H1, plain("正文。"), para([caption], messy=False), plain("别的正文。")) \
        if (tmp_path / "b").mkdir() is None else None
    assert len([m for m in messages(result) if FIELD_NOTE in m]) == 1


def test_a_superscript_cross_reference_result_is_reported(run_source, tmp_path):
    sup = '<w:vertAlign w:val="superscript"/>'
    result = build_tiny(run_source, tmp_path, H1, para([run("见文献", messy=False) + fld("REF _Ref1 \\h", "[3]", sup) + run("。", messy=False)], messy=False))
    found = [m for m in messages(result) if "上标" in m and "更新域" in m]
    assert len(found) == 1 and "第 2 个块" in found[0]
    plain_ref = build_tiny(run_source, tmp_path / "p", H1, para([run("见", messy=False) + fld("REF _Ref1 \\h", "[3]") + run("。", messy=False)], messy=False)) \
        if (tmp_path / "p").mkdir() is None else None
    assert not [m for m in messages(plain_ref) if "上标" in m]


# ----- 4: landscape pages ------------------------------------------------------------------------------

def section_end(w: int, h: int, orient: str = "") -> str:
    attr = f' w:orient="{orient}"' if orient else ""
    return f'<w:p><w:pPr><w:sectPr><w:pgSz w:w="{w}" w:h="{h}"{attr}/></w:sectPr></w:pPr><w:r><w:t>横向页最后一段。</w:t></w:r></w:p>'


@pytest.mark.parametrize("orient", ["landscape", ""])
def test_a_landscape_section_is_reported_with_its_blocks(run_source, tmp_path, orient):
    result = build_tiny(run_source, tmp_path, H1, section_end(16838, 11906, orient), plain("纵向正文。"))
    found = [str(w) for w in result.result.warnings if "横向" in w.message]
    assert len(found) == 1 and "第 1～2 个块" in found[0] and "纵向" in found[0]


def test_a_portrait_section_break_is_not_reported(run_source, tmp_path):
    result = build_tiny(run_source, tmp_path, H1, section_end(11906, 16838), plain("纵向正文。"))
    assert not [m for m in messages(result) if "横向" in m]


def test_a_landscape_last_section_is_reported(run_source, tmp_path):
    path = make(tmp_path, H1, plain("正文。"))
    doc = Document(str(path))
    section = doc.sections[0]
    from docx.enum.section import WD_ORIENT
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = section.page_height, section.page_width
    doc.save(str(path))
    result = run_source(path, partial=True, edits={})
    found = [str(w) for w in result.result.warnings if "横向" in w.message]
    assert len(found) == 1 and "第 1～2 个块" in found[0]


# ----- 5: the audit compares headings -------------------------------------------------------------------

from docx_samples import edit_part  # noqa: E402

from thesis_format.build.docx_audit import audit  # noqa: E402
from thesis_format.profile import load_profile  # noqa: E402

PROFILE = load_profile("bigc")


def test_a_heading_text_that_was_changed_is_reported_by_the_audit(run_source, tmp_path):
    result = build_tiny(run_source, tmp_path, H1, broken("1.1 研究", "背景"), plain("正文。"))
    assert audit(result.structure, result.output, PROFILE) == []
    flat = edit_part(result.output, tmp_path / "flat.docx", "word/document.xml", lambda x: x.replace("<w:br/>", ""))
    problems = audit(result.structure, flat, PROFILE)
    assert len(problems) == 1 and "标题" in problems[0] and "研究背景" in problems[0]


def test_a_heading_that_is_missing_or_renamed_in_the_output_is_reported(built_draft, tmp_path):
    renamed = edit_part(built_draft.output, tmp_path / "r.docx", "word/document.xml", lambda x: x.replace("网络结构</w:t>", "网络构造</w:t>", 1))
    problems = audit(built_draft.structure, renamed, PROFILE, ["figures", "tables"])
    assert any("标题" in p and "网络结构" in p and "网络构造" in p for p in problems)
