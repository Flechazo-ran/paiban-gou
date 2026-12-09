"""Regression tests for the problems found in the review of P3 and in the first real draft."""
from pathlib import Path

import pytest
from docx import Document
from docx_samples import _small_table, append_xml, para, run

from paiban_gou.analyze.docx_reader import W, para_text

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


def test_strikethrough_is_cleared_with_a_warning_that_names_the_block(run_source, tmp_path):
    result = build_tiny(run_source, tmp_path, H1,
                        plain("正文"), para([run("保留", messy=False) + rpr_run("<w:strike/><w:color w:val='FF0000'/>", "划掉")
                                            + rpr_run("<w:dstrike/>", "双划")], messy=False))
    props = out_run_props(result, "划掉") + out_run_props(result, "双划")
    assert props == [[], []]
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
    from paiban_gou.analyze import docx_patterns as pat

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

from paiban_gou.analyze.docx_analyzer import analyze_docx  # noqa: E402

TABLE = _small_table(["类别", "数量"], ["划痕", "3"])
FIELD_NOTE = "更新域后 Word 会按 SEQ 重新算编号，自动改的文字会被覆盖"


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


@pytest.mark.parametrize("text", ["表1 实验统计", "表1-1 实验统计", "表 1-1 实验统计", "表1.1 实验统计", "表A-1 实验统计"])
def test_a_caption_number_in_any_form_becomes_the_number_of_the_school_without_the_old_warning(run_source, tmp_path, text):
    result = build_tiny(run_source, tmp_path, H1, plain(text), TABLE)
    assert not [m for m in messages(result) if "编号格式与学校要求" in m]
    assert "表1-1 实验统计" in [para_text(p) for p in out_paragraphs(result)]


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

from paiban_gou.build.docx_audit import audit  # noqa: E402
from paiban_gou.profile import load_profile  # noqa: E402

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


# ----- 8: the header rows of a table follow the on/off value of w:tblHeader ------------------------------

def thirteen_rows(first_mark: str, other_mark: str, extra_row="", tblpr="") -> str:
    def row(n):
        mark = first_mark if n == 0 else other_mark
        trpr = f"<w:trPr>{mark}</w:trPr>" if mark else ""
        cells = "".join(f'<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>{extra_row}</w:tcPr><w:p><w:r><w:t>r{n}c{c}</w:t></w:r></w:p></w:tc>' for c in range(2))
        return f"<w:tr>{trpr}{cells}</w:tr>"

    return (f'<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>{tblpr}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>'
            + "".join(row(n) for n in range(13)) + "</w:tbl>")


def out_table(result):
    return Document(str(result.output)).element.body.find(W + "tbl")


def edge(row, side: str):
    """``(val, sz)`` of one side of the first cell of a row."""
    node = row.find(f"{W}tc/{W}tcPr/{W}tcBorders/{W}{side}")
    return node.get(W + "val"), node.get(W + "sz")


def test_header_rows_switched_off_with_val_false_are_not_header_rows_and_the_three_lines_are_in_place(run_source, tmp_path):
    """The real draft: row 0 was ``<w:tblHeader/>``, rows 1-12 ``<w:tblHeader w:val="false"/>``: 12 header rows, the 0.75 pt rule at the bottom."""
    result = build_tiny(run_source, tmp_path, H1, thirteen_rows("<w:tblHeader/>", '<w:tblHeader w:val="false"/>'))
    tbl = out_table(result)
    rows = tbl.findall(W + "tr")
    assert len(rows) == 13
    assert edge(rows[0], "top") == ("single", "12")      # top rule 1.5 pt
    assert edge(rows[0], "bottom") == ("single", "6")    # header rule 0.75 pt under the only header row
    assert edge(rows[12], "bottom") == ("single", "12")  # bottom rule 1.5 pt
    for n in range(1, 12):
        assert edge(rows[n], "top")[0] == ("single" if n == 1 else "nil"), n
        assert edge(rows[n], "bottom")[0] == "nil", n
    borders = tbl.find(f"{W}tblPr/{W}tblBorders")
    assert borders.find(W + "top").get(W + "sz") == "12" and borders.find(W + "bottom").get(W + "sz") == "12"
    assert borders.find(W + "insideH").get(W + "val") == "nil"
    marked = [n for n, row in enumerate(rows) if row.find(f"{W}trPr/{W}tblHeader") is not None]
    assert marked == [0]


@pytest.mark.parametrize("off", ["false", "0", "off"])
def test_every_off_spelling_of_tblheader_means_no_header_and_every_on_spelling_means_header(run_source, tmp_path, off):
    result = build_tiny(run_source, tmp_path, H1, thirteen_rows(f'<w:tblHeader w:val="{off}"/>', f'<w:tblHeader w:val="{off}"/>'))
    rows = out_table(result).findall(W + "tr")
    assert edge(rows[0], "bottom") == ("single", "6")  # at least one header row: the first
    on = build_tiny(run_source, tmp_path / "on", H1, thirteen_rows('<w:tblHeader w:val="true"/>', '<w:tblHeader w:val="1"/>')) \
        if (tmp_path / "on").mkdir() is None else None
    rows = out_table(on).findall(W + "tr")
    assert edge(rows[11], "bottom")[0] == "single" and edge(rows[12], "bottom") == ("single", "12")  # all but the last row are header rows


def test_a_bold_off_run_is_not_bold_for_the_font_hint(tmp_path):
    """``<w:b w:val="0"/>`` is "not bold": a short line with it is no heading_3."""
    off = '<w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>实验设置</w:t></w:r>'
    on = '<w:r><w:rPr><w:b w:val="1"/></w:rPr><w:t>实验设置</w:t></w:r>'
    assert analyzed(tmp_path, H1, para([off], messy=False))[2].role == "body"
    assert analyzed(tmp_path / "x", H1, para([on], messy=False))[2].role == "heading_3" if (tmp_path / "x").mkdir() is None else None


def test_on_off_values_follow_ooxml():
    from lxml import etree

    from paiban_gou.analyze.docx_reader import is_on

    def node(val):
        attr = "" if val is None else f' w:val="{val}"'
        return etree.fromstring(f'<w:b xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"{attr}/>')

    assert [is_on(node(v)) for v in (None, "true", "1", "on", "TRUE")] == [True] * 5
    assert [is_on(node(v)) for v in ("false", "0", "off", "False")] == [False] * 4
    assert is_on(None) is False


# ----- 9: no background colour in a table -----------------------------------------------------------------

SHD = '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>'


def test_all_shading_and_highlight_in_a_table_is_removed(run_source, tmp_path):
    cell_run = '<w:r><w:rPr><w:highlight w:val="yellow"/><w:shd w:val="clear" w:fill="FFFF00"/></w:rPr><w:t>黄</w:t></w:r>'
    table = (f'<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>{SHD}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>'
             f'<w:tr><w:tblPrEx>{SHD}</w:tblPrEx><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>{SHD}</w:tcPr>'
             f'<w:p><w:pPr>{SHD}</w:pPr>{cell_run}</w:p></w:tc>'
             f'<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>乙</w:t></w:r></w:p></w:tc></w:tr>'
             f'<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>丙</w:t></w:r></w:p></w:tc>'
             f'<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>丁</w:t></w:r></w:p></w:tc></w:tr></w:tbl>')
    result = build_tiny(run_source, tmp_path, H1, table)
    tbl = out_table(result)
    assert list(tbl.iter(W + "shd")) == [] and list(tbl.iter(W + "highlight")) == []
    assert "".join(t.text for t in tbl.iter(W + "t")) == "黄乙丙丁"
    assert any("荧光笔" in m for m in messages(result))


def test_the_compliant_draft_has_no_shading_in_its_table(built_draft):
    assert list(out_table(built_draft).iter(W + "shd")) == []


# ----- 6: fixed titles that carry a chapter number -------------------------------------------------------------

REFS = [plain("参考文献", style="Heading1"), plain("[1] 作者. 题目[J]. 期刊, 2020."), plain("[2] 作者二. 题目二[M]. 出版社, 2021.")]


@pytest.mark.parametrize("title, role", [("9 结论", "conclusion"), ("第五章 结论", "conclusion"), ("第五章  结  论", "conclusion"),
                                         ("5、结论", "conclusion"), ("6 参考文献", "references_heading"),
                                         ("7 致谢", "acknowledgement"), ("结论", "conclusion")])
def test_a_fixed_title_with_a_number_is_the_fixed_role_with_confidence_09(tmp_path, title, role):
    blocks = analyzed(tmp_path, H1, plain("正文。"), plain(title))
    assert blocks[3].role == role
    assert blocks[3].confidence == (0.95 if title == "结论" else 0.9)


def test_a_numbered_conclusion_and_numbered_references_are_built_with_the_generated_titles(run_source, tmp_path):
    result = build_tiny(run_source, tmp_path, H1, plain("正文。"), plain("9 结论"), plain("结论正文。"),
                        plain("6 参考文献"), plain("[1] 作者. 题目[J]. 期刊, 2020."))
    titles = [para_text(p) for p in out_paragraphs(result) if p.find(f"{W}pPr/{W}pStyle").get(W + "val") == "Heading1"]
    assert "第2章  结论" in titles and "参考文献" in titles
    assert "第 3 个块" not in " ".join(messages(result, "heading"))  # the hand-typed 9 is a fixed title, not a heading to renumber


# ----- 7: text under the references that is no entry --------------------------------------------------------------

NOTE = "参考文献说明：现有27篇，其中中文15篇、英文12篇。"


def test_a_note_under_the_references_is_body_with_confidence_05_not_a_reference_item(tmp_path):
    blocks = analyzed(tmp_path, H1, *REFS, plain(NOTE), plain("说明：以上文献按出现顺序排列。"), plain("注：[2] 为专著。"))
    assert [blocks[n].role for n in (3, 4)] == ["reference_item"] * 2
    for n in (5, 6, 7):
        assert (blocks[n].role, blocks[n].confidence) == ("body", 0.5), n


def test_a_reference_without_a_label_but_with_a_type_mark_or_a_list_number_is_still_an_entry(tmp_path):
    blocks = analyzed(tmp_path, H1, *REFS, plain("Smith J. Deep learning: a survey[J]. Nature, 2020."), plain("作者三. 题目：副标题[EB/OL]. 2021."))
    assert [blocks[n].role for n in (5, 6)] == ["reference_item"] * 2


def test_a_note_under_the_references_can_be_discarded_and_the_build_goes_on(run_source, tmp_path):
    result = build_tiny(run_source, tmp_path, H1, *REFS, plain(NOTE), edits={NOTE: "discard"})
    texts = [para_text(p) for p in out_paragraphs(result)]
    assert NOTE not in texts and any(t.startswith("[2]") for t in texts)
    assert audit(result.structure, result.output, PROFILE) == []


def test_a_body_block_under_the_references_stays_in_its_place_as_body_text_with_a_warning(run_source, tmp_path):
    """The analyzer gives a note under the list "body" when it is unsure; refusing it stopped a weak model's run."""
    from paiban_gou.layout.styles import text_style_id

    run = build_tiny(run_source, tmp_path, H1, *REFS, plain(NOTE), edits={NOTE: "body"})
    assert run.result.problems == []
    texts = [(para_text(p), p.find(f"{W}pPr/{W}pStyle").get(f"{W}val")) for p in out_paragraphs(run) if para_text(p)]
    at = next(n for n, (text, _) in enumerate(texts) if text == NOTE)
    assert texts[at][1] == text_style_id("body") and texts[at - 1][0].startswith("[2]")
    warned = messages(run, "reference")
    assert any("第 5 个块" in m and "不是文献条目" in m and "按正文段落排在原位置" in m for m in warned)


def test_a_table_under_the_references_is_still_refused(run_source, tmp_path):
    from paiban_gou.errors import BuildError

    with pytest.raises(BuildError) as error:
        build_tiny(run_source, tmp_path, H1, *REFS, plain(NOTE), edits={NOTE: "table_caption"})
    message = str(error.value)
    assert "第 5 个块" in message and "reference_item" in message and "discard" in message and "body" in message


# ----- minor ------------------------------------------------------------------------------------------------------

def test_the_audit_says_in_chinese_that_a_file_is_missing_and_does_not_print_a_traceback(built_draft, tmp_path, capsys):
    from paiban_gou.build.docx_audit import main

    assert main([str(tmp_path / "none.json"), str(built_draft.output)]) == 2
    assert main([str(built_draft.structure), str(tmp_path / "none.docx")]) == 2
    out = capsys.readouterr().out
    assert out.count("文件不存在") == 2 and "none.json" in out and "none.docx" in out and "Traceback" not in out


def test_opening_a_missing_encrypted_or_broken_file_gives_three_different_chinese_errors(tmp_path):
    from paiban_gou.analyze.docx_preflight import InvalidDocxError, open_docx

    with pytest.raises(InvalidDocxError, match="文件不存在"):
        open_docx(str(tmp_path / "none.docx"))
    ole = tmp_path / "locked.docx"
    ole.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 512)
    with pytest.raises(InvalidDocxError) as error:
        open_docx(str(ole))
    assert "加密" in str(error.value) and ".doc" in str(error.value) and "WPS" in str(error.value) and "另存为 .docx" in str(error.value)
    junk = tmp_path / "junk.docx"
    junk.write_bytes(b"this is not a zip file")
    with pytest.raises(InvalidDocxError) as error:
        open_docx(str(junk))
    assert "不是有效的 .docx" in str(error.value) and "加密" not in str(error.value) and "不存在" not in str(error.value)


def test_a_draft_without_any_content_is_refused_with_partial_too(run_source, tmp_path):
    from paiban_gou.errors import BuildError

    path = tmp_path / "empty.docx"
    Document().save(str(path))
    with pytest.raises(BuildError, match="初稿里没有任何正文内容"):
        run_source(path, partial=True, edits={})


def test_a_heading_that_is_only_a_number_is_reported(run_source, tmp_path):
    result = build_tiny(run_source, tmp_path, H1, plain("第四章"), plain("正文。"))
    found = [m for m in messages(result, "heading") if "只有编号" in m]
    assert len(found) == 1 and "第 2 个块" in found[0] and "第四章" in found[0]


def test_a_second_level_heading_with_a_chinese_numeral_and_a_pause_mark_loses_that_number(run_source, tmp_path):
    from paiban_gou.analyze import docx_patterns as pat

    assert pat.strip_heading_number("一、绪论小标题", 2) == ("一、", "绪论小标题")
    assert pat.strip_heading_number("（一）绪论", 2) == ("（一）", "绪论")
    result = build_tiny(run_source, tmp_path, H1, plain("一、绪论小标题", style="Heading2"), plain("十二、另一节", style="Heading2"))
    headings = [para_text(p) for p in out_paragraphs(result) if p.find(f"{W}pPr/{W}pStyle").get(W + "val") == "Heading2"]
    assert headings == ["1.1  绪论小标题", "1.2  另一节"]
    assert not [m for m in messages(result, "heading") if "手打编号" in m]


def test_references_numbered_by_word_get_one_hint_that_names_them(run_source, tmp_path):
    auto = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
    entries = [plain(f"作者{n}. 题目{n}[J]. 期刊, 2020.", extra_ppr=auto) for n in (1, 2, 3)]
    result = build_tiny(run_source, tmp_path, H1, plain("参考文献", style="Heading1"), *entries)
    found = [str(w) for w in result.result.warnings if w.kind == "reference" and "自动编号" in w.message]
    assert len(found) == 1 and "第 3～5 个块" in found[0] and "[1]" in found[0] and "[3]" in found[0]
    texts = [para_text(p) for p in out_paragraphs(result)]
    assert "[2]\t作者2. 题目2[J]. 期刊, 2020." in texts
    hand = build_tiny(run_source, tmp_path / "h", H1, *REFS) if (tmp_path / "h").mkdir() is None else None
    assert not [w for w in hand.result.warnings if "自动编号" in w.message]


def test_the_dead_helpers_are_gone():
    from paiban_gou.build import docx_package, from_docx

    assert not hasattr(docx_package, "_owner_of") and not hasattr(from_docx, "_FRONT_ROLES")


# ----- the template decides the format: headings and captions carry no bold or italic of the draft -------------

def test_bold_italic_headings_and_captions_come_out_plain_and_body_bold_goes_too(run_source, tmp_path):
    bold, both = "<w:b/><w:bCs/>", "<w:b/><w:bCs/><w:i/><w:iCs/>"
    blocks = [H1,
              para([rpr_run(bold, "7 "), rpr_run(bold, "讨论")], style="Heading1", messy=False),
              plain("正文里有"), para([rpr_run(bold, "加粗"), rpr_run('<w:u w:val="single"/>', "下划线")], messy=False),
              para([rpr_run(both, "表5-2 示例表")], messy=False),
              _small_table(["a", "b"], ["1", "2"])]
    result = build_tiny(run_source, tmp_path, *blocks, edits={})
    assert out_run_props(result, "讨论") == [["rFonts"]]  # the heading keeps nothing of the bold but the hint of its number
    for needle in ("加粗", "下划线", "示例表"):
        assert all(not props for props in out_run_props(result, needle)), needle


# ----- the group column of a table is merged, with a warning, and the audit still agrees ------------------------

def _grouped_table() -> str:
    def row(*cells):
        body = "".join(f'<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p>'
                       f'{run(c, messy=False) if c else ""}</w:p></w:tc>' for c in cells)
        return f"<w:tr>{body}</w:tr>"

    return ('<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/>'
            '<w:gridCol w:w="2000"/></w:tblGrid>' + row("维度", "项目", "数量") + row("类别甲", "项一", "3") + row("", "项二", "4")
            + row("", "项三", "5") + row("类别乙", "项四", "6") + row("", "项五", "7") + "</w:tbl>")


def test_a_grouped_table_is_merged_with_a_warning_and_the_audit_agrees(run_source, tmp_path):
    from paiban_gou.build.docx_audit import audit
    from paiban_gou.profile import load_profile

    caption = para([rpr_run("", "表1 示例表")], messy=False)
    result = build_tiny(run_source, tmp_path, H1, plain("正文"), caption, _grouped_table(), edits={})
    table = Document(str(result.output)).element.body.find(W + "tbl")
    marks = [row.find(f"{W}tc/{W}tcPr/{W}vMerge") for row in table.findall(W + "tr")]
    assert [None if m is None else m.get(W + "val", "continue") for m in marks] == [None, "restart", "continue", "continue", "restart", "continue"]
    found = [m for m in messages(result) if "已和上方分组标签合并" in m]
    assert len(found) == 1 and "表 1-1 第一列的 3 个空单元格已和上方分组标签合并" in found[0]
    assert audit(result.structure, result.output, load_profile("bigc")) == []
