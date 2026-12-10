import pytest
from docx import Document
from docx.oxml import parse_xml
from docx_samples import NS, _TEXTBOX, append_xml

from paiban_gou.analyze import docx_patterns as pat
from paiban_gou.analyze.docx_reader import (
    StyleIndex, body_blocks, formula_children, has_visible_content, heading_level, norm, para_text, text_items,
)


def paragraph(xml: str):
    return parse_xml(f"<w:wrapper {NS}>{xml}</w:wrapper>")[0]


def test_para_text_reads_runs_hyperlinks_tabs_and_skips_field_codes_and_text_boxes():
    p = paragraph('<w:p><w:r><w:t>甲</w:t></w:r><w:r><w:tab/></w:r><w:hyperlink r:id="x"><w:r><w:t>乙</w:t></w:r></w:hyperlink>'
                  '<w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:t>丙</w:t></w:r></w:p>')
    assert para_text(p) == "甲\t乙丙"
    box = paragraph(_TEXTBOX)
    assert para_text(box) == "" and para_text(box, marks=True) == "[文本框]"  # the fallback copy is not counted twice, and a box is no picture


def test_marks_show_formulas_pictures_and_objects():
    equation = '<w:r><w:object><o:OLEObject ProgID="Equation.DSMT4"/></w:object></w:r>'
    visio = '<w:r><w:object><o:OLEObject ProgID="Visio.Drawing.15"/></w:object></w:r>'
    p = paragraph(f'<w:p><w:r><w:t>a</w:t></w:r><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>{equation}{visio}<w:r><w:drawing/></w:r></w:p>')
    assert para_text(p) == "a"
    assert para_text(p, marks=True) == "a[公式][公式][对象][图]"  # an equation object is a formula, another object is an object


def test_a_display_formula_counts_once_even_when_it_is_empty():
    assert para_text(paragraph("<w:p><m:oMathPara/></w:p>"), marks=True) == "[公式]"
    assert para_text(paragraph("<w:p><m:oMathPara><m:oMath/><m:oMath/></m:oMathPara></w:p>"), marks=True) == "[公式]"


def test_text_items_and_para_text_agree_on_offsets():
    p = paragraph('<w:p><w:r><w:t>ab</w:t><w:tab/><w:t>c</w:t></w:r></w:p>')
    assert [text for _, text in text_items(p)] == ["ab", "\t", "c"]
    assert "".join(text for _, text in text_items(p)) == para_text(p)


def test_norm_drops_every_kind_of_space():
    assert norm(" 摘 　要\t") == "摘要"


def test_has_visible_content():
    assert not has_visible_content(paragraph("<w:p><w:r><w:br/></w:r></w:p>"))
    assert not has_visible_content(paragraph('<w:p><w:r><w:t xml:space="preserve">  </w:t></w:r></w:p>'))
    assert has_visible_content(paragraph("<w:p><m:oMath/></w:p>"))
    assert has_visible_content(paragraph("<w:p><w:r><w:footnoteReference w:id='1'/></w:r></w:p>"))


def test_formula_children_finds_omml_and_equation_objects_but_not_text_or_other_objects():
    equation = '<w:r><w:object><o:OLEObject ProgID="Equation.DSMT4"/></w:object></w:r>'
    visio = '<w:r><w:object><o:OLEObject ProgID="Visio.Drawing.15"/></w:object></w:r>'
    p = paragraph(f"<w:p><w:r><w:t>x</w:t></w:r><m:oMath/><m:oMathPara/>{equation}{visio}</w:p>")
    assert [c.tag.split("}")[1] for c in formula_children(p)] == ["oMath", "oMathPara", "r"]
    for prog_id in ("Equation.3", "Equation.KSEE3", "MathType.Equation"):
        assert formula_children(paragraph(f'<w:p><w:r><w:object><o:OLEObject ProgID="{prog_id}"/></w:object></w:r></w:p>'))


def test_body_blocks_counts_paragraphs_tables_and_content_controls_but_not_the_section():
    doc = Document()
    append_xml(doc, "<w:p/><w:tbl><w:tblPr/><w:tblGrid/></w:tbl><w:sdt><w:sdtContent/></w:sdt>")
    assert [b.tag.split("}")[1] for b in body_blocks(doc)] == ["p", "tbl", "sdt"]


def test_heading_level_from_style_name_outline_level_and_direct_outline_level():
    doc = Document()
    index = StyleIndex(doc.styles.element)
    assert index.name("Heading1") == "heading 1"
    assert heading_level(paragraph('<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr></w:p>'), index) == 2
    assert heading_level(paragraph('<w:p><w:pPr><w:outlineLvl w:val="2"/></w:pPr></w:p>'), index) == 3
    assert heading_level(paragraph('<w:p><w:pPr><w:outlineLvl w:val="9"/></w:pPr></w:p>'), index) is None
    assert heading_level(paragraph('<w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr></w:p>'), index) is None
    # a style based on a heading style inherits the level
    styles = doc.styles.element
    styles.append(paragraph('<w:style w:type="paragraph" w:styleId="MyHead"><w:name w:val="my head"/><w:basedOn w:val="Heading3"/></w:style>'))
    assert heading_level(paragraph('<w:p><w:pPr><w:pStyle w:val="MyHead"/></w:pPr></w:p>'), StyleIndex(styles)) == 3


@pytest.mark.parametrize("text, level, expected", [
    ("第二章 方法设计", 1, ("第二章", "方法设计")),
    ("第1章绪论", 1, ("第1章", "绪论")),
    ("一、选题背景", 1, ("一、", "选题背景")),
    ("1.1 研究背景", 2, ("1.1", "研究背景")),
    ("1.2.1 研究现状", 3, ("1.2.1", "研究现状")),
    ("（一）问题", 2, ("（一）", "问题")),
    ("绪论", 1, ("", "绪论")),
    ("1.2.1 研究现状", 2, ("", "1.2.1 研究现状")),
])
def test_strip_heading_number(text, level, expected):
    assert pat.strip_heading_number(text, level) == expected


def test_chinese_and_arabic_numbers():
    assert [pat.parse_number(x) for x in ("12", "三", "十二", "二十", "一百零五", "x")] == [12, 3, 12, 20, 105, None]
    assert pat.numbers_in("第三章") == [3] and pat.numbers_in("1.2") == [1, 2] and pat.chapter_number("第十章 x") == 10


@pytest.mark.parametrize("text, groups", [
    ("图1-1 整体技术路线[4]", ("图", "1", "1", " ")),
    ("表A-1 给出", ("表", "A", "1", " ")),
    ("图 2.3 说明", ("图", "2", "3", " ")),
])
def test_caption_pattern(text, groups):
    assert pat.CAPTION_RE.match(text).groups()[:4] == groups


def test_equation_number_pattern_accepts_both_bracket_widths():
    for text in ("(2-1)", "（2-1）", "(3)", "(A-1)", "（ 2-1 ）"):
        assert pat.EQUATION_NUMBER_RE.match(norm(text)), text
    assert not pat.EQUATION_NUMBER_RE.match("(见上)")


def test_a_picture_inside_a_text_box_does_not_make_the_paragraph_visible_but_the_box_does():
    from paiban_gou.analyze.docx_reader import has_anchor

    inside_only = paragraph("<w:p><w:txbxContent><w:p><w:r><w:drawing/></w:r></w:p></w:txbxContent></w:p>")
    assert not has_visible_content(inside_only)
    assert has_visible_content(paragraph(_TEXTBOX))
    assert has_anchor(paragraph('<w:p><w:bookmarkStart w:id="1" w:name="b"/></w:p>')) and not has_anchor(paragraph("<w:p><w:r><w:t>x</w:t></w:r></w:p>"))
    assert has_anchor(paragraph('<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'))


# ----- a soft line break in a heading, and on/off values ---------------------------------------------------

def test_the_number_patterns_see_across_a_soft_line_break():
    from paiban_gou.analyze import docx_patterns as pat

    assert pat.strip_heading_number("1.1 研究\n背景", 2) == ("1.1", "研究\n背景")
    assert pat.strip_heading_number("1.1.1 研究\n背景", 3) == ("1.1.1", "研究\n背景")
    assert pat.strip_heading_number("第二章 方法\nMethods", 1) == ("第二章", "方法\nMethods")
    assert pat.APPENDIX_RE.match("附录A 标题\n续").group(2) == "标题\n续"
    assert pat.CAPTION_RE.match("图1-1 标题\n续").group(5) == "标题\n续"


def test_on_off_values_follow_ooxml():
    from lxml import etree

    from paiban_gou.analyze.docx_reader import is_on

    def node(val):
        attr = "" if val is None else f' w:val="{val}"'
        return etree.fromstring(f'<w:b xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"{attr}/>')

    assert [is_on(node(v)) for v in (None, "true", "1", "on", "TRUE")] == [True] * 5
    assert [is_on(node(v)) for v in ("false", "0", "off", "False")] == [False] * 4
    assert is_on(None) is False
