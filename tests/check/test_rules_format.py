import json
from types import SimpleNamespace

import pytest

from check_helpers import set_ppr, set_rpr
from thesis_format.analyze.docx_analyzer import analyze_docx
from thesis_format.check.report import ERROR, WARNING
from thesis_format.check.rules_format import _target, check_format


def test_the_built_sample_has_no_format_finding(docx_path, apply_rule):
    report = apply_rule(docx_path, check_format)
    assert report.findings == []
    assert report.undetermined == {}


def test_body_font_size(edited, apply_rule):
    report = apply_rule(edited(lambda d: set_rpr(d, 23, '<w:sz w:val="21"/>')), check_format)
    assert report.codes() == ["format.size"]
    message = report.of(ERROR)[0].message
    assert "正文字号是五号" in message and "应为小四" in message
    assert report.of(ERROR)[0].where.startswith("第 23 块")


def test_line_spacing_alignment_and_indent(edited, apply_rule):
    def change(doc):
        set_ppr(doc, 23, '<w:spacing w:line="360" w:lineRule="auto"/>')
        set_ppr(doc, 25, '<w:jc w:val="center"/>')
        set_ppr(doc, 26, '<w:ind w:firstLine="0" w:firstLineChars="0"/>')

    report = apply_rule(edited(change), check_format)
    assert sorted(report.codes()) == ["format.align", "format.first_line", "format.line"]
    messages = " ".join(f.message for f in report.of(ERROR))
    assert "行距是1.5 倍行距，应为固定值 20 磅" in messages
    assert "对齐方式是居中，应为左对齐" in messages
    assert "首行缩进是无，应为2 字符" in messages


def test_fonts_and_bold(edited, apply_rule):
    def change(doc):
        set_rpr(doc, 22, '<w:rFonts w:eastAsia="楷体"/>', every=True)  # a heading
        set_rpr(doc, 47, '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>', every=True)  # latin text in a body paragraph
        set_rpr(doc, 26, "<w:b/>")

    report = apply_rule(edited(change), check_format)
    assert sorted(report.codes()) == ["format.bold", "format.font_cjk", "format.font_latin"]


def test_font_aliases_count_as_the_same_font(edited, apply_rule):
    report = apply_rule(edited(lambda d: set_rpr(d, 23, '<w:rFonts w:eastAsia="SimSun"/>')), check_format)
    assert report.findings == []


def test_whole_paragraph_italic_is_a_warning(edited, apply_rule):
    report = apply_rule(edited(lambda d: set_rpr(d, 26, "<w:i/>", every=True)), check_format)
    assert report.codes() == [] and report.codes(WARNING) == ["format.italic"]


def test_reference_entries_need_the_hanging_indent(edited, apply_rule):
    report = apply_rule(edited(lambda d: set_ppr(d, 64, '<w:ind w:left="0" w:hanging="0"/>')), check_format)
    assert report.codes() == ["format.hanging"]
    assert "[1]" in report.of(ERROR)[0].message and "0.64 厘米" in report.of(ERROR)[0].message


def test_generated_titles_and_declaration_are_checked_too(edited, apply_rule):
    def change(doc):
        set_rpr(doc, 1, '<w:sz w:val="21"/>')  # the title 摘要, a discarded block for analyze
        set_ppr(doc, 85, '<w:jc w:val="right"/>')  # a paragraph of the declaration

    report = apply_rule(edited(change), check_format)
    assert sorted(report.codes()) == ["format.align", "format.size"]


def test_low_confidence_blocks_only_warn(edited, apply_rule, tmp_path):
    path = edited(lambda d: set_rpr(d, 23, '<w:sz w:val="21"/>'))
    structure = tmp_path / "s.json"
    analyze_docx(path, structure)
    data = json.loads(structure.read_text(encoding="utf-8"))
    data["blocks"][22]["confidence"] = 0.5
    structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    report = apply_rule(path, check_format, structure=structure)
    assert report.codes() == [] and report.codes(WARNING) == ["format.size"]
    assert report.of(WARNING)[0].message.endswith("（段落角色未确认）")
    data["blocks"][22]["confirmed"] = True  # once a person confirmed the role, the problem is an error again
    structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    assert apply_rule(path, check_format, structure=structure).codes() == ["format.size"]


def test_table_text_size_must_be_one_of_the_two_allowed_sizes(edited, apply_rule):
    report = apply_rule(edited(lambda d: set_rpr(d, 52, '<w:sz w:val="28"/>')), check_format)  # a cell of 表3-1
    assert report.codes() == ["format.size"]
    assert "表内文字字号是" in report.of(ERROR)[0].message


@pytest.mark.parametrize("xml, code", [
    ('<w:u w:val="single"/>', "format.underline"),
    ("<w:strike/>", "format.strike"),
    ('<w:color w:val="0000FF"/>', "format.color"),
    ('<w:highlight w:val="yellow"/>', "format.highlight"),
    ('<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>', "format.shading"),
    ('<w:rStyle w:val="Strong"/>', "format.char_style"),
])
def test_formats_the_template_does_not_keep_are_reported(edited, apply_rule, xml, code):
    report = apply_rule(edited(lambda d: set_rpr(d, 23, xml)), check_format)
    assert report.codes() == [code]


def test_paragraph_shading_is_reported(edited, apply_rule):
    report = apply_rule(edited(lambda d: set_ppr(d, 23, '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>')), check_format)
    assert report.codes() == ["format.shading"]


def test_the_character_styles_the_program_writes_itself_are_allowed(edited, apply_rule):
    report = apply_rule(edited(lambda d: set_rpr(d, 23, '<w:rStyle w:val="FootnoteReference"/>')), check_format)
    assert report.findings == []


CONDITIONAL = """
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"
  w:cs="Times New Roman"/><w:sz w:val="21"/></w:rPr></w:rPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="table" w:styleId="Fancy"><w:name w:val="Fancy"/>
  <w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>
"""


def test_a_conditional_table_style_leaves_only_the_property_it_sets_open(doc_with, apply_rule, tmp_path):
    cell = "<w:tc><w:p><w:r><w:t>甲乙 abc</w:t></w:r></w:p></w:tc>"
    body = f'<w:tbl><w:tblPr><w:tblStyle w:val="Fancy"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>{cell}</w:tr></w:tbl>'
    path = tmp_path / "conditional.docx"
    doc_with(CONDITIONAL, body).save(str(path))
    report = apply_rule(path, check_format)
    assert report.findings == [] and set(report.undetermined) == {"加粗"}  # fonts and size are checked, bold is not


def test_the_symbol_title_is_checked_when_analyze_discards_it(built_sample):
    ctx = SimpleNamespace(profile=built_sample[1])
    block = SimpleNamespace(role="discard", text="主要符号说明", in_appendix=False)
    assert _target(ctx, block, {}) == ("heading_1", "部分标题")
