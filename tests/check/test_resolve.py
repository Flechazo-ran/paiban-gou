from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part

from thesis_format.analyze.docx_reader import W, body_blocks
from thesis_format.check.resolve import Resolver, parse_theme

STYLES = """
<w:docDefaults>
  <w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体"/><w:sz w:val="21"/></w:rPr></w:rPrDefault>
  <w:pPrDefault><w:pPr><w:spacing w:before="100"/></w:pPr></w:pPrDefault>
</w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="A"><w:name w:val="A"/><w:basedOn w:val="Normal"/>
  <w:pPr><w:jc w:val="center"/><w:ind w:firstLine="480" w:firstLineChars="200"/></w:pPr>
  <w:rPr><w:rFonts w:eastAsia="黑体" w:ascii="Arial"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="B"><w:name w:val="B"/><w:basedOn w:val="A"/>
  <w:pPr><w:spacing w:after="200"/><w:ind w:hanging="360"/></w:pPr></w:style>
<w:style w:type="character" w:styleId="Big"><w:name w:val="Big"/><w:rPr><w:sz w:val="24"/><w:b/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Numbered"><w:name w:val="Numbered"/><w:pPr><w:numPr><w:numId w:val="3"/></w:numPr></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="BoldPara"><w:name w:val="BoldPara"/><w:rPr><w:b/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="BoldBase"><w:name w:val="BoldBase"/><w:rPr><w:b/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="UnboldChild"><w:name w:val="UnboldChild"/><w:basedOn w:val="BoldBase"/><w:rPr><w:b w:val="0"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="Unbold"><w:name w:val="Unbold"/><w:rPr><w:b w:val="0"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Loop1"><w:name w:val="Loop1"/><w:basedOn w:val="Loop2"/></w:style>
<w:style w:type="paragraph" w:styleId="Loop2"><w:name w:val="Loop2"/><w:basedOn w:val="Loop1"/></w:style>
<w:style w:type="table" w:styleId="Fancy"><w:name w:val="Fancy"/>
  <w:tblStylePr w:type="firstRow"><w:pPr><w:jc w:val="right"/></w:pPr><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>
"""

#: the fonts part of an Office theme, as Word writes it (the East Asian typeface is empty, scripts are listed)
THEME = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office"><a:themeElements>
<a:fontScheme name="Office">
<a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/>
<a:font script="Hans" typeface="等线 Light"/><a:font script="Jpan" typeface="游ゴシック Light"/></a:majorFont>
<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/>
<a:font script="Hans" typeface="等线"/><a:font script="Hant" typeface="新細明體"/><a:font script="Jpan" typeface="游明朝"/></a:minorFont>
</a:fontScheme></a:themeElements></a:theme>""".encode("utf-8")


def first(doc, tag="p"):
    return next(b for b in body_blocks(doc) if b.tag == W + tag)


def run_of(doc_with, body, styles=STYLES, **kwargs):
    """The format of the first run of the first paragraph of ``body``."""
    doc = doc_with(styles, body)
    p = first(doc)
    return Resolver(doc, **kwargs).run_format(p.find(W + "r"), p)


def test_paragraph_properties_merge_one_attribute_at_a_time(doc_with):
    body = '<w:p><w:pPr><w:pStyle w:val="B"/><w:spacing w:line="400" w:lineRule="exact"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>'
    doc = doc_with(STYLES, body)
    fmt = Resolver(doc).paragraph_format(first(doc))
    assert fmt.align == "center"  # from A, two levels down
    assert (fmt.before_pt, fmt.after_pt) == (5.0, 10.0)  # before from docDefaults, after from B
    assert (fmt.line_rule, fmt.line) == ("exact", 400)  # direct
    assert fmt.first_chars is None  # B's hanging indent replaced A's first-line indent, characters included
    assert fmt.first_pt == -18.0


def test_default_paragraph_style_applies_without_pstyle(doc_with):
    doc = doc_with(STYLES, "<w:p><w:r><w:t>x</w:t></w:r></w:p>")
    fmt = Resolver(doc).paragraph_format(first(doc))
    assert fmt.align == "left"
    assert (fmt.line_rule, fmt.line) == ("auto", 240)


def test_run_fonts_size_and_bold_come_from_every_level(doc_with):
    body = ('<w:p><w:pPr><w:pStyle w:val="A"/></w:pPr><w:r><w:rPr><w:rStyle w:val="Big"/>'
            '<w:rFonts w:eastAsia="楷体"/></w:rPr><w:t>x</w:t></w:r></w:p>')
    fmt = run_of(doc_with, body)
    assert fmt.east_asia == "楷体"  # direct
    assert fmt.ascii == "Arial"  # paragraph style A
    assert fmt.size_pt == 12.0 and fmt.bold is True  # character style Big; only one level says bold
    assert fmt.italic is False and not fmt.superscript and fmt.char_style == "Big"


def test_size_comes_from_doc_defaults_and_is_unresolved_when_nothing_sets_it(doc_with):
    assert run_of(doc_with, "<w:p><w:r><w:t>x</w:t></w:r></w:p>").size_pt == 10.5
    bare = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
    fmt = run_of(doc_with, "<w:p><w:r><w:t>x</w:t></w:r></w:p>", styles=bare)
    assert fmt.size_pt is None and "size" in fmt.unresolved


def theme_blob(ea_minor: str = "") -> bytes:
    return THEME.replace('<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/>'.encode(),
                         f'<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="{ea_minor}"/>'.encode())


EA_RUN = ('<w:p><w:r><w:rPr><w:rFonts w:eastAsiaTheme="minorEastAsia" w:asciiTheme="minorHAnsi" w:ascii="Arial"/>{lang}'
          '</w:rPr><w:t>x</w:t></w:r></w:p>')


def test_parse_theme_reads_the_font_scheme():
    theme = parse_theme(THEME)
    assert (theme["minorHAnsi"], theme["minorEastAsia"], theme["minor:Hans"]) == ("Calibri", "", "等线")
    assert (theme["majorAscii"], theme["minor:Jpan"], theme["minor:Hant"]) == ("Calibri Light", "游明朝", "新細明體")


def test_theme_fonts_follow_the_language_of_the_run(doc_with):
    theme = parse_theme(THEME)
    zh = run_of(doc_with, EA_RUN.format(lang='<w:lang w:eastAsia="zh-CN"/>'), theme=theme)
    assert (zh.east_asia, zh.ascii) == ("等线", "Calibri")  # a theme name beats the explicit Arial of the same element
    for lang, expected in (("zh-TW", "新細明體"), ("ja-JP", "游明朝")):
        assert run_of(doc_with, EA_RUN.format(lang=f'<w:lang w:eastAsia="{lang}"/>'), theme=theme).east_asia == expected


def test_without_a_language_an_empty_east_asian_theme_font_is_not_guessed(doc_with):
    fmt = run_of(doc_with, EA_RUN.format(lang=""), theme=parse_theme(THEME))
    assert fmt.east_asia is None and "font" in fmt.unresolved
    named = run_of(doc_with, EA_RUN.format(lang=""), theme=parse_theme(theme_blob("宋体")))  # the theme names the typeface itself
    assert named.east_asia == "宋体" and "font" not in named.unresolved


def test_the_theme_part_of_the_document_is_read(doc_with):
    doc = doc_with(STYLES, EA_RUN.format(lang='<w:lang w:eastAsia="zh-CN"/>'))
    doc.part.relate_to(Part(PackURI("/word/theme/theme1.xml"), CT.OFC_THEME, THEME, doc.part.package), RT.THEME)
    p = first(doc)
    assert Resolver(doc).run_format(p.find(W + "r"), p).east_asia == "等线"


def test_indent_from_numbering_is_unresolved_unless_set_directly(doc_with):
    body = ('<w:p><w:pPr><w:pStyle w:val="Numbered"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>'
            '<w:p><w:pPr><w:pStyle w:val="Numbered"/><w:ind w:left="0"/></w:pPr><w:r><w:t>y</w:t></w:r></w:p>')
    doc = doc_with(STYLES, body)
    one, two = body_blocks(doc)
    resolver = Resolver(doc)
    assert "indent" in resolver.paragraph_format(one).unresolved
    assert "indent" not in resolver.paragraph_format(two).unresolved


TABLE = '<w:tbl><w:tblPr><w:tblStyle w:val="Fancy"/></w:tblPr><w:tr><w:tc>{p}</w:tc></w:tr></w:tbl>'


def test_a_conditional_table_style_only_makes_the_properties_it_sets_unresolved(doc_with):
    doc = doc_with(STYLES, TABLE.format(p="<w:p><w:r><w:t>x</w:t></w:r></w:p>"))
    p = next(first(doc, "tbl").iter(W + "p"))
    resolver = Resolver(doc)
    assert resolver.paragraph_format(p).unresolved == {"align"}  # the style sets jc and bold, nothing else
    run = resolver.run_format(p.find(W + "r"), p)
    assert run.unresolved == {"bold"} and run.bold is None and run.size_pt == 10.5


def test_direct_formatting_beats_the_conditional_style(doc_with):
    cell = '<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>x</w:t></w:r></w:p>'
    doc = doc_with(STYLES, TABLE.format(p=cell))
    p = next(first(doc, "tbl").iter(W + "p"))
    resolver = Resolver(doc)
    run = resolver.run_format(p.find(W + "r"), p)
    assert resolver.paragraph_format(p).unresolved == set() and run.unresolved == set() and run.bold is False


def test_bold_toggles_between_style_types_but_not_along_a_basedon_chain(doc_with):
    def bold(style, run_props=""):
        body = f'<w:p><w:pPr><w:pStyle w:val="{style}"/></w:pPr><w:r><w:rPr>{run_props}</w:rPr><w:t>x</w:t></w:r></w:p>'
        return run_of(doc_with, body)

    assert bold("BoldPara").bold is True  # one level says bold
    assert bold("UnboldChild").bold is False  # the nearest style of one basedOn chain wins
    both = bold("BoldPara", '<w:rStyle w:val="Big"/>')  # paragraph style and character style: a real toggle
    assert both.bold is None and "bold" in both.unresolved and both.size_pt == 12.0
    off = bold("BoldPara", '<w:rStyle w:val="Unbold"/>')
    assert off.bold is None and "bold" in off.unresolved
    assert bold("BoldPara", '<w:rStyle w:val="Big"/><w:b w:val="0"/>').bold is False  # direct formatting is absolute
    assert bold("A", '<w:rStyle w:val="Unbold"/>').bold is False  # nothing is bold


def test_a_basedon_loop_is_unresolved(doc_with):
    body = '<w:p><w:pPr><w:pStyle w:val="Loop1"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>'
    doc = doc_with(STYLES, body)
    p = first(doc)
    assert "style_chain" in Resolver(doc).paragraph_format(p).unresolved
    assert "style_chain" in Resolver(doc).run_format(p.find(W + "r"), p).unresolved


def test_underline_colour_highlight_shading_strike_and_character_style(doc_with):
    loud = ('<w:p><w:r><w:rPr><w:u w:val="single"/><w:color w:val="FF0000"/><w:highlight w:val="yellow"/>'
            '<w:shd w:val="clear" w:fill="FFFF00"/><w:strike/></w:rPr><w:t>x</w:t></w:r></w:p>')
    fmt = run_of(doc_with, loud)
    assert (fmt.underline, fmt.color, fmt.highlight, fmt.shaded, fmt.strike) == (True, "FF0000", True, True, True)
    quiet = ('<w:p><w:r><w:rPr><w:u w:val="none"/><w:color w:val="auto"/><w:highlight w:val="none"/>'
             '<w:shd w:val="clear" w:fill="auto"/></w:rPr><w:t>x</w:t></w:r></w:p>')
    fmt = run_of(doc_with, quiet)
    assert (fmt.underline, fmt.color, fmt.highlight, fmt.shaded, fmt.strike) == (False, "auto", False, False, False)
    plain = run_of(doc_with, "<w:p><w:r><w:t>x</w:t></w:r></w:p>")
    assert (plain.underline, plain.color, plain.highlight, plain.shaded, plain.char_style) == (False, None, False, False, None)


def test_paragraph_border_and_tab_stops_are_merged_and_cleared(doc_with):
    header = ('<w:style w:type="paragraph" w:styleId="H"><w:name w:val="H"/><w:basedOn w:val="Normal"/><w:pPr>'
              '<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1"/></w:pBdr>'
              '<w:tabs><w:tab w:val="center" w:pos="4320"/><w:tab w:val="right" w:pos="8504"/></w:tabs></w:pPr></w:style>')
    body = ('<w:p><w:pPr><w:pStyle w:val="H"/><w:tabs><w:tab w:val="clear" w:pos="4320"/></w:tabs></w:pPr>'
            '<w:r><w:t>x</w:t></w:r></w:p>')
    doc = doc_with(STYLES + header, body)
    fmt = Resolver(doc).paragraph_format(first(doc))
    assert fmt.border_bottom == ("single", 4) and fmt.tabs == {8504: "right"}
