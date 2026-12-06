import pytest
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from markdown_it.token import Token

from thesis_format.layout.xmlutil import text_of
from thesis_format.analyze.markdown_analyzer import make_parser
from thesis_format.build.inline import InlineContext, render_inline
from thesis_format.errors import MarkdownError
from thesis_format.layout.footnotes import FootnoteCollector


def _text_token(text):
    token = Token("text", "", 0)
    token.content = text
    return token


def make_ctx(**kw):
    ctx = dict(
        refs={"fig:a": "图1-1", "eq:e": "式（2-1）"},
        footnote_tokens={"1": [_text_token("脚注内容")]},
        collector=FootnoteCollector(),
        warnings=[],
        source_name="t.md",
    )
    ctx.update(kw)
    return InlineContext(**ctx)


def render(text, ctx=None, **kw):
    ctx = ctx or make_ctx()
    p = OxmlElement("w:p")
    # parse as a whole document so footnote definitions are known to the parser
    tokens = next(t for t in make_parser().parse(text + "\n\n[^1]: x") if t.type == "inline").children
    render_inline(p, tokens, ctx, 5, **kw)
    return p, ctx


def runs(p):
    return [(text_of(r), r.find(qn("w:rPr")) is not None and r.find(qn("w:rPr")).find(qn("w:vertAlign")) is not None)
            for r in p.findall(qn("w:r")) if r.find(qn("w:t")) is not None]


def test_citations_become_superscript_runs():
    p, _ = render("作用[1,3-5]在，见[2]15-19。")
    assert runs(p) == [("作用", False), ("[1,3-5]", True), ("在，见", False), ("[2]15-19", True), ("。", False)]


def test_citations_can_be_switched_off():
    p, _ = render("作用[1]在", citations=False)
    assert runs(p) == [("作用[1]在", False)]


def test_cross_reference_is_replaced_by_the_number():
    p, _ = render("如[@fig:a]所示，见[@eq:e]。")
    assert text_of(p) == "如图1-1所示，见式（2-1）。"


def test_unknown_cross_reference_is_an_error_with_the_line():
    with pytest.raises(MarkdownError) as info:
        render("见[@fig:zzz]")
    assert info.value.line == 5


def test_bold_italic_and_code():
    p, _ = render("普通**粗**和*斜*以及`code`")
    rs = p.findall(qn("w:r"))
    assert [text_of(r) for r in rs] == ["普通", "粗", "和", "斜", "以及", "code"]
    assert rs[1].find(qn("w:rPr")).find(qn("w:b")) is not None
    assert rs[3].find(qn("w:rPr")).find(qn("w:i")) is not None
    assert rs[5].find(qn("w:rPr")).find(qn("w:rFonts")).get(qn("w:ascii")) == "Courier New"
    assert rs[0].find(qn("w:rPr")) is None  # no direct format on plain text


def test_inline_math_becomes_omml():
    p, ctx = render("设 $x^2$ 为")
    assert len(p.findall(qn("m:oMath"))) == 1
    assert ctx.warnings == []


def test_inline_math_is_converted_in_inline_style(monkeypatch):
    from thesis_format.layout import equations

    seen = []
    real = equations.latex_to_omml
    monkeypatch.setattr(equations, "latex_to_omml", lambda latex, display=True: seen.append(display) or real(latex))
    render("设 $x^2$ 为")
    assert seen == [False]


def test_unsupported_inline_math_is_red_and_reported(fake_unsupported_math):
    p, ctx = render(r"设 $\unsupportedcmd$ 为")
    red = p.xpath('.//w:r[w:rPr/w:color/@w:val="FF0000"]')
    assert [text_of(r) for r in red] == [r"$\unsupportedcmd$"]
    assert [(w.kind, w.location) for w in ctx.warnings] == [("math", "t.md:5")]


def test_footnote_reference_registers_the_text():
    p, ctx = render("正文[^1]。")
    assert [text_of(el_) for entry in ctx.collector.entries for el_ in entry] == ["脚注内容"]
    assert p.xpath("string(.//w:footnoteReference/@w:id)") == "1"
    assert p.xpath("string(.//w:rStyle/@w:val)") == "FootnoteReference"


def test_undefined_footnote_label_is_an_error():
    token = Token("footnote_ref", "", 0)
    token.meta = {"label": "9"}
    with pytest.raises(MarkdownError, match="没有定义"):
        render_inline(OxmlElement("w:p"), [token], make_ctx(), 5)


def test_soft_break_adds_a_space_only_between_latin_words():
    p, _ = render("abc\ndef")
    assert text_of(p) == "abc def"
    p, _ = render("中文\n继续")
    assert text_of(p) == "中文继续"


def test_footnotes_keep_bold_italic_and_inline_formulas():
    from thesis_format.analyze.markdown_analyzer import make_parser

    inlines = [t for t in make_parser().parse("见[^1]\n\n[^1]: **粗**和*斜*以及 $x^2$ 公式。") if t.type == "inline"]
    ctx = make_ctx(footnote_tokens={"1": inlines[1].children})
    render_inline(OxmlElement("w:p"), inlines[0].children, ctx, 5)
    (entry,) = ctx.collector.entries
    assert [c.tag.split("}")[1] for c in entry] == ["r", "r", "r", "r", "oMath", "r"]
    assert entry[0].find(qn("w:rPr")).find(qn("w:b")) is not None
    assert entry[2].find(qn("w:rPr")).find(qn("w:i")) is not None
    assert ctx.warnings == []


def test_citations_are_superscript_after_wenxian_and_across_runs():
    p, _ = render("文献[12]提出，**文献**[3]和 `x` 文献 [4]；研究[5]表明")
    assert [t for t, sup in runs(p) if sup] == ["[12]", "[3]", "[4]", "[5]"]
    assert "".join(t for t, _ in runs(p)) == "文献[12]提出，文献[3]和 x 文献 [4]；研究[5]表明"


def test_footnotes_follow_the_same_citation_rule():
    from thesis_format.analyze.markdown_analyzer import make_parser

    inlines = [t for t in make_parser().parse("见[^1]\n\n[^1]: 参考文献[7]指出，另见[8]。") if t.type == "inline"]
    ctx = make_ctx(footnote_tokens={"1": inlines[1].children})
    render_inline(OxmlElement("w:p"), inlines[0].children, ctx, 5)
    (entry,) = ctx.collector.entries
    got = [(text_of(r), r.find(qn("w:rPr")) is not None and r.find(qn("w:rPr")).find(qn("w:vertAlign")) is not None) for r in entry]
    assert got == [("参考文献", False), ("[7]", True), ("指出，另见", False), ("[8]", True), ("。", False)]


def test_text_run_font_fills_all_four_font_slots():
    from thesis_format.layout.xmlutil import text_run

    fonts = text_run("x", font="Courier New").find(qn("w:rPr")).find(qn("w:rFonts"))
    for slot in ("ascii", "hAnsi", "eastAsia", "cs"):
        assert fonts.get(qn(f"w:{slot}")) == "Courier New"
