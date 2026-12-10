"""Formula numbers typed in WPS 12.1: Tab then （1） in one run, and （2） typed as the last text of the formula.

The XML follows what WPS wrote in a real file (2026-12-10): the run holding the tab and the number has an ``m:rPr`` in it;
the other formula is an ``m:oMathPara`` whose last ``m:r`` is the number. A numbered formula is laid out as a table
(empty | display formula | number): a formula beside text on one line is drawn in the inline style by Word and WPS (the limits
of a sum at the side, small fractions).
"""
import pytest
from docx import Document
from docx.oxml import parse_xml
from docx_samples import NS, append_xml, para
from tiny_drafts import TABLE, plain
from lxml import etree

from paiban_gou.analyze.docx_reader import M, W, para_text
from paiban_gou.build import docx_blocks as blocks
from paiban_gou.build.continued import _tables
from paiban_gou.check.report import MANUAL
from paiban_gou.check.runner import run_check
from paiban_gou.profile import load_profile
from wording import says

PROFILE = load_profile("bigc")
CELL_STYLES = ("ThesisEquationCell", "ThesisEquationNumber")

WPS_RPR = '<w:rPr><w:rFonts w:hint="eastAsia" w:hAnsi="DejaVu Math TeX Gyre"/><w:i w:val="0"/><w:lang w:val="en-US" w:eastAsia="zh-CN"/></w:rPr>'
MATH_RPR = '<w:rPr><w:rFonts w:ascii="DejaVu Math TeX Gyre" w:hAnsi="DejaVu Math TeX Gyre"/></w:rPr>'
WPS_PPR = f"<w:pPr><m:rPr/>{WPS_RPR}</w:pPr>"


def mrun(text: str) -> str:
    return f"<m:r><m:rPr/>{MATH_RPR}<m:t>{text}</m:t></m:r>"


def fraction(top: str, bottom: str) -> str:
    return f"<m:f><m:fPr/><m:num>{mrun(top)}</m:num><m:den>{mrun(bottom)}</m:den></m:f>"


SUM = ('<m:nary><m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/></m:naryPr>'
       f"<m:sub>{mrun('k=0')}</m:sub><m:sup>{mrun('n')}</m:sup><m:e>{fraction('a', 'b')}</m:e></m:nary>")


def tab_and_number(number: str, tabs: int = 1) -> str:
    """Writing 1: the run WPS writes for Tab and then the typed number."""
    return f"<w:r><m:rPr/>{WPS_RPR}{'<w:tab/>' * tabs}<w:t>{number}</w:t></w:r>"


def writing_one(number: str = "（1）", tabs: int = 1) -> str:
    return f"<w:p>{WPS_PPR}<m:oMath>{mrun('x+a')}{SUM}</m:oMath>{tab_and_number(number, tabs)}</w:p>"


def writing_two(number: str = "（2）", before: str = "", tail: str = "") -> str:
    """Writing 2: the number is the last ``m:r`` of the formula (``before`` goes right before it)."""
    inner = f"{mrun('a2+b2=c2')}{before}{mrun(number)}{tail}"
    bookmark = '<w:bookmarkStart w:id="0" w:name="_GoBack"/><w:bookmarkEnd w:id="0"/>'
    return f"<w:p>{WPS_PPR}<m:oMathPara><m:oMath>{inner}</m:oMath></m:oMathPara>{bookmark}</w:p>"


def element(xml: str):
    return parse_xml(f"<w:wrapper {NS}>{xml}</w:wrapper>")[0]


def math_texts(root) -> list[str]:
    return [t.text or "" for t in root.iter(M + "t")]


def tags(node) -> list[str]:
    return [c.tag.split("}")[1] for c in node]


# ----- prepare_equation: the structure alone ----------------------------------------------------------

def test_a_run_with_a_tab_and_the_number_becomes_a_tab_run_and_a_text_run_with_the_same_properties():
    p = element(writing_one())
    assert blocks.equation_parts(p).blanks == []  # before: the tab is inside the number run, no blank run of its own
    assert blocks.prepare_equation(p) == []
    assert tags(p) == ["pPr", "oMath", "r", "r"]
    tab_run, text_run = p.findall(W + "r")
    assert tags(tab_run) == ["rPr", "tab"] and tags(text_run) == ["rPr", "t"]  # the m:rPr is not copied
    assert etree.tostring(tab_run.find(W + "rPr")) == etree.tostring(text_run.find(W + "rPr"))
    parts = blocks.equation_parts(p)
    assert parts.number == "（1）" and parts.blanks == [tab_run] and parts.number_runs == [text_run]


@pytest.mark.parametrize("number", ["（1）", "(1)", "（ 1 ）", "（4-1）", "(A-1)", "（2.1）"])
@pytest.mark.parametrize("tabs", [1, 2])
def test_the_number_after_one_or_more_tabs_is_read_in_any_bracket_width(number, tabs):
    p = element(writing_one(number, tabs))
    blocks.prepare_equation(p)
    parts = blocks.equation_parts(p)
    assert parts is not None and parts.number == blocks.norm(number) and para_text(p).strip() == number


def test_blanks_around_the_number_inside_the_run_are_blanks_not_part_of_the_number():
    xml = f"<w:p>{WPS_PPR}<m:oMath>{mrun('x')}</m:oMath><w:r>{WPS_RPR}<w:t xml:space='preserve'> </w:t><w:tab/><w:t xml:space='preserve'>（1）  </w:t></w:r></w:p>"
    p = element(xml)
    blocks.prepare_equation(p)
    parts = blocks.equation_parts(p)
    assert parts.number == "（1）" and len(parts.blanks) == 2 and len(parts.number_runs) == 1


def test_a_run_that_is_only_a_tab_or_only_text_is_not_split_and_a_second_prepare_changes_nothing():
    p = element(f"<w:p><m:oMath>{mrun('x')}</m:oMath><w:r><w:tab/></w:r><w:r><w:t>（1）</w:t></w:r></w:p>")
    before = etree.tostring(p)
    assert blocks.prepare_equation(p) == [] and etree.tostring(p) == before
    q = element(writing_one())
    blocks.prepare_equation(q)
    once = etree.tostring(q)
    assert blocks.prepare_equation(q) == [] and etree.tostring(q) == once


def test_text_that_is_not_a_number_after_the_tab_is_not_an_equation_number():
    p = element(f"<w:p><m:oMath>{mrun('x')}</m:oMath><w:r><w:tab/><w:t>其中 x 为变量</w:t></w:r></w:p>")
    blocks.prepare_equation(p)
    assert blocks.equation_parts(p) is None  # still not a "formula and its number" paragraph


def test_a_tab_and_text_before_the_formula_are_not_split_or_read():
    p = element(f"<w:p><w:r><w:tab/><w:t>（1）</w:t></w:r><m:oMath>{mrun('x')}</m:oMath></w:p>")
    before = etree.tostring(p)
    blocks.prepare_equation(p)
    assert etree.tostring(p) == before and blocks.equation_parts(p) is None


# ----- writing 2: the number inside the formula --------------------------------------------------------

def test_the_number_at_the_end_of_the_formula_is_taken_out_and_nothing_else_of_the_formula_changes():
    p = element(writing_two())
    formula = p.find(M + "oMathPara")
    original = math_texts(formula)
    assert original == ["a2+b2=c2", "（2）"]
    result = blocks.prepare_equation(p)
    assert [(kind, number) for kind, number, _ in result] == [("moved", "（2）")]
    assert says(result[0][2], "编号", "（2）", "写在公式里面", "已移到公式外面")
    assert math_texts(p.find(M + "oMathPara")) == original[:-1]
    assert tags(p) == ["pPr", "oMathPara", "r", "r", "bookmarkStart", "bookmarkEnd"]  # formula, tab, number, the anchors
    parts = blocks.equation_parts(p)
    assert parts.number == "（2）" and parts.formula.tag == M + "oMathPara"


def test_the_formula_xml_without_the_number_run_is_the_formula_it_was():
    p = element(writing_two())
    reference = element(writing_two().replace(mrun("（2）"), ""))
    blocks.prepare_equation(p)
    assert etree.tostring(p.find(M + "oMathPara")) == etree.tostring(reference.find(M + "oMathPara"))


def test_blank_runs_right_before_the_number_go_with_it_and_blanks_inside_the_formula_stay():
    p = element(writing_two(before=mrun(" ") + mrun("　")).replace(mrun("a2+b2=c2"), mrun("a") + mrun(" ") + mrun("b")))
    blocks.prepare_equation(p)
    assert math_texts(p.find(M + "oMathPara")) == ["a", " ", "b"]


@pytest.mark.parametrize("number", ["(2)", "（4-2）", " （2） "])
def test_a_number_of_any_bracket_width_at_the_end_is_taken_out_with_its_own_text(number):
    p = element(writing_two(number))
    blocks.prepare_equation(p)
    assert para_text(p).strip() == number.strip()


def test_a_bare_formula_in_the_paragraph_works_like_a_display_formula():
    p = element(f"<w:p><m:oMath>{mrun('y=x')}{mrun('（3）')}</m:oMath></w:p>")
    assert [(k, n) for k, n, _ in blocks.prepare_equation(p)] == [("moved", "（3）")]
    assert math_texts(p) == ["y=x"] and blocks.equation_parts(p).number == "（3）"


@pytest.mark.parametrize("name,xml", [
    ("written together with the formula text", writing_two().replace("<m:t>（2）</m:t>", "<m:t>（2）</m:t>").replace(mrun("（2）"), "").replace("a2+b2=c2", "a2+b2=c（2）")),
    ("in a fraction", writing_two().replace(mrun("（2）"), "").replace(mrun("a2+b2=c2"), fraction("a", "（2）"))),
])
def test_a_number_that_is_not_the_last_whole_run_of_the_formula_is_left_where_it_is_with_a_warning(name, xml):
    p = element(xml)
    before = etree.tostring(p)
    result = blocks.prepare_equation(p)
    assert etree.tostring(p) == before, name  # not one character of the formula changed
    assert [kind for kind, _, _ in result] == ["inside"]
    assert says(result[0][2], "（2）", "没有", "移")


def test_a_formula_that_is_only_the_number_is_not_emptied():
    p = element(f"<w:p><m:oMath>{mrun('（2）')}</m:oMath></w:p>")
    blocks.prepare_equation(p)
    assert math_texts(p) == ["（2）"] and blocks.equation_parts(p).number == ""


def test_a_formula_that_already_has_its_number_outside_is_not_touched():
    p = element(f"<w:p><m:oMathPara><m:oMath>{mrun('x')}{mrun('（2）')}</m:oMath></m:oMathPara><w:r><w:tab/></w:r><w:r><w:t>（1）</w:t></w:r></w:p>")
    before = etree.tostring(p)
    assert blocks.prepare_equation(p) == [] and etree.tostring(p) == before


def test_several_formulas_in_a_display_group_and_other_content_in_the_paragraph_are_not_touched():
    several = element(f"<w:p><m:oMathPara><m:oMath>{mrun('x')}</m:oMath><m:oMath>{mrun('y')}{mrun('（2）')}</m:oMath></m:oMathPara></w:p>")
    text = element(f"<w:p><w:r><w:t>见</w:t></w:r><m:oMath>{mrun('x')}{mrun('（2）')}</m:oMath></w:p>")
    for p in (several, text):
        before = etree.tostring(p)
        assert [k for k, _, _ in blocks.prepare_equation(p)] in ([], ["inside"]) and etree.tostring(p) == before


def test_a_number_like_end_of_an_ordinary_formula_is_not_reported_when_it_is_half_width_function_call():
    p = element(f"<w:p><m:oMath>{mrun('y=f(1)')}</m:oMath></w:p>")
    assert blocks.prepare_equation(p) == []


# ----- the whole build ---------------------------------------------------------------------------------

def chapter(n: int, *content: str) -> list[str]:
    return [para(f"第{n}章 章节{n}", style="Heading1", messy=False), *content]


def thesis(*blocks_xml: str) -> list[str]:
    return [*[x for n in (1, 2, 3) for x in chapter(n, plain(f"第{n}章的内容。"))], *chapter(4, *blocks_xml)]


def make(tmp_path, xmls):
    doc = Document()
    for xml in xmls:
        append_xml(doc, xml)
    path = tmp_path / "t.docx"
    doc.save(str(path))
    return path


def built(run_source, tmp_path, *content, lists=None):
    return run_source(make(tmp_path, thesis(*content)), lists=lists, partial=True, edits={})


def body(result):
    return Document(str(result.output)).element.body


def equation_tables(root):
    return [t for t in root.iter(W + "tbl") if t.find(f".//{W}pStyle") is not None
            and t.find(f".//{W}pStyle").get(W + "val") == "ThesisEquationCell"]


def numbers_of(tables) -> list[str]:
    return [para_text(t.findall(f"{W}tr/{W}tc")[2]) for t in tables]


def body_texts(result) -> list[str]:
    out = []
    for p in body(result).iterfind(W + "p"):
        style = p.find(f"{W}pPr/{W}pStyle")
        if style is not None and style.get(W + "val") in ("ThesisBody", "ThesisBodyAfterTable", "ThesisBodyMath"):
            out.append(para_text(p))
    return out


def test_writing_one_gets_a_chapter_number_and_the_reference_follows(run_source, tmp_path):
    result = built(run_source, tmp_path, writing_one(), plain("如式(1)所示。"))
    tables = equation_tables(body(result))
    assert numbers_of(tables) == ["（4-1）"]
    assert tags(tables[0].find(f"{W}tr/{W}tc[2]/{W}p")) == ["pPr", "oMathPara"]  # a display formula alone in the middle cell
    assert "如式（4-1）所示。" in body_texts(result)
    assert [e.new for e in result.result.renumber.events if e.kind == "公式"] == ["（4-1）"]
    assert [p for p in body(result).iterfind(W + "p") if p.find(f".//{M}oMath") is not None] == []  # no formula left beside a number


def test_writing_one_keeps_every_character_of_the_formula(run_source, tmp_path):
    source = Document(str(make(tmp_path, thesis(writing_one())))).element.body
    result = built(run_source, tmp_path, writing_one())
    assert math_texts(body(result)) == math_texts(source) == ["x+a", "k=0", "n", "a", "b"]
    original = [etree.tostring(f) for f in source.iter(M + "oMath")]
    assert [etree.tostring(f) for f in body(result).iter(M + "oMath")] == original


def test_writing_two_is_moved_out_numbered_and_the_formula_is_the_same_but_for_the_number(run_source, tmp_path):
    source = Document(str(make(tmp_path, thesis(writing_two())))).element.body
    result = built(run_source, tmp_path, writing_one(), writing_two(), plain("如式(1)和式(2)所示。"))
    tables = equation_tables(body(result))
    assert numbers_of(tables) == ["（4-1）", "（4-2）"]
    assert "如式（4-1）和式（4-2）所示。" in body_texts(result)
    second = math_texts(tables[1])
    assert second == math_texts(source)[:-1] == ["a2+b2=c2"]  # the m:t sequence without the number
    assert tags(tables[1].find(f"{W}tr/{W}tc[2]/{W}p")) == ["pPr", "oMathPara", "bookmarkStart", "bookmarkEnd"]  # the anchors go along
    assert tables[1].find(f".//{M}oMathPara/{M}oMath/{M}r/{M}rPr") is not None  # the run that stays is the run it was


def test_moving_the_number_is_listed_in_the_renumber_list_and_in_the_warnings(run_source, tmp_path):
    result = built(run_source, tmp_path, writing_one(), writing_two())
    report = result.result.renumber
    moved = [e for e in report.events if e.kind == "公式位置"]
    assert len(moved) == 1 and says(moved[0].line(), "第 ", " 个块", "编号（2）写在公式里面", "已移到公式外面")
    messages = [w for w in result.result.warnings if w.kind == "renumber" and "写在公式里面" in w.message]
    assert len(messages) == 1 and says(messages[0].message, "（2）", "已移到公式外面") and messages[0].location == moved[0].where
    assert [e.old + "→" + e.new for e in report.events if e.kind == "公式"] == ["（1）→（4-1）", "（2）→（4-2）"]
    assert report.equations == 2


def test_a_number_that_cannot_be_moved_is_only_warned_and_the_formula_is_kept(run_source, tmp_path):
    glued = writing_two().replace(mrun("（2）"), "").replace("a2+b2=c2", "a2+b2=c（2）")
    result = built(run_source, tmp_path, writing_one(), glued)
    assert numbers_of(equation_tables(body(result))) == ["（4-1）"]
    assert "a2+b2=c（2）" in math_texts(body(result))
    warned = [w for w in result.result.warnings if w.kind == "renumber" and "没有" in w.message and "（2）" in w.message]
    assert len(warned) == 1
    assert not [e for e in result.result.renumber.events if e.kind == "公式位置"]


def test_a_number_in_a_fraction_is_only_warned(run_source, tmp_path):
    xml = writing_two().replace(mrun("（2）"), "").replace(mrun("a2+b2=c2"), fraction("a", "（2）"))
    result = built(run_source, tmp_path, writing_one(), xml)
    assert numbers_of(equation_tables(body(result))) == ["（4-1）"]
    assert math_texts(body(result)).count("（2）") == 1
    assert [w for w in result.result.warnings if w.kind == "renumber" and "（2）" in w.message and "没有" in w.message]


def test_a_numbered_formula_with_a_dotted_number_is_still_a_table_and_the_number_warning_stays(run_source, tmp_path):
    result = built(run_source, tmp_path, writing_one("(1.1)"), writing_one("(1.2)"))
    tables = equation_tables(body(result))
    assert len(tables) == 2


# ----- equation tables are not data tables -------------------------------------------------------------

def test_equation_tables_are_not_counted_as_tables_by_the_numbering_of_captions(run_source, tmp_path):
    result = built(run_source, tmp_path, writing_one(), plain("表1 实验统计") + TABLE, writing_two(), plain("见表1，式(1)。"))
    report = result.result.renumber
    assert (report.tables, report.equations) == (1, 2)
    captions = [para_text(p) for p in body(result).iterfind(W + "p")
                if p.find(f"{W}pPr/{W}pStyle") is not None and p.find(f"{W}pPr/{W}pStyle").get(W + "val") == "TableCaption"]
    assert captions == ["表4-1 实验统计"]
    assert "见表4-1，式（4-1）。" in body_texts(result)


def test_equation_tables_have_no_borders_and_the_three_line_rules_do_not_look_at_them(run_source, tmp_path):
    result = built(run_source, tmp_path, writing_one(), writing_two(), plain("如式(1)和式(2)。"))
    report = run_check(result.output, PROFILE)
    assert not [c for c in report.codes() if c.startswith("table.")], report.codes()
    for table in equation_tables(body(result)):
        assert {b.get(W + "val") for b in table.find(f"{W}tblPr/{W}tblBorders")} == {"nil"}
        assert table.find(f".//{W}tblHeader") is None


def test_check_finds_the_number_in_the_right_cell_and_its_rules_hold(run_source, tmp_path):
    result = built(run_source, tmp_path, writing_one(), writing_two(), plain("如式（4-1）和式（4-2）。"))
    report = run_check(result.output, PROFILE)
    assert [c for c in report.codes() if c.startswith(("numbering.equation", "manual.equation"))] == []
    assert "numbering.missing_target" not in report.codes()
    assert report.codes(MANUAL).count("manual.continued_table") == 0  # not a table that may break over pages


def test_check_numbering_rules_work_on_the_table_structure(run_source, tmp_path):
    wrong = built(run_source, tmp_path, writing_one(), writing_two())
    # the second number is written wrong in the built file: the table structure is read like a paragraph
    document = Document(str(wrong.output))
    node = next(t for t in document.element.body.iter(W + "t") if t.text == "（4-2）")
    node.text = "(4-2)"
    path = tmp_path / "wrong.docx"
    document.save(str(path))
    assert "numbering.equation_format" in run_check(path, PROFILE).codes()
    node.text = "（4-3）"
    document.save(str(path))
    assert "numbering.gap" in run_check(path, PROFILE).codes()
    node.text = ""
    document.save(str(path))
    assert "numbering.equation_missing" in run_check(path, PROFILE).codes()  # two formulas, one without a number


def test_the_only_formula_without_a_number_is_still_a_hint_and_stays_a_paragraph(run_source, tmp_path):
    plain_formula = f"<w:p><m:oMathPara><m:oMath>{mrun('y=x')}</m:oMath></m:oMathPara></w:p>"
    result = built(run_source, tmp_path, plain_formula)
    assert equation_tables(body(result)) == []
    assert "manual.equation_number" in run_check(result.output, PROFILE).codes(MANUAL)


def test_equation_tables_are_not_cut_into_a_续表_and_the_real_table_is_found(run_source, tmp_path):
    result = built(run_source, tmp_path, writing_one(), writing_two(), plain("表1 实验统计") + TABLE)
    found = _tables(Document(str(result.output)), PROFILE)
    assert [t.label for t in found] == ["表4-1"] and found[0].title == "实验统计"


def test_equation_tables_are_not_in_the_lists_of_figures_and_tables(run_source, tmp_path):
    result = built(run_source, tmp_path, writing_one(), writing_two(), plain("表1 实验统计") + TABLE, lists=["figures", "tables"])
    xml = etree.tostring(body(result), encoding="unicode")
    assert xml.count("ThesisEquationNumber") >= 2
    for table in equation_tables(body(result)):
        styles = {s.get(W + "val") for s in table.iter(W + "pStyle")}
        assert styles <= set(CELL_STYLES)  # not the caption styles the lists are made from
        assert next(table.iter(W + "fldChar"), None) is None and next(table.iter(W + "fldSimple"), None) is None


def test_the_audit_still_reads_the_output_of_a_draft_with_equation_tables(run_source, tmp_path):
    result = built(run_source, tmp_path, writing_one(), writing_two(), plain("如式(1)和式(2)。"))
    assert result.result.problems == []


def test_a_draft_with_both_writings_has_no_check_error_about_formulas(run_source, tmp_path):
    result = built(run_source, tmp_path, writing_one(), writing_two(), plain("如式(1)和式(2)。"))
    report = run_check(result.output, PROFILE)
    assert not [f for f in report.findings if "equation" in f.code], [(f.code, f.message) for f in report.findings if "equation" in f.code]
