import pytest
from docx import Document
from docx.oxml import parse_xml
from docx_samples import NS, omath
from tiny_drafts import H1, build_tiny, messages

from paiban_gou.analyze.docx_reader import M, W, para_text
from paiban_gou.build import docx_blocks as blocks
from paiban_gou.build.docx_clean import StyleMap
from paiban_gou.profile import load_profile

PROFILE = load_profile("bigc")
STYLES = StyleMap(final_ids=set())


def el(xml: str):
    return parse_xml(f"<w:wrapper {NS}>{xml}</w:wrapper>")[0]


def p_of(*content: str, ppr: str = ""):
    return el(f"<w:p>{ppr}{''.join(content)}</w:p>")


def run(text: str) -> str:
    return f"<w:r><w:t>{text}</w:t></w:r>"


TAB = "<w:r><w:tab/></w:r>"
BOOKMARK = '<w:bookmarkStart w:id="1" w:name="b"/><w:bookmarkEnd w:id="1"/>'


def tags(node) -> list[str]:
    return [c.tag.split("}")[1] for c in node]


# ----- headings, titles, references, keywords -----------------------------------------------------

def test_renumber_heading_replaces_the_hand_typed_number_and_returns_it():
    p = p_of(run("第"), run("二章  "), run("方法 设计"))
    assert blocks.renumber_heading(p, 1, "第2章", "  ") == ("第二章", "方法 设计")
    assert para_text(p) == "第2章  方法 设计"
    p = p_of(run("研究内容"))
    assert blocks.renumber_heading(p, 2, "1.2", "  ") == ("", "研究内容") and para_text(p) == "1.2  研究内容"


def test_the_new_number_goes_inside_the_bookmark_that_surrounds_the_title():
    """A contents entry or a REF field points at the bookmark: it has to cover the whole heading, number included."""
    p = p_of('<w:bookmarkStart w:id="1" w:name="_Toc1"/>', run("第二章  "), run("方法设计"), '<w:bookmarkEnd w:id="1"/>')
    blocks.renumber_heading(p, 1, "第2章", "  ")
    kids = [c for c in p if c.tag != W + "pPr"]
    inside = "".join(para_text(c) for c in kids[1:-1])
    assert kids[0].tag == W + "bookmarkStart" and kids[-1].tag == W + "bookmarkEnd" and inside == "第2章  方法设计"
    q = p_of('<w:bookmarkStart w:id="2" w:name="b"/>', '<w:commentRangeStart w:id="0"/>', run("研究背景"), '<w:commentRangeEnd w:id="0"/>', '<w:bookmarkEnd w:id="2"/>')
    blocks.renumber_heading(q, 2, "1.1", "  ")
    assert [c.tag.split("}")[1] for c in q] == ["bookmarkStart", "commentRangeStart", "r", "r", "commentRangeEnd", "bookmarkEnd"]
    assert para_text(q) == "1.1  研究背景"


def test_retitle_makes_the_text_exact_and_keeps_every_anchor_where_it_was():
    p = p_of('<w:bookmarkStart w:id="1" w:name="a"/>', '<w:commentRangeStart w:id="0"/>', run("致  谢"),
             '<w:commentRangeEnd w:id="0"/>', '<w:bookmarkEnd w:id="1"/>')
    blocks.retitle(p, "致谢")
    assert para_text(p) == "致谢"
    assert tags(p) == ["bookmarkStart", "commentRangeStart", "r", "commentRangeEnd", "bookmarkEnd"]


def test_a_reference_keeps_its_own_number_gets_label_and_tab_and_the_tier_style():
    p = p_of(run("[12] 张三. 题名[J]. 期刊, 2020."))
    assert blocks.format_reference(p, PROFILE, STYLES, fallback=7) == 12
    assert p.find(f"{W}pPr/{W}pStyle").get(W + "val") == "ThesisReference2"  # 10..99
    assert tags(p) == ["pPr", "r", "r", "r"] and para_text(p) == "[12]\t张三. 题名[J]. 期刊, 2020."
    q = p_of(run("没有手写编号的条目"))
    assert blocks.format_reference(q, PROFILE, STYLES, fallback=3) == 3
    assert para_text(q) == "[3]\t没有手写编号的条目" and q.find(f"{W}pPr/{W}pStyle").get(W + "val") == "ThesisReference1"


def label_marks(p) -> list[tuple[str, bool]]:
    return [(para_text(r_), r_.find(f"{W}rPr/{W}b") is not None) for r_ in p.iter(W + "r") if para_text(r_)]


def test_only_the_keyword_label_is_bold():
    p = p_of(run("关键词："), run("深度学习；检测"))
    blocks.bold_keywords_label(p)
    assert label_marks(p) == [("关键词：", True), ("深度学习；检测", False)]
    q = p_of(run("Keywords: a; b"))
    blocks.bold_keywords_label(q)
    assert label_marks(q) == [("Keywords:", True), (" a; b", False)]


def test_the_keyword_label_is_found_behind_a_bookmark_a_field_and_a_picture():
    for before in (BOOKMARK, '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> X </w:instrText></w:r>'
                   '<w:r><w:fldChar w:fldCharType="end"/></w:r>', "<w:r><w:drawing/></w:r>"):
        p = p_of(before, run("关键"), run("词：甲；乙"))
        blocks.bold_keywords_label(p)
        assert label_marks(p) == [("关键", True), ("词：", True), ("甲；乙", False)], before


def test_the_appendix_title_paragraph_keeps_its_own_content_when_the_label_is_cut_off():
    p = p_of('<w:bookmarkStart w:id="1" w:name="a"/>', run("附录A  "), '<w:hyperlink r:id="rId5"><w:r><w:t>网络参数</w:t></w:r></w:hyperlink>',
             '<w:bookmarkEnd w:id="1"/>')
    assert blocks.split_appendix_title(p) == ("A", "网络参数")
    assert para_text(p) == "网络参数" and p.find(W + "hyperlink") is not None and tags(p) == ["bookmarkStart", "hyperlink", "bookmarkEnd"]


# ----- equations -----------------------------------------------------------------------------------

def test_a_formula_with_a_half_width_number_becomes_tab_formula_tab_full_width_number():
    p = p_of(TAB, run(" "), omath(), run("(2-1)"))
    assert blocks.layout_equation(p, PROFILE, STYLES) == []
    assert p.find(f"{W}pPr/{W}pStyle").get(W + "val") == "ThesisEquation"
    assert tags(p) == ["pPr", "r", "oMath", "r", "r"]
    assert [para_text(c) for c in p if c.tag == W + "r"] == ["\t", "\t", "（2-1）"]


def test_the_bookmarks_and_comment_ranges_around_a_formula_stay_where_they_are():
    p = p_of('<w:bookmarkStart w:id="1" w:name="b"/>', '<w:commentRangeStart w:id="0"/>', omath(), run("(2-1)"),
             '<w:commentRangeEnd w:id="0"/>', '<w:bookmarkEnd w:id="1"/>')
    assert blocks.layout_equation(p, PROFILE, STYLES) == []
    assert tags(p) == ["pPr", "bookmarkStart", "commentRangeStart", "r", "oMath", "r", "r", "commentRangeEnd", "bookmarkEnd"]


def test_a_formula_without_a_number_only_gets_the_leading_tab():
    p = p_of(omath())
    assert blocks.layout_equation(p, PROFILE, STYLES) == []
    assert tags(p) == ["pPr", "r", "oMath"]


def test_a_display_formula_paragraph_only_gets_the_style():
    p = p_of("<m:oMathPara><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara>")
    assert blocks.layout_equation(p, PROFILE, STYLES) == []
    assert tags(p) == ["pPr", "oMathPara"]


def test_a_number_written_with_a_dot_is_kept_and_reported_not_rewritten():
    p = p_of(omath(), run("(2.1)"))
    warnings = blocks.layout_equation(p, PROFILE, STYLES)
    assert len(warnings) == 1 and "(2.1) 用的是点号" in warnings[0] and "（2-1）" in warnings[0]
    assert para_text(p) == "\t\t(2.1)"  # the number is exactly what the author typed


@pytest.mark.parametrize("number, expected", [("(2-1)", "（2-1）"), ("（2-1）", "（2-1）"), ("(3)", "（3）"), ("(A-1)", "（A-1）"),
                                              ("( 2 - 1 )", "（2-1）")])
def test_number_text_writes_full_width_brackets(number, expected):
    assert blocks.number_text(number.replace(" ", "")) == (expected.replace(" ", ""), None)


def test_a_structure_that_is_not_one_formula_and_one_number_is_left_alone_with_a_warning():
    field = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> SEQ eq </w:instrText></w:r>' \
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
    cases = {
        "a field": p_of(omath(), run("("), field, run(")")),
        "two formulas": p_of(omath(), run("和"), omath(), run("(1)")),
        "text before the formula": p_of(run("见"), omath(), run("(1)")),
        "text that is no number": p_of(omath(), run("其中 x 为变量")),
        "number before formula": p_of(run("(1)"), omath()),
        "a note mark": p_of(omath(), "<w:r><w:footnoteReference w:id='1'/></w:r>"),
    }
    for name, p in cases.items():
        before = [c.tag for c in p]
        before_text = para_text(p)
        warnings = blocks.layout_equation(p, PROFILE, STYLES)
        assert len(warnings) == 1 and "结构不是" in warnings[0], name
        assert [c.tag for c in p if c.tag != W + "pPr"] == before and para_text(p) == before_text, name
        assert p.find(f"{W}pPr/{W}pStyle").get(W + "val") == "ThesisEquation", name


def test_equation_parts_reads_the_structure():
    parts = blocks.equation_parts(p_of(TAB, omath(), TAB, run("("), run("2-1"), run(")"), BOOKMARK))
    assert parts.number == "(2-1)" and len(parts.blanks) == 2 and len(parts.number_runs) == 3 and len(parts.anchors) == 2
    assert blocks.equation_parts(p_of(run("没有公式"))) is None


def test_has_formula_looks_at_paragraphs_and_tables():
    assert blocks.has_formula(p_of(omath())) and not blocks.has_formula(p_of(run("只有文字")))
    assert blocks.has_formula(el(f"<w:tbl><w:tr><w:tc><w:p>{omath()}</w:p></w:tc></w:tr></w:tbl>"))


def test_omml_width_is_estimated_but_an_equation_object_has_no_width():
    narrow = p_of(omath("<m:r><m:t>x=1</m:t></m:r>"))
    wide = p_of(omath("<m:r><m:t>" + "x" * 40 + "</m:t></m:r>"))
    assert blocks.omml_width_mm(narrow, PROFILE) < PROFILE.equation.wide_threshold.mm() < blocks.omml_width_mm(wide, PROFILE)
    ole = p_of('<w:r><w:object><o:OLEObject ProgID="Equation.DSMT4"/></w:object></w:r>')
    assert blocks.omml_width_mm(ole, PROFILE) is None


def test_a_wide_formula_goes_into_the_borderless_three_column_table_with_its_anchors():
    p = p_of('<w:bookmarkStart w:id="1" w:name="b"/>', TAB, omath("<m:r><m:t>" + "x" * 40 + "</m:t></m:r>"), TAB, run("(2-1)"),
             '<w:bookmarkEnd w:id="1"/>', ppr='<w:pPr><w:pStyle w:val="ThesisEquation"/></w:pPr>')
    table, warnings = blocks.wide_equation_table(p, PROFILE, STYLES)
    assert warnings == []
    cells = table.findall(f"{W}tr/{W}tc")
    assert len(cells) == 3 and [len(c.findall(f"{W}p")) for c in cells] == [1, 1, 1]
    middle = cells[1].find(W + "p")
    assert tags(middle) == ["pPr", "bookmarkStart", "oMathPara", "bookmarkEnd"]  # alone in its cell: a display formula
    assert middle.find(f"{M}oMathPara/{M}oMath") is not None
    assert para_text(cells[2]) == "（2-1）" and para_text(cells[0]) == ""
    assert [b.get(W + "val") for b in table.find(f"{W}tblPr/{W}tblBorders")] == ["nil"] * 6


def test_a_wide_formula_with_a_dotted_number_keeps_the_number_and_hands_the_warning_back():
    p = p_of(TAB, omath("<m:r><m:t>" + "x" * 40 + "</m:t></m:r>"), TAB, run("(2.1)"), ppr='<w:pPr><w:pStyle w:val="ThesisEquation"/></w:pPr>')
    table, warnings = blocks.wide_equation_table(p, PROFILE, STYLES)
    assert para_text(table.findall(f"{W}tr/{W}tc")[2]) == "(2.1)" and len(warnings) == 1 and "点号" in warnings[0]


def test_a_wide_formula_that_is_not_a_plain_formula_and_number_is_not_turned_into_a_table():
    p = p_of(omath(), run("其中 x 为变量"), ppr='<w:pPr><w:pStyle w:val="ThesisEquation"/></w:pPr>')
    assert blocks.wide_equation_table(p, PROFILE, STYLES) is None
    assert para_text(p) == "其中 x 为变量" and p.find(M + "oMath") is not None


def eq_table(*cells: str):
    inner = "".join(f"<w:tc><w:tcPr><w:tcW w:w='100' w:type='dxa'/></w:tcPr><w:p>{c}</w:p></w:tc>" for c in cells)
    return el(f"<w:tbl><w:tblPr><w:tblStyle w:val='TableGrid'/></w:tblPr><w:tblGrid/><w:tr>{inner}</w:tr></w:tbl>")


def test_an_equation_table_loses_its_borders_and_the_last_cell_is_the_number():
    tbl = eq_table("", omath(), run("(2-1)"))
    assert blocks.restyle_equation_table(tbl, PROFILE, STYLES) == []
    assert tbl.find(f".//{W}tblStyle") is None
    assert [b.get(W + "val") for b in tbl.find(f"{W}tblPr/{W}tblBorders")] == ["nil"] * 6
    styles = [p.find(f"{W}pPr/{W}pStyle").get(W + "val") for p in tbl.iter(W + "p")]
    assert styles == ["ThesisEquationCell", "ThesisEquationCell", "ThesisEquationNumber"]
    assert para_text(list(tbl.iter(W + "p"))[-1]) == "（2-1）"


def test_a_table_that_only_looks_like_an_equation_table_is_left_alone():
    field = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> SEQ </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
    for name, tbl in {
        "text in the number cell": eq_table("", omath(), run("见式（2-1）")),
        "a field number": eq_table("", omath(), run("(") + field + run(")")),
        "formula in the last cell": eq_table("", run("(2-1)"), omath()),
        "four cells": eq_table("", "", omath(), run("(1)")),
        "two formulas": eq_table(omath(), omath(), run("(1)")),
        "two formulas in one paragraph": eq_table("", omath() + omath(), run("(1)")),
    }.items():
        before = tbl.find(f"{W}tblPr/{W}tblStyle")
        warnings = blocks.restyle_equation_table(tbl, PROFILE, STYLES)
        assert len(warnings) == 1 and "没有改动" in warnings[0], name
        assert tbl.find(f"{W}tblPr/{W}tblStyle") is before and tbl.find(f".//{W}pStyle") is None, name


# ----- tables --------------------------------------------------------------------------------------

def cell(text="", *, span=0, merge=None):
    pr = (f'<w:gridSpan w:val="{span}"/>' if span else "") + ('<w:vMerge w:val="restart"/>' if merge == "restart" else "<w:vMerge/>" if merge else "")
    return f"<w:tc><w:tcPr>{pr}</w:tcPr><w:p>{run(text) if text else ''}</w:p></w:tc>"


def table(*rows: str, marked: int = 0, tblpr: str = "<w:tblStyle w:val='TableGrid'/><w:tblInd w:w='108' w:type='dxa'/>"):
    out = []
    for n, row in enumerate(rows):
        trpr = "<w:trPr><w:tblHeader/></w:trPr>" if n < marked else ""
        out.append(f"<w:tr>{trpr}{row}</w:tr>")
    return el(f"<w:tbl><w:tblPr>{tblpr}</w:tblPr><w:tblGrid/>{''.join(out)}</w:tbl>")


@pytest.mark.parametrize("rows, marked, expected", [
    ([cell("a") + cell("b"), cell("1") + cell("2"), cell("3") + cell("4")], 0, 1),
    ([cell("a") + cell("b"), cell("1") + cell("2"), cell("3") + cell("4")], 2, 2),
    ([cell("类", merge="restart") + cell("数", span=2), cell(merge="continue") + cell("训") + cell("测"), cell("x") + cell("1") + cell("2")], 0, 2),
    ([cell("类", merge="restart") + cell("b"), cell(merge="continue") + cell("c"), cell(merge="continue") + cell("d"), cell("x") + cell("1")], 0, 3),
    ([cell("数", span=2), cell("训") + cell("测")], 0, 1),  # a table of two rows keeps at least one body row
    # a row that spans columns is not a header unless the row below it has the sub-headings
    ([cell("a") + cell("b"), cell("合计", span=2), cell("1") + cell("2")], 0, 1),
    ([cell("a") + cell("b") + cell("c"), cell("1") + cell("2", span=2), cell("3") + cell("4") + cell("5")], 0, 1),
])
def test_header_row_count(rows, marked, expected):
    assert blocks.header_row_count(table(*rows, marked=marked)) == expected


def test_restyle_table_makes_a_three_line_table_and_keeps_merges_text_and_the_rest():
    tbl = table(cell("类", merge="restart") + cell("数", span=2), cell(merge="continue") + cell("训") + cell("测"),
                cell("x") + cell("1") + cell("2"), cell("y") + cell("3") + cell("4"))
    assert blocks.restyle_table(tbl, PROFILE, STYLES) == 2
    props = tbl.find(W + "tblPr")
    assert tags(props) == ["jc", "tblInd", "tblBorders"] and props.find(W + "jc").get(W + "val") == "center"  # tblStyle gone, indent kept
    borders = {b.tag.split("}")[1]: (b.get(W + "val"), b.get(W + "sz")) for b in props.find(W + "tblBorders")}
    assert borders["top"] == ("single", "12") and borders["bottom"] == ("single", "12") and borders["left"][0] == "nil"

    def edges(row, col):
        tcpr = tbl.findall(W + "tr")[row].findall(W + "tc")[col].find(W + "tcPr")
        return {b.tag.split("}")[1]: b.get(W + "val") + (b.get(W + "sz") or "") for b in tcpr.find(W + "tcBorders")}

    assert edges(0, 0)["top"] == "single12" and edges(0, 0)["bottom"] == "nil"
    assert edges(1, 1)["bottom"] == "single4" and edges(1, 1)["top"] == "nil"  # header rule under the last header row
    assert edges(3, 0)["bottom"] == "single12" and edges(2, 0)["top"] == "single4"
    # only the header rows get a trPr (tblHeader); no cantSplit is forced
    assert [tr.find(W + "trPr") is not None and tags(tr.find(W + "trPr")) for tr in tbl.findall(W + "tr")] == [["tblHeader"]] * 2 + [False] * 2
    assert [tags(tc.find(W + "tcPr")) for tc in tbl.findall(f"{W}tr")[0].findall(W + "tc")] == [
        ["vMerge", "tcBorders", "vAlign"], ["gridSpan", "tcBorders", "vAlign"]]
    assert [para_text(p) for p in tbl.iter(W + "p")] == ["类", "数", "", "训", "测", "x", "1", "2", "y", "3", "4"]
    assert {p.find(f"{W}pPr/{W}pStyle").get(W + "val") for p in tbl.iter(W + "p")} == {"TableText"}


def test_a_floating_table_keeps_its_position_and_an_existing_cant_split_and_loses_its_shading():
    tbl = table(cell("a") + cell("b"), cell("1") + cell("2"),
                tblpr="<w:tblpPr w:leftFromText='180' w:vertAnchor='text' w:tblpY='1'/><w:shd w:val='clear' w:fill='EEEEEE'/>")
    tbl.find(W + "tr").insert(0, parse_xml(f"<w:trPr {NS}><w:cantSplit/></w:trPr>"))
    blocks.restyle_table(tbl, PROFILE, STYLES)
    props = tbl.find(W + "tblPr")
    assert tags(props) == ["tblpPr", "tblBorders"] and props.find(W + "jc") is None
    assert tags(tbl.find(f"{W}tr/{W}trPr")) == ["cantSplit", "tblHeader"]  # schema order, and nothing forced on the other rows
    assert tbl.findall(W + "tr")[1].find(W + "trPr") is None


def test_the_paragraphs_in_a_text_box_inside_a_table_cell_keep_their_style():
    box = '<w:r><w:drawing><w:txbxContent><w:p><w:pPr><w:pStyle w:val="Mine"/></w:pPr><w:r><w:t>框</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r>'
    tbl = el(f"<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:p>{run('甲')}{box}</w:p></w:tc></w:tr><w:tr><w:tc><w:p>{run('乙')}</w:p></w:tc></w:tr></w:tbl>")
    blocks.restyle_table(tbl, PROFILE, STYLES)
    assert [p.find(f"{W}pPr/{W}pStyle").get(W + "val") for p in tbl.iter(W + "p")] == ["TableText", "Mine", "TableText"]


def test_only_inline_pictures_are_measured_and_floating_ones_are_counted_separately():
    inline = lambda mm: f'<w:r><w:drawing><wp:inline><wp:extent cx="{int(mm * 36000)}" cy="100"/></wp:inline></w:drawing></w:r>'  # noqa: E731
    anchor = '<w:r><w:drawing><wp:anchor><wp:extent cx="9000000" cy="100"/></wp:anchor></w:drawing></w:r>'
    box = ('<w:r><w:drawing><wp:inline><wp:extent cx="9000000" cy="1"/></wp:inline><w:txbxContent><w:p><w:r><w:drawing><wp:inline>'
           '<wp:extent cx="9000000" cy="1"/></wp:inline></w:drawing></w:r></w:p></w:txbxContent></w:drawing></w:r>')
    assert blocks.wide_pictures(p_of(inline(100)), PROFILE) == []
    assert [round(w) for w in blocks.wide_pictures(p_of(inline(100), inline(200), anchor, box), PROFILE)] == [200]
    assert blocks.floating_pictures(p_of(inline(100), anchor)) == 1 and blocks.floating_pictures(p_of(box)) == 0


# ----- the group column of a table: label cells merge down and are centred ------------------------------------

def _vm(tbl):
    """The vertical-merge state of the first column, row by row: None, 'restart' or 'continue'."""
    out = []
    for row in tbl.findall(W + "tr"):
        mark = row.find(f"{W}tc/{W}tcPr/{W}vMerge")
        out.append(None if mark is None else mark.get(W + "val", "continue"))
    return out


def _grouped(extra_first=""):
    """The shape of a table with group labels: a header, then two group labels written on their first row only."""
    return table(cell("维度") + cell("项目") + cell("数量"),
                 cell("类别甲") + cell("项一") + cell("3"), cell() + cell("项二") + cell("4"), cell() + cell("项三") + cell("5"),
                 cell("类别乙") + cell("项四") + cell("6"), cell() + cell("项五") + cell("7"),
                 marked=1)


def test_group_labels_are_merged_down_over_the_empty_cells_and_centred_in_both_directions():
    tbl = _grouped()
    merged = []
    assert blocks.restyle_table(tbl, PROFILE, STYLES, merged=merged) == 1
    assert _vm(tbl) == [None, "restart", "continue", "continue", "restart", "continue"]
    assert merged == [3]
    first = [row.find(W + "tc") for row in tbl.findall(W + "tr")]
    assert all(c.find(f"{W}tcPr/{W}vAlign").get(W + "val") == "center" for c in first)
    assert {c.find(f"{W}p/{W}pPr/{W}pStyle").get(W + "val") for c in first} == {"TableText"}  # that style is centred
    assert [para_text(c.find(W + "p")) for c in first] == ["维度", "类别甲", "", "", "类别乙", ""]


def test_the_vertical_merge_children_follow_the_schema_order_of_the_cell_properties():
    tbl = _grouped()
    blocks.restyle_table(tbl, PROFILE, STYLES)
    for row in tbl.findall(W + "tr")[1:]:
        assert tags(row.find(f"{W}tc/{W}tcPr")) == ["vMerge", "tcBorders", "vAlign"]


def test_a_cell_with_a_picture_a_formula_or_a_field_is_not_an_empty_cell():
    for content in ('<w:r><w:drawing><wp:inline/></w:drawing></w:r>', '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>',
                    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>', '<w:r><w:tab/></w:r>'):
        tbl = table(cell("维度") + cell("项目"), cell("甲") + cell("a"),
                    f"<w:tc><w:tcPr/><w:p>{content}</w:p></w:tc>" + cell("b"), cell("乙") + cell("c"), marked=1)
        merged = []
        blocks.restyle_table(tbl, PROFILE, STYLES, merged=merged)
        assert _vm(tbl) == [None, None, None, None] and merged == [], content


def test_a_blank_cell_with_only_spaces_or_an_anchor_is_empty():
    tbl = table(cell("维度") + cell("项目"),
                cell("甲") + cell("a"),
                f'<w:tc><w:tcPr/><w:p><w:bookmarkStart w:id="1" w:name="x"/><w:r><w:t xml:space="preserve">  </w:t></w:r><w:bookmarkEnd w:id="1"/></w:p></w:tc>' + cell("b"),
                cell("乙") + cell("c"), marked=1)
    blocks.restyle_table(tbl, PROFILE, STYLES)
    assert _vm(tbl) == [None, "restart", "continue", None]


def test_the_header_rows_never_take_part():
    # an empty cell under a header label, inside the header rows (two marked), is not merged
    tbl = table(cell("维度") + cell("项目") + cell("数量"), cell() + cell("子项") + cell("个"),
                cell("甲") + cell("a") + cell("1"), cell() + cell("b") + cell("2"), cell("乙") + cell("c") + cell("3"), marked=2)
    blocks.restyle_table(tbl, PROFILE, STYLES)
    assert _vm(tbl) == [None, None, "restart", "continue", None]


def test_only_a_row_with_content_in_another_column_joins_a_group():
    tbl = table(cell("维度") + cell("项目"), cell("甲") + cell("a"), cell() + cell("b"), cell() + cell(), cell("乙") + cell("c"), marked=1)
    blocks.restyle_table(tbl, PROFILE, STYLES)
    assert _vm(tbl) == [None, "restart", "continue", None, None]


def test_one_group_or_an_empty_first_column_or_no_empty_cells_means_no_merge():
    one = table(cell("维度") + cell("项目"), cell("甲") + cell("a"), cell() + cell("b"), cell() + cell("c"), marked=1)
    empty = table(cell() + cell("项目"), cell() + cell("a"), cell() + cell("b"), marked=1)
    full = table(cell("维度") + cell("项目"), cell("甲") + cell("a"), cell("乙") + cell("b"), marked=1)
    for tbl in (one, empty, full):
        merged = []
        blocks.restyle_table(tbl, PROFILE, STYLES, merged=merged)
        assert _vm(tbl) == [None] * 3 + ([None] if tbl is one else []) and merged == []


def test_only_the_first_column_is_merged():
    tbl = table(cell("维度") + cell("项目"), cell("甲") + cell("a"), cell("乙") + cell(), cell("丙") + cell("c"), marked=1)
    blocks.restyle_table(tbl, PROFILE, STYLES)
    assert all(row.findall(W + "tc")[1].find(f"{W}tcPr/{W}vMerge") is None for row in tbl.findall(W + "tr"))


def test_a_table_that_already_merges_or_spans_is_left_alone():
    existing = table(cell("维度") + cell("项目"), cell("甲", merge="restart") + cell("a"), cell(merge="continue") + cell("b"),
                     cell("乙") + cell("c"), cell() + cell("d"), marked=1)
    spanning = table(cell("维度") + cell("项目"), cell("甲") + cell("a"), cell() + cell("b"), cell("乙", span=1) + cell("c"), marked=1)
    for tbl in (existing, spanning):
        before = _vm(tbl)
        merged = []
        blocks.restyle_table(tbl, PROFILE, STYLES, merged=merged)
        assert _vm(tbl) == before and merged == []


def test_the_rules_stay_three_lines_and_the_bottom_rule_runs_through_a_merged_last_group():
    tbl = _grouped()
    blocks.restyle_table(tbl, PROFILE, STYLES)

    def edges(row, col=0):
        tcpr = tbl.findall(W + "tr")[row].findall(W + "tc")[col].find(W + "tcPr")
        return {b.tag.split("}")[1]: (b.get(W + "val"), b.get(W + "sz")) for b in tcpr.find(W + "tcBorders")}

    last = len(tbl.findall(W + "tr")) - 1
    assert edges(last)["bottom"] == ("single", "12") and edges(last - 1)["bottom"] == ("single", "12")  # whole merged block
    # the cells of a merged block agree: the header rule on top of the first block, no line between the two blocks
    assert [edges(r)["top"] for r in (1, 2, 3)] == [("single", "4")] * 3 and [edges(r)["bottom"][0] for r in (1, 2, 3)] == ["nil"] * 3
    assert edges(4)["top"][0] == "nil" and edges(5)["top"][0] == "nil"
    assert edges(0)["bottom"] == ("single", "4")
    assert edges(last, 1)["bottom"] == ("single", "12")


def test_merging_does_not_change_any_text_of_the_table():
    tbl = _grouped()
    before = [para_text(p) for p in tbl.iter(W + "p")]
    blocks.restyle_table(tbl, PROFILE, STYLES)
    assert [para_text(p) for p in tbl.iter(W + "p")] == before


def _wide_paragraph(symbols: int, number: str = "(2-1)"):
    return p_of(TAB, omath("<m:r><m:t>" + "x" * symbols + "</m:t></m:r>"), TAB, run(number),
                ppr='<w:pPr><w:pStyle w:val="ThesisEquation"/></w:pPr>')


def _grid(table):
    return [int(g.get(W + "w")) for g in table.find(W + "tblGrid")]


def test_wide_equation_table_columns_follow_the_longest_number_of_the_document():
    alone, _ = blocks.wide_equation_table(_wide_paragraph(40), PROFILE, STYLES)
    shared, _ = blocks.wide_equation_table(_wide_paragraph(40), PROFILE, STYLES, numbers=["（2-1）", "（10-12）"])
    left, middle, right = _grid(shared)
    assert left == right and left + middle + right == 8504
    assert left > _grid(alone)[0]
    assert left * 25.4 / 1440 >= 18.3 + 2 - 0.1


def test_equation_numbers_of_a_document_are_read_from_its_equation_paragraphs():
    paragraphs = [_wide_paragraph(5, "(2-1)"), _wide_paragraph(5, "（10-12）"), _wide_paragraph(5, "(2.1)"), p_of(TAB, omath(), TAB)]
    assert blocks.equation_numbers(paragraphs) == ["（2-1）", "（10-12）"]  # a dotted number is left alone, so it is not counted


def test_a_wide_omml_formula_that_cannot_fit_gets_the_truncation_warning():
    table, warnings = blocks.wide_equation_table(_wide_paragraph(80), PROFILE, STYLES)
    assert len(warnings) == 1
    assert warnings[0].startswith("式（2-1）估计宽 ") and "可能被截断，请用 aligned 拆成多行" in warnings[0]
    _, fitting = blocks.wide_equation_table(_wide_paragraph(40), PROFILE, STYLES)
    assert fitting == []


# ----- the header rows of a table follow the on/off value of w:tblHeader -----------------------------------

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
    """The real draft: row 0 was ``<w:tblHeader/>``, rows 1-12 ``<w:tblHeader w:val="false"/>``: 12 header rows, the 0.5 pt rule at the bottom."""
    result = build_tiny(run_source, tmp_path, H1, thirteen_rows("<w:tblHeader/>", '<w:tblHeader w:val="false"/>'))
    tbl = out_table(result)
    rows = tbl.findall(W + "tr")
    assert len(rows) == 13
    assert edge(rows[0], "top") == ("single", "12")      # top rule 1.5 pt
    assert edge(rows[0], "bottom") == ("single", "4")    # header rule 0.5 pt under the only header row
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
    assert edge(rows[0], "bottom") == ("single", "4")  # at least one header row: the first
    on = build_tiny(run_source, tmp_path / "on", H1, thirteen_rows('<w:tblHeader w:val="true"/>', '<w:tblHeader w:val="1"/>')) \
        if (tmp_path / "on").mkdir() is None else None
    rows = out_table(on).findall(W + "tr")
    assert edge(rows[11], "bottom")[0] == "single" and edge(rows[12], "bottom") == ("single", "12")  # all but the last row are header rows


# ----- no background colour in a table ---------------------------------------------------------------------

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
