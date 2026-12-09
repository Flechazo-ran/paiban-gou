import pytest
from docx.oxml.ns import qn

from paiban_gou.layout.package import new_document
from paiban_gou.layout.tables import TableCell, add_three_line_table
from paiban_gou.layout.xmlutil import text_of, text_run
from paiban_gou.profile import load_profile


@pytest.fixture(scope="module")
def profile():
    return load_profile("bigc")


def cell(text, **kw):
    return TableCell([text_run(text)] if text else [], **kw)


def borders(tc):
    b = tc.find(qn("w:tcPr")).find(qn("w:tcBorders"))
    return {side.tag.split("}")[1]: (side.get(qn("w:val")), side.get(qn("w:sz"))) for side in b}


def simple(profile, header_rows=1):
    doc = new_document()
    rows = [[cell("项目"), cell("值")], [cell("a"), cell("1")], [cell("b"), cell("2")]]
    return add_three_line_table(doc, profile, rows, header_rows)


def test_rules_are_1_5_0_5_1_5_and_nothing_else(profile):
    tbl = simple(profile)
    rows = tbl.findall(qn("w:tr"))
    top = [borders(tc) for tc in rows[0].findall(qn("w:tc"))]
    mid = [borders(tc) for tc in rows[1].findall(qn("w:tc"))]
    last = [borders(tc) for tc in rows[2].findall(qn("w:tc"))]
    assert top[0] == {"top": ("single", "12"), "left": ("nil", None), "bottom": ("single", "4"), "right": ("nil", None)}
    assert mid[0] == {"top": ("single", "4"), "left": ("nil", None), "bottom": ("nil", None), "right": ("nil", None)}
    assert last[1] == {"top": ("nil", None), "left": ("nil", None), "bottom": ("single", "12"), "right": ("nil", None)}


def test_table_level_borders_have_only_top_and_bottom(profile):
    b = simple(profile).find(qn("w:tblPr")).find(qn("w:tblBorders"))
    got = {s.tag.split("}")[1]: s.get(qn("w:val")) for s in b}
    assert got == {"top": "single", "left": "nil", "bottom": "single", "right": "nil", "insideH": "nil", "insideV": "nil"}


def test_header_rows_repeat_and_table_is_centered_fixed(profile):
    tbl = simple(profile, header_rows=1)
    flags = [r.find(qn("w:trPr")).find(qn("w:tblHeader")) is not None for r in tbl.findall(qn("w:tr"))]
    assert flags == [True, False, False]
    assert tbl.find(qn("w:tblPr")).find(qn("w:jc")).get(qn("w:val")) == "center"
    assert [g.get(qn("w:w")) for g in tbl.find(qn("w:tblGrid"))] == ["4252", "4252"]
    assert all(tr.find(qn("w:trPr")).find(qn("w:cantSplit")) is not None for tr in tbl.findall(qn("w:tr")))


def test_multi_row_header_with_merged_cells(profile):
    doc = new_document()
    rows = [
        [cell("方法", vmerge="restart"), cell("误差", colspan=2), cell("耗时", vmerge="restart")],
        [cell("", vmerge="continue"), cell("均值"), cell("最大值"), cell("", vmerge="continue")],
        [cell("A"), cell("1"), cell("2"), cell("3")],
    ]
    tbl = add_three_line_table(doc, profile, rows, header_rows=2)
    trs = tbl.findall(qn("w:tr"))
    assert [t.find(qn("w:trPr")).find(qn("w:tblHeader")) is not None for t in trs] == [True, True, False]
    first = trs[0].findall(qn("w:tc"))
    assert first[1].find(qn("w:tcPr")).find(qn("w:gridSpan")).get(qn("w:val")) == "2"
    assert first[1].find(qn("w:tcPr")).find(qn("w:tcW")).get(qn("w:w")) == "4252"
    assert first[0].find(qn("w:tcPr")).find(qn("w:vMerge")).get(qn("w:val")) == "restart"
    second = trs[1].findall(qn("w:tc"))
    assert second[0].find(qn("w:tcPr")).find(qn("w:vMerge")) is not None
    # the header rule sits under the LAST header row, including the continued merge cells
    assert borders(second[0])["bottom"] == ("single", "4")
    assert borders(second[1])["bottom"] == ("single", "4")
    assert borders(first[1])["bottom"] == ("nil", None)  # no rule between header rows
    assert borders(trs[2].findall(qn("w:tc"))[0])["top"] == ("single", "4")


def test_cells_use_the_table_text_style_and_keep_content(profile):
    tbl = simple(profile)
    assert tbl.xpath("string(.//w:tc[1]/w:p/w:pPr/w:pStyle/@w:val)") == "TableText"
    assert text_of(tbl) == "项目值a1b2"


def test_explicit_widths_are_used(profile):
    doc = new_document()
    rows = [[cell("a"), cell("b"), cell("c")]]
    tbl = add_three_line_table(doc, profile, rows, 1, widths=[1000, 2000, 3000])
    assert [g.get(qn("w:w")) for g in tbl.find(qn("w:tblGrid"))] == ["1000", "2000", "3000"]
    assert tbl.find(qn("w:tblPr")).find(qn("w:tblW")).get(qn("w:w")) == "6000"


def test_table_level_rule_weights_are_1_5_pt(profile):
    b = simple(profile).find(qn("w:tblPr")).find(qn("w:tblBorders"))
    sizes = {s.tag.split("}")[1]: s.get(qn("w:sz")) for s in b}
    assert sizes == {"top": "12", "left": None, "bottom": "12", "right": None, "insideH": None, "insideV": None}


def keeps(tbl):
    return [tr.find(f".//{qn('w:keepNext')}") is not None for tr in tbl.findall(qn("w:tr"))]


def test_a_short_table_keeps_its_rows_on_one_page_except_the_last_row(profile):
    """A table that fits in a quarter page goes to the next page whole instead of being split."""
    assert keeps(simple(profile)) == [True, True, False]


def test_a_long_table_may_break_so_no_large_gap_is_left():
    """Moving a table of half a page whole left half a page empty (WPS, 2026-12-09): a long one breaks instead,
    where the school does not forbid it (wust: keep_whole_up_to 0.25)."""
    wust = load_profile("wust")
    doc = new_document()
    rows = [[cell("项目"), cell("值")]] + [[cell(f"第{i}行"), cell(str(i))] for i in range(30)]
    assert not any(keeps(add_three_line_table(doc, wust, rows, 1)))


def test_bigc_keeps_every_table_that_fits_on_a_page_together(profile):
    """规范 4.7.5: 一般情况下插表不能拆开两页编排，如某表在一页内安排不下时，才可转页."""
    doc = new_document()
    fits = [[cell("项目"), cell("值")]] + [[cell(f"第{i}行"), cell(str(i))] for i in range(30)]
    longer = [[cell("项目"), cell("值")]] + [[cell(f"第{i}行"), cell(str(i))] for i in range(60)]
    assert keeps(add_three_line_table(doc, profile, fits, 1))[:-1] == [True] * 30
    assert not any(keeps(add_three_line_table(doc, profile, longer, 1)))  # longer than a page: it breaks anyway


def test_long_text_in_a_cell_counts_as_several_lines(profile):
    from paiban_gou.layout.tables import estimated_height_pt

    doc = new_document()
    short = add_three_line_table(doc, profile, [[cell("项目"), cell("值")], [cell("a"), cell("1")]], 1)
    long = add_three_line_table(doc, profile, [[cell("项目"), cell("值")], [cell("很长的说明" * 20), cell("1")]], 1)
    assert estimated_height_pt(long, profile) > 3 * estimated_height_pt(short, profile) / 2
