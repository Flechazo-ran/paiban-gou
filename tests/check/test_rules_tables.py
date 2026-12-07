from docx.oxml.ns import qn

from check_helpers import block
from thesis_format.check.report import WARNING
from thesis_format.check.rules_tables import check_tables

GRID = """
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/><w:tblPr><w:tblBorders>
<w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/>
<w:right w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/>
</w:tblBorders></w:tblPr></w:style>
"""
FANCY = """
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="table" w:styleId="Fancy"><w:name w:val="Fancy"/>
<w:tblStylePr w:type="firstRow"><w:tcPr><w:tcBorders><w:bottom w:val="single" w:sz="8"/></w:tcBorders></w:tcPr></w:tblStylePr></w:style>
"""


def table(style: str) -> str:
    cell = "<w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc>"
    row = f"<w:tr>{cell}{cell}</w:tr>"
    return (f'<w:tbl><w:tblPr><w:tblStyle w:val="{style}"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/>'
            f'<w:gridCol w:w="2000"/></w:tblGrid>{row}{row}{row}</w:tbl>')


def rows_of(doc, index):
    return block(doc, index).findall(qn("w:tr"))


def edge(row, side):
    return [c.find(qn("w:tcPr")).find(qn("w:tcBorders")).find(qn(f"w:{side}")) for c in row.findall(qn("w:tc"))]


def test_the_built_sample_has_correct_rules(docx_path, apply_rule):
    report = apply_rule(docx_path, check_tables)
    assert report.findings == [] and report.undetermined == {}


def test_a_vertical_line(edited, apply_rule):
    def change(doc):
        left = edge(rows_of(doc, 52)[1], "left")[0]
        left.set(qn("w:val"), "single")
        left.set(qn("w:sz"), "4")

    assert apply_rule(edited(change), check_tables).codes() == ["table.vertical"]


def test_top_rule_header_rule_and_inner_rule(edited, apply_rule):
    def change(doc):
        for e in edge(rows_of(doc, 52)[0], "top"):  # 1.5 pt -> 0.75 pt
            e.set(qn("w:sz"), "6")
        for e in edge(rows_of(doc, 52)[1], "top"):  # the header rule is under row 1: 0.75 pt -> 2.25 pt
            e.set(qn("w:sz"), "18")
        for e in edge(rows_of(doc, 52)[2], "bottom"):  # a rule inside the body
            e.set(qn("w:val"), "single")
            e.set(qn("w:sz"), "4")

    report = apply_rule(edited(change), check_tables)
    assert sorted(report.codes()) == ["table.header_rule", "table.inner_rule", "table.top_rule"]
    assert "顶线是 0.75 磅，应为 1.5 磅" in " ".join(f.message for f in report.findings)


def test_header_rows_should_repeat_across_pages(edited, apply_rule):
    def change(doc):
        row = rows_of(doc, 52)[0]
        row.find(qn("w:trPr")).remove(row.find(qn("w:trPr")).find(qn("w:tblHeader")))

    report = apply_rule(edited(change), check_tables)
    assert report.codes() == [] and report.codes(WARNING) == ["table.header_repeat"]


def test_borders_of_a_table_style_count(doc_with, apply_rule, tmp_path):
    doc = doc_with(GRID, table("Grid"))
    path = tmp_path / "grid.docx"
    doc.save(str(path))
    codes = apply_rule(path, check_tables).codes()
    assert "table.vertical" in codes and "table.top_rule" in codes and "table.bottom_rule" in codes


def merged_table(style: str = "") -> str:
    """The shape the build writes for a first column that merges downwards: every cell of a merged block carries the
    top rule of the block's first row and the bottom rule of its last row."""

    def cell(top, bottom, merge="", text="x"):
        edges = "".join(f'<w:{side} w:val="{"single" if sz else "nil"}"' + (f' w:sz="{sz}"' if sz else "") + "/>"
                        for side, sz in (("top", top), ("left", 0), ("bottom", bottom), ("right", 0)))
        return (f'<w:tc><w:tcPr>{merge}<w:tcBorders>{edges}</w:tcBorders></w:tcPr>'
                f'<w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>')

    restart, cont = '<w:vMerge w:val="restart"/>', "<w:vMerge/>"
    rows = [
        ('<w:trPr><w:tblHeader/></w:trPr>', [cell(12, 6), cell(12, 6)]),
        ("", [cell(6, 0, restart, "A"), cell(6, 0)]),
        ("", [cell(6, 0, cont, ""), cell(0, 0)]),  # the continuation carries the top of its block, 6
        ("", [cell(0, 12, restart, "B"), cell(0, 0)]),
        ("", [cell(0, 12, cont, ""), cell(0, 12)]),
    ]
    body = "".join(f"<w:tr>{pr}{''.join(cells)}</w:tr>" for pr, cells in rows)
    props = f'<w:tblStyle w:val="{style}"/>' if style else ""
    return f'<w:tbl><w:tblPr>{props}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>{body}</w:tbl>'


def test_no_line_is_seen_inside_a_vertically_merged_cell(doc_with, apply_rule, tmp_path):
    doc = doc_with("", merged_table())
    path = tmp_path / "merged.docx"
    doc.save(str(path))
    assert apply_rule(path, check_tables).findings == []


def test_direct_borders_are_checked_even_when_the_table_style_is_conditional(doc_with, apply_rule, tmp_path):
    path = tmp_path / "direct.docx"
    doc_with(FANCY, merged_table("Fancy")).save(str(path))
    report = apply_rule(path, check_tables)
    assert report.findings == [] and report.undetermined == {}  # every edge is written on the cells: nothing is open

    bad = tmp_path / "bad.docx"
    doc = doc_with(FANCY, merged_table("Fancy"))
    for top in doc.element.body.find(qn("w:tbl")).find(qn("w:tr")).iter(qn("w:top")):
        top.set(qn("w:sz"), "6")  # the top rule 1.5 pt -> 0.75 pt
    doc.save(str(bad))
    assert apply_rule(bad, check_tables).codes() == ["table.top_rule"]


def test_conditional_table_style_is_undetermined_not_an_error(doc_with, apply_rule, tmp_path):
    doc = doc_with(FANCY, table("Fancy"))
    path = tmp_path / "fancy.docx"
    doc.save(str(path))
    report = apply_rule(path, check_tables)
    assert report.codes() == [] and "表格条件样式（边框）" in report.undetermined  # only the header repeat warning is left
    assert report.codes("warning") == ["table.header_repeat"]
