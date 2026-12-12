"""Tables as wide as the text (profile ``table.width: text``): build.docx_blocks.fit_to_text_width."""
from pathlib import Path

import pytest
from docx.oxml import parse_xml

from paiban_gou.build.docx_blocks import fit_to_text_width
from paiban_gou.profile import ProfileError, load_profile

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
NS = f'xmlns:w="{W[1:-1]}"'
ROOT = Path(__file__).resolve().parents[1]


def table(widths, rows=2, extra="", span_row=False):
    grid = "".join(f'<w:gridCol w:w="{w}"/>' for w in widths)
    cell = lambda w, span=1: (f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/>' + (f'<w:gridSpan w:val="{span}"/>' if span > 1 else "")
                              + "</w:tcPr><w:p/></w:tc>")  # noqa: E731
    body = "".join("<w:tr>" + "".join(cell(w) for w in widths) + "</w:tr>" for _ in range(rows))
    if span_row:  # the first row: one cell over the first two columns, then the rest
        body = ("<w:tr>" + cell(widths[0] + widths[1], 2) + "".join(cell(w) for w in widths[2:]) + "</w:tr>") + body
    return parse_xml(f'<w:tbl {NS}><w:tblPr><w:tblW w:w="{sum(widths)}" w:type="dxa"/><w:jc w:val="center"/>'
                     f'<w:tblLayout w:type="autofit"/>{extra}</w:tblPr><w:tblGrid>{grid}</w:tblGrid>{body}</w:tbl>')


def widths(tbl):
    return [int(c.get(W + "w")) for c in tbl.find(W + "tblGrid")]


@pytest.fixture(scope="module", params=["wust/master", "bigc/master"])
def profile(request):
    return load_profile(ROOT / "schools" / request.param / "profile.yaml")


def test_both_schools_ask_for_tables_as_wide_as_the_text(profile):
    assert profile.table.width == "text" and profile.page.text_width.twips() == 8504  # 150 mm; BIGC after the gutter of 10 mm


def test_a_narrow_table_is_made_as_wide_as_the_text_and_its_columns_keep_their_proportions(profile):
    tbl = table([1000, 2000, 3810], rows=3)  # 6810 twips, as the sample draft's tables
    assert fit_to_text_width(tbl, profile) == (6810, 8504)
    assert sum(widths(tbl)) == 8504 and abs(widths(tbl)[1] / widths(tbl)[0] - 2) < 0.01
    props = tbl.find(W + "tblPr")
    assert props.find(W + "tblW").attrib == {W + "w": "8504", W + "type": "dxa"}
    assert props.find(W + "tblLayout").get(W + "type") == "fixed" and props.find(W + "tblInd").get(W + "w") == "0"
    assert props.find(W + "jc").get(W + "val") == "center"
    for row in tbl.findall(W + "tr"):  # every cell is as wide as its column
        assert [int(c.find(f"{W}tcPr/{W}tcW").get(W + "w")) for c in row.findall(W + "tc")] == widths(tbl)


def test_a_wide_table_is_made_narrower_in_proportion(profile):
    tbl = table([5000, 5000, 5000])
    assert fit_to_text_width(tbl, profile) == (15000, 8504)
    assert sum(widths(tbl)) == 8504 and max(widths(tbl)) - min(widths(tbl)) <= 1


def test_a_cell_over_two_columns_is_as_wide_as_both(profile):
    tbl = table([1000, 2000, 3000, 1000], rows=1, span_row=True)
    fit_to_text_width(tbl, profile)
    first = tbl.findall(W + "tr")[0].findall(W + "tc")
    assert int(first[0].find(f"{W}tcPr/{W}tcW").get(W + "w")) == sum(widths(tbl)[:2])


def test_a_floating_table_and_a_table_without_a_grid_are_left_alone(profile):
    floating = table([1000, 2000], extra='<w:tblpPr w:vertAnchor="text" w:tblpY="1"/>')
    before = parse_xml(__import__("lxml.etree", fromlist=["x"]).tostring(floating))
    assert fit_to_text_width(floating, profile) is None
    assert widths(floating) == widths(before)
    empty = parse_xml(f"<w:tbl {NS}><w:tblPr/><w:tblGrid/></w:tbl>")
    assert fit_to_text_width(empty, profile) is None


def test_the_width_option_takes_keep_or_text_only(tmp_path):
    import shutil

    shutil.copy(ROOT / "schools" / "wust" / "master" / "declaration.example.yaml", tmp_path / "declaration.example.yaml")
    text = (ROOT / "schools" / "wust" / "master" / "profile.yaml").read_text(encoding="utf-8")
    assert "  width: text\n" in text
    bad = tmp_path / "profile.yaml"
    bad.write_text(text.replace("  width: text\n", "  width: wide\n"), encoding="utf-8")
    with pytest.raises(ProfileError):
        load_profile(bad)
    bad.write_text(text.replace("  width: text\n", ""), encoding="utf-8")
    assert load_profile(bad).table.width == "keep"  # the default: a table of the draft keeps its own width
