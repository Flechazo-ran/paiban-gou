import pytest
from docx.oxml.ns import qn

from thesis_format.layout.xmlutil import text_of
from thesis_format.layout.equations import add_equation, estimate_width_mm, is_wide, units
from thesis_format.layout.package import new_document
from thesis_format.profile import load_profile


@pytest.fixture(scope="module")
def profile():
    return load_profile("bigc")


def test_units_frac_uses_wider_side_and_rows_use_widest_row():
    assert units("a+b") == 3
    assert units(r"\frac{abcd}{ef}") == 4
    assert units(r"x^{2}") == pytest.approx(1.7)
    assert units(r"\sqrt{ab}") == 3
    assert units(r"a+b \\ a+b+c+d") == 7
    assert units(r"\begin{aligned} a &= b \\ c &= d+e \end{aligned}") == 5
    assert units(r"\text{abc} + \alpha") == 5


def test_short_formula_is_not_wide_and_long_one_is(profile):
    assert not is_wide("E=mc^2", profile)
    long = "+".join(f"a_{{{i}}}x_{{{i}}}" for i in range(12))
    assert estimate_width_mm(long, profile) > 75
    assert is_wide(long, profile)


def test_normal_layout_uses_center_and_right_tabs(profile):
    doc = new_document()
    warnings = []
    add_equation(doc, profile, "E=mc^2", "（1-1）", location="t.md:5", warnings=warnings)
    (p,) = doc.element.body.findall(qn("w:p"))
    assert p.xpath("string(w:pPr/w:pStyle/@w:val)") == "ThesisEquation"
    kinds = [c.tag.split("}")[1] for c in p if c.tag != qn("w:pPr")]
    assert kinds == ["r", "oMath", "r", "r"]  # tab, formula, tab, number
    assert p.findall(qn("w:r"))[0].find(qn("w:tab")) is not None
    assert text_of(p) == "（1-1）"
    assert warnings == []


def test_display_formulas_are_converted_in_display_style(profile, monkeypatch):
    from thesis_format.layout import equations

    seen = []
    real = equations.latex_to_omml
    monkeypatch.setattr(equations, "latex_to_omml", lambda latex, display=True: seen.append(display) or real(latex))
    add_equation(new_document(), profile, "x=1", None, location="t.md:1", warnings=[])
    assert seen == [True]


def test_formula_without_number_has_only_the_centre_tab(profile):
    doc = new_document()
    add_equation(doc, profile, "E=mc^2", None, location="t.md:5", warnings=[])
    (p,) = doc.element.body.findall(qn("w:p"))
    assert [c.tag.split("}")[1] for c in p if c.tag != qn("w:pPr")] == ["r", "oMath"]


def test_wide_formula_goes_into_a_borderless_three_column_table(profile):
    doc = new_document()
    long = "+".join(f"a_{{{i}}}x_{{{i}}}" for i in range(12))
    add_equation(doc, profile, long, "（2-3）", location="t.md:9", warnings=[])
    (tbl,) = doc.element.body.findall(qn("w:tbl"))
    assert [g.get(qn("w:w")) for g in tbl.find(qn("w:tblGrid"))] == ["1134", "6236", "1134"]
    cells = tbl.findall(".//" + qn("w:tc"))
    assert len(cells) == 3
    assert cells[1].find(".//" + qn("m:oMath")) is not None
    assert text_of(cells[2]) == "（2-3）"
    assert cells[2].xpath("string(.//w:pPr/w:jc/@w:val)") == ""  # alignment comes from the style
    assert cells[2].xpath("string(.//w:pStyle/@w:val)") == "ThesisEquationNumber"
    borders = tbl.find(qn("w:tblPr")).find(qn("w:tblBorders"))
    assert {b.get(qn("w:val")) for b in borders} == {"nil"}
    for tc in cells:
        assert {b.get(qn("w:val")) for b in tc.find(qn("w:tcPr")).find(qn("w:tcBorders"))} == {"nil"}


def test_two_wide_formulas_in_a_row_are_separated_by_a_paragraph(profile):
    doc = new_document()
    long = "+".join(f"a_{{{i}}}x_{{{i}}}" for i in range(12))
    add_equation(doc, profile, long, None, location="a", warnings=[])
    add_equation(doc, profile, long, None, location="b", warnings=[])
    tags = [c.tag.split("}")[1] for c in doc.element.body]
    assert tags == ["tbl", "p", "tbl", "sectPr"]


def test_unsupported_latex_is_kept_in_red_and_reported(profile, fake_unsupported_math):
    doc = new_document()
    warnings = []
    add_equation(doc, profile, r"\unsupportedcmd{x}", "（1-2）", location="t.md:12", warnings=warnings)
    (p,) = doc.element.body.findall(qn("w:p"))
    red = p.xpath('.//w:r[w:rPr/w:color/@w:val="FF0000"]')
    assert len(red) == 1 and text_of(red[0]) == r"$$\unsupportedcmd{x}$$"
    assert len(warnings) == 1
    assert warnings[0].kind == "math" and warnings[0].location == "t.md:12"
    assert "unsupportedcmd" in warnings[0].message


@pytest.mark.parametrize(
    "broken",
    [r"\sqrt[3{x}", r"\frac{1}{", "{", "\\", r"\sqrt[", "x^", r"\begin{aligned", "a \\\\"],
)
def test_width_estimate_tolerates_incomplete_input(broken, profile):
    assert units(broken) >= 0
    assert isinstance(is_wide(broken, profile), bool)


MULTILINE = """\\begin{aligned}
    a &= b + c \\\\
    d &= e + f
\\end{aligned}"""


def test_whitespace_of_any_kind_is_ignored_by_the_width_estimate():
    one_line = r"\begin{aligned} a &= b + c \\ d &= e + f \end{aligned}"
    assert units(MULTILINE) == units(one_line) == 5  # not inflated by newlines and indentation
    assert units("\\frac\n{a}\t{bb}") == units(r"\frac{a}{bb}") == 2
    assert units("x^\n{2}") == units("x^{2}")
    assert units("a\t+\r\nb") == units("a+b") == 3


def test_a_tall_multiline_formula_is_not_wrongly_called_wide(profile):
    assert not is_wide(MULTILINE, profile)


def test_wide_equation_table_has_zero_cell_margins_and_a_fitting_number_column(profile):
    doc = new_document()
    long = "+".join(f"a_{{{i}}}x_{{{i}}}" for i in range(12))
    add_equation(doc, profile, long, "（10-12）", location="t.md:1", warnings=[])
    (tbl,) = doc.element.body.findall(qn("w:tbl"))
    margins = tbl.find(qn("w:tblPr")).find(qn("w:tblCellMar"))
    assert [(m.tag.split("}")[1], m.get(qn("w:w"))) for m in margins] == [("left", "0"), ("right", "0")]
    # The widest number "（10-12）" in 12 pt: two full-width brackets (24 pt), four digits (6 pt each)
    # and a hyphen (4 pt) = 52 pt = 18.3 mm. The right column is 20 mm wide, so it fits on one line
    # only because the margins are 0 (with the default 108 twips each side only 16.2 mm are left).
    right_column_mm = profile.equation.table_widths[2].mm()
    assert right_column_mm == pytest.approx(20)
    assert 52 * 25.4 / 72 < right_column_mm
    assert 52 * 25.4 / 72 > right_column_mm - 2 * 108 / 1440 * 25.4
    # the table is exactly as wide as the text block, so its right edge is the right tab stop
    assert tbl.find(qn("w:tblPr")).find(qn("w:tblW")).get(qn("w:w")) == "8504"


def test_adjacent_wide_equations_are_separated_by_a_one_point_paragraph(profile):
    doc = new_document()
    long = "+".join(f"a_{{{i}}}x_{{{i}}}" for i in range(12))
    add_equation(doc, profile, long, None, location="a", warnings=[])
    add_equation(doc, profile, long, None, location="b", warnings=[])
    gap = doc.element.body.findall(qn("w:p"))[0]
    assert gap.xpath("string(w:pPr/w:pStyle/@w:val)") == "ThesisEquationGap"
    assert text_of(gap) == ""


def test_the_number_survives_a_failed_conversion(profile, fake_unsupported_math):
    doc = new_document()
    warnings = []
    add_equation(doc, profile, r"\unsupportedcmd", "（1-2）", location="t.md:3", warnings=warnings)
    (p,) = doc.element.body.findall(qn("w:p"))
    parts = [c for c in p if not c.tag.endswith("pPr")]
    assert [("tab" if c.find(qn("w:tab")) is not None else text_of(c)) for c in parts] == [
        "tab", r"$$\unsupportedcmd$$", "tab", "（1-2）",
    ]
