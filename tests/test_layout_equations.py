import math

import pytest
from docx.oxml.ns import qn

from paiban_gou.layout.xmlutil import text_of
from paiban_gou.layout.equations import add_equation, estimate_width_mm, is_wide, number_width_mm, units
from paiban_gou.layout.package import new_document
from paiban_gou.profile import load_profile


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


def test_a_numbered_formula_goes_into_the_table_as_a_display_formula_even_when_it_is_short(profile):
    doc = new_document()
    warnings = []
    add_equation(doc, profile, "E=mc^2", "（1-1）", location="t.md:5", warnings=warnings)
    assert doc.element.body.findall(qn("w:p")) == []  # not the paragraph "tab formula tab number": that is laid out inline
    (tbl,) = doc.element.body.findall(qn("w:tbl"))
    cells = tbl.find(qn("w:tr")).findall(qn("w:tc"))
    assert [c.xpath("string(w:p/w:pPr/w:pStyle/@w:val)") for c in cells] == ["ThesisEquationCell", "ThesisEquationCell", "ThesisEquationNumber"]
    assert [c.tag.split("}")[1] for c in cells[1].find(qn("w:p")) if c.tag != qn("w:pPr")] == ["oMathPara"]
    assert len(cells[1].xpath("w:p/m:oMathPara/m:oMath")) == 1
    assert text_of(cells[2]) == "（1-1）" and text_of(cells[0]) == ""
    assert warnings == []


def test_display_formulas_are_converted_in_display_style(profile, monkeypatch):
    from paiban_gou.layout import equations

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
    left, middle, right = grid(tbl)
    assert left == right and left + middle + right == 8504  # symmetric, as wide as the text block
    assert left == mm_to_twips_ceil(number_width_mm("（2-3）", profile) + 2)  # 14.1 mm number + 2 mm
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


def grid(tbl):
    return [int(g.get(qn("w:w"))) for g in tbl.find(qn("w:tblGrid"))]


def mm_to_twips_ceil(mm):
    return math.ceil(mm / 25.4 * 1440)


def long_formula(terms=12):
    return "+".join(f"a_{{{i}}}x_{{{i}}}" for i in range(terms))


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


def test_wide_equation_table_has_zero_cell_margins_and_a_number_column_that_fits(profile):
    doc = new_document()
    add_equation(doc, profile, long_formula(), "（10-12）", location="t.md:1", warnings=[])
    (tbl,) = doc.element.body.findall(qn("w:tbl"))
    margins = tbl.find(qn("w:tblPr")).find(qn("w:tblCellMar"))
    assert [(m.tag.split("}")[1], m.get(qn("w:w"))) for m in margins] == [("left", "0"), ("right", "0")]
    # "（10-12）" in 12 pt: two full-width brackets (24 pt), four digits (6 pt each), a hyphen (4 pt) = 52 pt = 18.3 mm
    assert number_width_mm("（10-12）", profile) == pytest.approx(52 * 25.4 / 72)
    left, middle, right = grid(tbl)
    assert right * 25.4 / 1440 >= 52 * 25.4 / 72 + 2  # the number column holds the number and 2 mm to spare
    # the table is exactly as wide as the text block, so its right edge is the right tab stop
    assert tbl.find(qn("w:tblPr")).find(qn("w:tblW")).get(qn("w:w")) == "8504"


def test_number_column_is_at_least_the_profile_minimum(profile):
    assert profile.equation.min_number_width.mm() == pytest.approx(15)
    doc = new_document()
    add_equation(doc, profile, long_formula(), "（1）", location="t.md:1", warnings=[])  # 10.6 mm + 2 < 15
    (tbl,) = doc.element.body.findall(qn("w:tbl"))
    assert grid(tbl) == [850, 8504 - 2 * 850, 850]  # 15 mm = 850.4 twips, rounded up


def test_all_tables_of_a_document_take_the_width_of_its_longest_number(profile):
    numbers = ["（2-1）", "（10-12）", None]
    doc = new_document()
    add_equation(doc, profile, long_formula(), "（2-1）", location="a", warnings=[], numbers=numbers)
    add_equation(doc, profile, long_formula(), "（10-12）", location="b", warnings=[], numbers=numbers)
    tables = doc.element.body.findall(qn("w:tbl"))
    grids = [grid(t) for t in tables]
    assert len(grids) == 2 and grids[0] == grids[1]
    assert grids[0][0] == mm_to_twips_ceil(number_width_mm("（10-12）", profile) + 2)
    alone = new_document()
    add_equation(alone, profile, long_formula(), "（2-1）", location="a", warnings=[])
    assert grid(alone.element.body.find(qn("w:tbl")))[0] < grids[0][0]


def test_a_formula_wider_than_the_formula_column_gets_a_truncation_warning(profile):
    doc = new_document()
    warnings = []
    add_equation(doc, profile, long_formula(30), "（3-4）", location="t.md:7", warnings=warnings)
    assert len(warnings) == 1
    w = warnings[0]
    assert w.kind == "equation" and w.location == "t.md:7"
    assert w.message.startswith("式（3-4）估计宽 ") and "mm，超过可用宽度 " in w.message
    assert "可能被截断，请用 aligned 拆成多行" in w.message
    middle = grid(doc.element.body.find(qn("w:tbl")))[1] * 25.4 / 1440
    assert f"{middle:.0f} mm，可能" in w.message


def test_the_truncation_check_uses_the_estimate_times_1_05(profile):
    # a number column for （2-3） leaves 117.8 mm; 51 symbols are estimated at 117.3 mm (fits) but 123.2 mm with the margin
    for symbols, expected in ((48, 0), (51, 1)):
        doc, warnings = new_document(), []
        add_equation(doc, profile, "x" * symbols, "（2-3）", location="x", warnings=warnings)
        middle = grid(doc.element.body.find(qn("w:tbl")))[1] * 25.4 / 1440
        assert (estimate_width_mm("x" * symbols, profile) * 1.05 > middle) == bool(expected)
        assert len(warnings) == expected


def test_a_formula_that_fits_the_column_gives_no_warning(profile):
    warnings = []
    add_equation(new_document(), profile, long_formula(9), "（2-3）", location="x", warnings=warnings)
    assert warnings == []


def test_a_wide_formula_without_a_number_still_warns(profile):
    warnings = []
    add_equation(new_document(), profile, long_formula(30), None, location="x", warnings=warnings)
    assert len(warnings) == 1 and warnings[0].message.startswith("这条公式估计宽 ")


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
