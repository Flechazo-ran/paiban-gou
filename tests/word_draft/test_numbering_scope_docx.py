"""A Word draft numbered the way the school's format says: through the whole thesis (``图{n}``) or not at all
(``equation: null``). The per-chapter way is in test_renumber.py."""
import pytest
from docx import Document
from docx.oxml.ns import qn
from docx_samples import omath, para, run, tab
from tiny_drafts import TABLE, plain
from test_renumber import body_texts, captions, chapter, make, picture

from paiban_gou.analyze.docx_reader import W, para_text
from paiban_gou.check.context import build_context
from paiban_gou.check.report import ERROR, MANUAL, Report
from paiban_gou.check.rules_numbering import check_numbering
from paiban_gou.profile import load_profile
from wording import says

M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"


def profile_with(**formats):
    base = load_profile("bigc")
    return base.model_copy(update={"numbering": base.numbering.model_copy(update=formats)})


CONTINUOUS = profile_with(figure="图{n}", table="表{n}", equation="（{n}）")


def build_with(profile, tmp_path, blocks):
    from paiban_gou.analyze.docx_analyzer import analyze_docx
    from paiban_gou.build.from_docx import build_from_docx

    source = make(tmp_path, blocks)
    structure = tmp_path / "structure.json"
    analyze_docx(source, structure)
    output = tmp_path / "out.docx"
    result = build_from_docx(structure, profile, output, None, True)

    class Built:
        pass

    built = Built()
    built.output, built.result = output, result
    return built


def formula(number: str) -> str:
    return para([tab() + omath() + tab() + run(number)], ppr="")


def numbers_of_formulas(built) -> list[str]:
    tables = [t for t in Document(str(built.output)).element.body.iterfind(W + "tbl") if t.find(f".//{M}oMath") is not None]
    return [para_text(t.findall(f"{W}tr/{W}tc")[-1]).strip() for t in tables]


def check(path, profile) -> Report:
    report = Report(source=path.name, school="bigc")
    check_numbering(build_context(path, profile, None, report))
    return report


def two_chapters(png) -> list[str]:
    """Two chapters, each with two figures, two tables and two formulas, typed per chapter, and an appendix table."""
    return [
        *chapter(1, plain("见图1-1、表1-1和式(1-1)，再见图1-2、表1-2和式(1-2)。"),
                 picture(png), plain("图1-1 一"), picture(png), plain("图1-2 二"),
                 plain("表1-1 甲") + TABLE, plain("表1-2 乙") + TABLE, formula("(1-1)"), formula("(1-2)")),
        *chapter(2, plain("见图2-1、表2-1和式(2-1)，再见图2-2、表2-2和式(2-2)，以及表A-1。"),
                 picture(png), plain("图2-1 三"), picture(png), plain("图2-2 四"),
                 plain("表2-1 丙") + TABLE, plain("表2-2 丁") + TABLE, formula("(2-1)"), formula("(2-2)")),
        plain("附录A 附加数据"), plain("表A-1 附录数据") + TABLE,
    ]


# ----- numbering through the whole thesis ------------------------------------------------------------

@pytest.fixture()
def continuous(tmp_path, png):
    return build_with(CONTINUOUS, tmp_path, two_chapters(png))


def test_captions_run_on_across_the_chapters_and_into_the_appendix(continuous):
    assert captions(continuous) == ["图1 一", "图2 二", "表1 甲", "表2 乙", "图3 三", "图4 四", "表3 丙", "表4 丁", "表5 附录数据"]
    assert numbers_of_formulas(continuous) == ["（1）", "（2）", "（3）", "（4）"]


def test_the_references_in_the_text_follow_the_continuous_numbers(continuous):
    texts = body_texts(continuous)
    assert "见图1、表1和式（1），再见图2、表2和式（2）。" in texts
    assert "见图3、表3和式（3），再见图4、表4和式（4），以及表5。" in texts
    report = continuous.result.renumber
    assert (report.tables, report.figures, report.equations, report.refs_left) == (5, 4, 4, 0)


def test_the_renumber_list_gives_the_old_and_the_new_numbers(continuous):
    lines = continuous.result.renumber.lines()
    assert any("图2-1 → 图3" in line for line in lines) and any("表A-1 → 表5" in line for line in lines)
    assert any("(2-2) → （4）" in line for line in lines)


def test_check_accepts_continuous_numbers_across_chapters(continuous):
    report = check(continuous.output, CONTINUOUS)
    assert [f for f in report.findings if f.code.startswith(("numbering.", "manual.equation"))] == []


def test_check_still_reports_a_skipped_number_and_a_duplicate_with_continuous_numbers(continuous, tmp_path):
    doc = Document(str(continuous.output))
    for t in doc.element.body.iter(qn("w:t")):
        if t.text and t.text.startswith("图3 "):
            t.text = t.text.replace("图3 ", "图7 ", 1)  # 图1, 图2, 图7, 图4: a gap before it and 图3 cited and missing
        if t.text and t.text.startswith("表4 "):
            t.text = t.text.replace("表4 ", "表3 ", 1)  # two 表3
    path = tmp_path / "broken.docx"
    doc.save(str(path))
    report = check(path, CONTINUOUS)
    codes = report.codes()
    assert "numbering.gap" in codes and "numbering.duplicate" in codes
    gap = next(f for f in report.of(ERROR) if f.code == "numbering.gap")
    assert says(gap.message, "图7", "前面缺 图3")


def test_check_reports_a_number_that_restarts_in_the_next_chapter(continuous, tmp_path):
    doc = Document(str(continuous.output))
    for t in doc.element.body.iter(qn("w:t")):
        if t.text and t.text.startswith("图3 "):
            t.text = t.text.replace("图3 ", "图1 ", 1)  # a per-chapter habit: 图1 again
    path = tmp_path / "restart.docx"
    doc.save(str(path))
    assert "numbering.duplicate" in check(path, CONTINUOUS).codes()


def test_a_draft_that_is_numbered_through_the_thesis_already_is_not_touched(tmp_path, png):
    blocks = [*chapter(1, plain("见图1。"), picture(png), plain("图1 一")), *chapter(2, plain("见图2。"), picture(png), plain("图2 二"))]
    built = build_with(CONTINUOUS, tmp_path, blocks)
    assert captions(built) == ["图1 一", "图2 二"] and built.result.renumber.events == []


def test_only_the_kind_whose_format_has_no_chapter_runs_on(tmp_path, png):
    built = build_with(profile_with(table="表{n}"), tmp_path, two_chapters(png))
    assert [c for c in captions(built) if c.startswith("表")] == ["表1 甲", "表2 乙", "表3 丙", "表4 丁", "表5 附录数据"]
    assert [c for c in captions(built) if c.startswith("图")] == ["图1-1 一", "图1-2 二", "图2-1 三", "图2-2 四"]
    assert numbers_of_formulas(built) == ["（1-1）", "（1-2）", "（2-1）", "（2-2）"]


# ----- formulas that the school does not number -------------------------------------------------------

NOT_NUMBERED = profile_with(equation=None)


def test_a_number_the_draft_has_stays_as_typed_and_is_pointed_out(tmp_path, png):
    blocks = [*chapter(1, plain("由式(1)和公式(2)可知。"), formula("(1)"), formula("(2)"))]
    built = build_with(NOT_NUMBERED, tmp_path, blocks)
    assert numbers_of_formulas(built) == ["(1)", "(2)"]  # in the three-column table, the text unchanged
    assert "由式(1)和公式(2)可知。" in body_texts(built)
    assert built.result.renumber.equations == 0
    report = check(built.output, NOT_NUMBERED)
    assert [f.code for f in report.of(ERROR)] == []
    manual = report.of(MANUAL)
    assert [f.code for f in manual] == ["manual.equation_number_unrequired"] * 2
    assert says(manual[0].message, "学校不要求公式编号", "写了编号(1)", "请核对") and says(manual[0].message, "第 ", " 块")


def test_formulas_without_numbers_are_not_a_finding_for_such_a_school(tmp_path, png):
    blocks = [*chapter(1, plain("由下式可知。"), formula(""), formula(""))]
    built = build_with(NOT_NUMBERED, tmp_path, blocks)
    report = check(built.output, NOT_NUMBERED)
    assert [f for f in report.findings if f.code.startswith(("numbering.equation", "manual.equation"))] == []


def test_a_single_formula_without_a_number_needs_no_hint_for_such_a_school(tmp_path):
    built = build_with(NOT_NUMBERED, tmp_path, [*chapter(1, plain("由下式可知。"), formula(""))])
    assert [f.code for f in check(built.output, NOT_NUMBERED).findings if "equation" in f.code] == []


def test_the_same_formulas_are_still_errors_for_a_school_that_numbers_them(tmp_path):
    built = build_with(NOT_NUMBERED, tmp_path, [*chapter(1, plain("由下式可知。"), formula(""), formula(""))])
    assert check(built.output, load_profile("bigc")).codes().count("numbering.equation_missing") == 2


def test_the_hint_for_a_single_unnumbered_formula_names_the_schools_own_format(tmp_path):
    built = build_with(CONTINUOUS, tmp_path, [*chapter(1, plain("由下式可知。"), formula(""))])
    finding = check(built.output, CONTINUOUS).of(MANUAL)[0]
    assert says(finding.message, "只有一个公式", "「(1)」", "重新排版", "学校的格式（（1））")
    assert "按章" not in finding.message
