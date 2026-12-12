"""How figures, tables and formulas are counted is the school's choice, written in the format: ``图{chapter}-{n}`` counts
per chapter, ``图{n}`` through the whole thesis; ``equation: null`` means formulas are not numbered (Markdown path and
the profile; the Word path is in tests/word_draft/test_numbering_scope_docx.py)."""
import shutil
from pathlib import Path

import pytest

from paiban_gou.analyze.markdown_analyzer import MdBlock, analyze_markdown
from paiban_gou.build.from_markdown import build_from_markdown
from paiban_gou.build.numbering import number_blocks
from paiban_gou.check.context import build_context
from paiban_gou.check.report import MANUAL, Report
from paiban_gou.check.rules_numbering import check_numbering
from paiban_gou.profile import Numbering, ProfileError, load_profile, schools_dir

CONTINUOUS = {"figure": "图{n}", "table": "表{n}", "equation": "（{n}）"}


def with_numbering(**formats):
    base = load_profile("bigc")
    return base.model_copy(update={"numbering": base.numbering.model_copy(update=formats)})


def blk(index, role, text="", **kw):
    return MdBlock(index, "paragraph", role, text, **kw)


THESIS = [
    blk(1, "heading_1", "引言"), blk(2, "figure", "图", ident="a"), blk(3, "figure", "图", ident="b"),
    blk(4, "table_caption", "表", ident="t1"), blk(5, "table_caption", "表", ident="t2"),
    blk(6, "equation", ident="e1"), blk(7, "equation", ident="e2"),
    blk(10, "heading_1", "方法"), blk(11, "figure", "图", ident="c"), blk(12, "figure", "图", ident="d"),
    blk(13, "table_caption", "表", ident="t3"), blk(14, "table_caption", "表", ident="t4"),
    blk(15, "equation", ident="e3"), blk(16, "equation", ident="e4"),
    blk(20, "appendix_heading", "附录A 数据"), blk(21, "figure", "图", ident="e"), blk(22, "table_caption", "表", ident="t5"),
]


# ----- the profile ----------------------------------------------------------------------------------

def test_a_format_without_chapter_counts_through_the_thesis():
    assert Numbering.per_chapter("图{chapter}-{n}") and not Numbering.per_chapter("图{n}")
    assert not Numbering.per_chapter(None)


def _variant(tmp_path: Path, old: str, new: str) -> Path:
    src = schools_dir() / "bigc" / "master"
    for name in ("profile.yaml", "declaration.example.yaml"):
        text = (src / name).read_text(encoding="utf-8")
        if name == "profile.yaml":
            assert old in text
            text = text.replace(old, new, 1)
        (tmp_path / name).write_text(text, encoding="utf-8")
    return tmp_path / "profile.yaml"


def test_equation_null_means_the_school_does_not_number_formulas(tmp_path):
    profile = load_profile(_variant(tmp_path, 'equation: "（{chapter}-{n}）"', "equation: null"))
    assert profile.numbering.equation is None


def test_a_continuous_format_loads(tmp_path):
    path = _variant(tmp_path, 'figure: "图{chapter}-{n}"', 'figure: "图{n}"')
    assert load_profile(path).numbering.figure == "图{n}"


@pytest.mark.parametrize("old, new", [('figure: "图{chapter}-{n}"', 'figure: "图{chapter}"'),
                                      ('table: "表{chapter}-{n}"', 'table: "表"'),
                                      ('equation: "（{chapter}-{n}）"', 'equation: "（{chapter}）"')])
def test_a_format_without_the_serial_number_is_refused(tmp_path, old, new):
    with pytest.raises(ProfileError, match=r"numbering\.(figure|table|equation) 里要有占位符 \{n\}"):
        load_profile(_variant(tmp_path, old, new))


def test_the_message_for_an_equation_without_n_names_the_way_to_say_no_numbers(tmp_path):
    with pytest.raises(ProfileError, match="equation: null"):
        load_profile(_variant(tmp_path, 'equation: "（{chapter}-{n}）"', 'equation: "（{chapter}）"'))


# ----- the Markdown path ----------------------------------------------------------------------------

def test_continuous_numbers_run_through_the_chapters_and_go_on_in_the_appendix():
    num = number_blocks(THESIS, with_numbering(**CONTINUOUS))
    assert [num.labels[i] for i in (2, 3, 11, 12, 21)] == ["图1", "图2", "图3", "图4", "图5"]
    assert [num.labels[i] for i in (4, 5, 13, 14, 22)] == ["表1", "表2", "表3", "表4", "表5"]
    assert [num.labels[i] for i in (6, 7, 15, 16)] == ["（1）", "（2）", "（3）", "（4）"]
    assert num.refs["fig:c"] == "图3" and num.refs["tbl:t4"] == "表4" and num.refs["eq:e3"] == "式（3）"
    assert num.labels[20] == "附录A"  # headings are not affected


def test_per_chapter_numbers_still_restart_in_every_chapter_and_appendix():
    num = number_blocks(THESIS, load_profile("bigc"))
    assert [num.labels[i] for i in (2, 3, 11, 12, 21)] == ["图1-1", "图1-2", "图2-1", "图2-2", "图A-1"]
    assert [num.labels[i] for i in (6, 7, 15, 16)] == ["（1-1）", "（1-2）", "（2-1）", "（2-2）"]


def test_the_scope_is_chosen_for_each_kind_by_its_own_format():
    num = number_blocks(THESIS, with_numbering(table="表{n}"))
    assert [num.labels[i] for i in (4, 5, 13, 14, 22)] == ["表1", "表2", "表3", "表4", "表5"]
    assert [num.labels[i] for i in (2, 11, 21)] == ["图1-1", "图2-1", "图A-1"]
    assert [num.labels[i] for i in (6, 15)] == ["（1-1）", "（2-1）"]


def test_an_appendix_that_the_format_scopes_with_chapter_keeps_counting_per_appendix():
    """Only the figure format has {chapter}: the appendix figure is 图A-1, and the tables go on after the body."""
    num = number_blocks(THESIS, with_numbering(table="表{n}", equation="（{n}）"))
    assert num.labels[21] == "图A-1" and num.labels[22] == "表5"


def test_no_equation_numbers_when_the_school_has_none():
    num = number_blocks(THESIS, with_numbering(equation=None))
    assert not num.equations_numbered
    assert not [i for i in (6, 7, 15, 16) if i in num.labels]
    assert not [k for k in num.refs if k.startswith("eq:")]
    assert num.labels[2] == "图1-1"  # figures and tables are not touched


# ----- build and check, Markdown --------------------------------------------------------------------

@pytest.fixture(scope="module")
def sample_dir(tmp_path_factory, root, make_figures):
    work = tmp_path_factory.mktemp("scope_sample")
    shutil.copy(root / "examples/bigc-sample/thesis.md", work / "thesis.md")
    make_figures(work / "figures")
    analyze_markdown(work / "thesis.md", work / "structure.json")
    return work


def _check(path, profile):
    report = Report(source=path.name, school="bigc")
    check_numbering(build_context(path, profile, None, report))
    return report


def test_the_sample_built_with_continuous_numbers_checks_clean(sample_dir):
    """Figures 1-2, tables 1-3 (the third one in appendix A) and formulas 1-3 run across the chapters."""
    from docx import Document
    from paiban_gou.analyze.docx_reader import W, para_text

    profile = with_numbering(**CONTINUOUS)
    out = sample_dir / "continuous.docx"
    build_from_markdown(sample_dir / "structure.json", profile, out)
    texts = [para_text(p) for p in Document(str(out)).element.body.iter(W + "p")]
    shown = [t[:2] for t in texts if t[:2] in ("图1", "图2", "表1", "表2", "表3") and " " in t[:6]]
    assert shown == ["图1", "表1", "表2", "图2", "表3"]
    assert _check(out, profile).findings == []


def test_a_skipped_number_is_still_an_error_with_continuous_numbers(sample_dir):
    from docx import Document
    from docx.oxml.ns import qn

    profile = with_numbering(**CONTINUOUS)
    out = sample_dir / "continuous.docx"
    build_from_markdown(sample_dir / "structure.json", profile, out)
    doc = Document(str(out))
    for t in doc.element.body.iter(qn("w:t")):
        if t.text and t.text.startswith("图2 "):
            t.text = t.text.replace("图2 ", "图3 ", 1)
    broken = sample_dir / "skipped.docx"
    doc.save(str(broken))
    report = _check(broken, profile)
    assert "numbering.gap" in report.codes()
    assert any("缺 图2" in f.message for f in report.findings), [f.message for f in report.findings]


def test_the_per_chapter_wrong_chapter_error_does_not_exist_for_continuous_numbers(sample_dir):
    profile = with_numbering(**CONTINUOUS)
    out = sample_dir / "continuous.docx"
    build_from_markdown(sample_dir / "structure.json", profile, out)
    assert "numbering.wrong_chapter" not in _check(out, profile).codes()


NO_EQUATION_NUMBERS = """# 引言

由下式得到结果。

$$ a = b + c $$

再由下式。

$$ d = e + f $$

结论正文。
"""


def test_a_school_without_formula_numbers_builds_unnumbered_formulas_and_check_is_quiet(tmp_path, md_file):
    from docx import Document
    from paiban_gou.analyze.docx_reader import W, para_text

    profile = with_numbering(equation=None)
    path = md_file(NO_EQUATION_NUMBERS)
    analyze_markdown(path, tmp_path / "s.json")
    out = tmp_path / "o.docx"
    build_from_markdown(tmp_path / "s.json", profile, out)
    assert not [t for t in (para_text(p) for p in Document(str(out)).element.body.iter(W + "p")) if t.strip() in ("（1）", "（2）", "（1-1）")]
    report = _check(out, profile)
    assert [c for c in report.codes() if c.startswith(("numbering.equation", "manual.equation"))] == []
    assert report.codes(MANUAL) == []


def test_the_school_with_numbered_formulas_still_wants_them(tmp_path, md_file):
    """The same two formulas without numbers in a doc checked by a school that numbers them: nothing changed for it."""
    profile = with_numbering(equation=None)
    path = md_file(NO_EQUATION_NUMBERS)
    analyze_markdown(path, tmp_path / "s.json")
    out = tmp_path / "o.docx"
    build_from_markdown(tmp_path / "s.json", profile, out)
    report = _check(out, load_profile("bigc"))
    assert report.codes().count("numbering.equation_missing") == 2
