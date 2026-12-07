import shutil
from pathlib import Path

import pytest

from thesis_format.analyze import docx_patterns as pat
from thesis_format.analyze.markdown_analyzer import analyze_markdown
from thesis_format.build.from_markdown import build_from_markdown
from thesis_format.check.runner import run_check
from thesis_format.profile import load_profile

SCHOOLS = sorted(p.parent for p in (Path(__file__).resolve().parents[1] / "schools").glob("*/profile.yaml"))


@pytest.mark.parametrize("school", SCHOOLS, ids=lambda p: p.name)
def test_the_sample_thesis_built_with_a_profile_checks_without_errors(school, tmp_path, root, make_figures,
                                                                       school_with_fake_declaration):
    """What a contributor of a new school has to make pass: build the sample with the profile, check with the profile.
    The declaration page is written with made-up text: the shipped file only has placeholders for the school's wording."""
    shutil.copy(root / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    profile = load_profile(school_with_fake_declaration(school, tmp_path / "school"))
    analyze_markdown(tmp_path / "thesis.md", tmp_path / "structure.json")
    result = build_from_markdown(tmp_path / "structure.json", profile, tmp_path / "out.docx")
    assert result.problems == []
    report = run_check(tmp_path / "out.docx", profile)
    assert report.errors == 0, report.markdown()


@pytest.mark.parametrize("school", SCHOOLS, ids=lambda p: p.name)
def test_the_profile_has_what_the_sample_and_the_check_depend_on(school):
    """The configuration the sample thesis and ``check`` rely on, with a message that names the field.

    The sample uses an abstract and keywords in two languages, a symbol list, figure and table lists, equations,
    footnotes, an appendix and the declaration page. ``check`` finds the chapters by the pattern "第N章": a school whose
    chapter format is different (an English "Chapter N") is not covered, because the page number, the header and the
    numbering checks would not find the first chapter; ``analyze`` and ``build`` do not have that limit.
    """
    profile = load_profile(school / "profile.yaml")
    for key in ("figure", "table", "equation"):
        fmt = getattr(profile.numbering, key)
        assert "{chapter}" in fmt and "{n}" in fmt, f"numbering.{key} = {fmt!r}: the sample numbers per chapter, use {{chapter}} and {{n}}"
    assert "{letter}" in profile.numbering.appendix, "numbering.appendix needs {letter}"
    assert pat.CHAPTER_RE.match(profile.numbering.chapter.format(n=1)), (
        f"numbering.chapter = {profile.numbering.chapter!r}: check recognizes chapters as 第N章 only (thesis_format/analyze/docx_patterns.py)")
    assert {"symbols", "figures", "tables"} <= set(profile.front_order), "front_order has to list symbols, figures and tables"
    assert profile.declaration is not None and profile.declaration.fragments[0].kind == "title", (
        "the declaration has to start with a title")


def test_there_is_at_least_the_first_school():
    assert "bigc" in [p.name for p in SCHOOLS]


def test_the_shipped_declaration_has_placeholders_instead_of_the_school_text(tmp_path, root, make_figures):
    """Without the user's own declaration file: build writes the red placeholders and warns, check reports them as errors."""
    from thesis_format.check.report import ERROR

    shutil.copy(root / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    profile = load_profile(root / "schools" / "bigc" / "profile.yaml")
    analyze_markdown(tmp_path / "thesis.md", tmp_path / "structure.json")
    result = build_from_markdown(tmp_path / "structure.json", profile, tmp_path / "out.docx")
    assert [w.kind for w in result.warnings if w.kind == "declaration"] == ["declaration"]
    assert "README" in next(w.message for w in result.warnings if w.kind == "declaration")
    report = run_check(tmp_path / "out.docx", profile)
    left = [f for f in report.of(ERROR) if f.code == "placeholder.left"]
    assert len(left) == 3 and all("声明页还留着占位文字" in f.message for f in left)
    assert not [f for f in report.of(ERROR) if f.code.startswith("declaration.")]  # the structure itself matches


def test_a_user_declaration_file_replaces_the_placeholders(tmp_path, root, make_figures, school_with_fake_declaration):
    shutil.copy(root / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    profile = load_profile(school_with_fake_declaration(root / "schools" / "bigc", tmp_path / "mine"))
    analyze_markdown(tmp_path / "thesis.md", tmp_path / "structure.json")
    result = build_from_markdown(tmp_path / "structure.json", profile, tmp_path / "out.docx")
    assert not [w for w in result.warnings if w.kind == "declaration"]
    assert run_check(tmp_path / "out.docx", profile).errors == 0
