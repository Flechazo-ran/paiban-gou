import shutil
from pathlib import Path

import pytest

from paiban_gou.analyze import docx_patterns as pat
from paiban_gou.analyze.markdown_analyzer import analyze_markdown
from paiban_gou.build.from_markdown import build_from_markdown
from paiban_gou.check.runner import run_check
from paiban_gou.profile import load_profile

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
    assert "{letter}" in profile.numbering.appendix or "{n}" in profile.numbering.appendix, (
        "numbering.appendix needs {letter} (附录A) or {n} (附录1)")
    assert pat.CHAPTER_RE.match(profile.numbering.chapter.format(n=1)), (
        f"numbering.chapter = {profile.numbering.chapter!r}: check recognizes chapters as 第N章 only (paiban_gou/analyze/docx_patterns.py)")
    assert {"symbols", "figures", "tables"} <= set(profile.front_order), "front_order has to list symbols, figures and tables"
    assert profile.declaration is not None and profile.declaration.fragments[0].kind == "title", (
        "the declaration has to start with a title")


def test_there_is_at_least_the_first_school():
    assert "bigc" in [p.name for p in SCHOOLS]


def test_the_bigc_doctoral_profile_differs_from_the_master_one_only_in_its_name_and_header():
    """The school's master and doctoral templates share the style sheet and the section settings; only the header's left
    text says 硕士 or 博士 (and match.degree, how the user names it). ``schools/bigc-phd`` is a copy of ``schools/bigc``: a change to one has to go into both."""
    import yaml

    schools = Path(__file__).resolve().parents[1] / "schools"
    master, phd = (yaml.safe_load((schools / name / "profile.yaml").read_text(encoding="utf-8")) for name in ("bigc", "bigc-phd"))
    assert phd["school"] == "bigc-phd" and "博士" in phd["name"]
    assert (master["header"]["left_text"], phd["header"]["left_text"]) == ("北京印刷学院硕士学位论文", "北京印刷学院博士学位论文")
    assert (master["match"]["degree"], phd["match"]["degree"]) == ("硕士", "博士")
    for data in (master, phd):
        del data["school"], data["name"], data["header"]["left_text"], data["match"]["degree"]
    assert master == phd, "schools/bigc/profile.yaml and schools/bigc-phd/profile.yaml have drifted apart"
    declarations = [(schools / name / "declaration.example.yaml").read_text(encoding="utf-8") for name in ("bigc", "bigc-phd")]
    assert declarations[0] == declarations[1]


def test_the_shipped_declaration_has_placeholders_instead_of_the_school_text(tmp_path, root, make_figures):
    """Without the user's own declaration file: build writes the red placeholders and warns, check reports them as errors."""
    from paiban_gou.check.report import ERROR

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
