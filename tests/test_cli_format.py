import shutil

from paiban_gou.cli import main


def test_format_runs_analyze_build_and_check_on_markdown(tmp_path, root, make_figures, capsys):
    shutil.copy(root / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    assert main(["format", str(tmp_path / "thesis.md"), "--school", "bigc"]) == 0
    work = tmp_path / "thesis_排版过程"
    for path in (tmp_path / "thesis_排版.docx", work / "thesis_排版.structure.json", work / "thesis_排版.check.md"):
        assert path.is_file(), path
    # next to the draft only what is handed in (the figures and the draft were there already)
    assert sorted(p.name for p in tmp_path.iterdir()) == ["figures", "thesis.md", "thesis_排版.docx", "thesis_排版过程"]
    out = capsys.readouterr().out
    assert "错误 0 条" in out
    assert "## 错误（0）" in (work / "thesis_排版.check.md").read_text(encoding="utf-8")


def test_format_needs_a_school(tmp_path):
    import pytest

    with pytest.raises(SystemExit) as exit_:
        main(["format", str(tmp_path / "x.md")])
    assert exit_.value.code == 2
