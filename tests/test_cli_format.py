import shutil

from thesis_format.cli import main


def test_format_runs_analyze_build_and_check_on_markdown(tmp_path, root, make_figures, capsys):
    shutil.copy(root / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    assert main(["format", str(tmp_path / "thesis.md"), "--school", "bigc"]) == 0
    for name in ("thesis_排版.docx", "thesis_排版.structure.json", "thesis_排版.check.md"):
        assert (tmp_path / name).is_file(), name
    out = capsys.readouterr().out
    assert "错误 0 条" in out
    assert "## 错误（0）" in (tmp_path / "thesis_排版.check.md").read_text(encoding="utf-8")


def test_format_needs_a_school(tmp_path):
    import pytest

    with pytest.raises(SystemExit) as exit_:
        main(["format", str(tmp_path / "x.md")])
    assert exit_.value.code == 2
