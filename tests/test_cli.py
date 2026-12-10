"""The command line on a Markdown draft: --version and help, analyze, build and format; format and build do not
silently lose the user's work, and their exit codes tell the cases apart."""
import json
import re
import shutil
from pathlib import Path

import pytest
from docx import Document

import paiban_gou
from paiban_gou import cli
from paiban_gou.backup import backup_path
from paiban_gou.cli import main
from paiban_gou.errors import BuildError


# ----- the version and no command --------------------------------------------------------------------------

#: the version in pyproject.toml, which the package must report
VERSION = re.search(r'^version = "([^"]+)"', (Path(__file__).resolve().parents[1] / "pyproject.toml").read_text(
    encoding="utf-8"), re.M).group(1)


def test_version_string():
    assert paiban_gou.__version__ == VERSION


def test_cli_version_flag(capsys):
    with pytest.raises(SystemExit) as exc:
        main(["--version"])
    assert exc.value.code == 0
    assert VERSION in capsys.readouterr().out


def test_cli_without_args_returns_zero():
    assert main([]) == 0


# ----- analyze ---------------------------------------------------------------------------------------------

def test_analyze_writes_structure_json(root, tmp_path, capsys, make_figures):
    shutil.copy(root / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    code = main(["analyze", str(tmp_path / "thesis.md"), "-o", str(tmp_path / "structure.json")])
    assert code == 0
    data = json.loads((tmp_path / "structure.json").read_text(encoding="utf-8"))
    assert data["source"] == "thesis.md"
    assert data["options"] == {"lists": ["figures", "tables", "symbols"]}
    assert data["blocks"][0] == {
        "id": 1, "kind": "paragraph", "index": 3, "role": "abstract",
        "text": data["blocks"][0]["text"], "confidence": 1.0, "confirmed": False,
    }
    assert "已写入" in capsys.readouterr().out


def test_analyze_reports_markdown_errors_with_line(tmp_path, capsys):
    (tmp_path / "bad.md").write_text("# 引言\n", encoding="utf-8")
    code = main(["analyze", str(tmp_path / "bad.md"), "-o", str(tmp_path / "s.json")])
    assert code == 1
    assert "第 1 行" in capsys.readouterr().err


def test_analyze_rejects_other_input_types(tmp_path, capsys):
    (tmp_path / "a.txt").write_bytes(b"x")
    assert main(["analyze", str(tmp_path / "a.txt"), "-o", str(tmp_path / "s.json")]) == 2
    assert "只支持 .md 和 .docx" in capsys.readouterr().err


def test_analyze_reports_a_file_that_is_not_a_docx_without_a_traceback(tmp_path, capsys):
    (tmp_path / "a.docx").write_bytes(b"x")
    assert main(["analyze", str(tmp_path / "a.docx"), "-o", str(tmp_path / "s.json")]) == 1
    err = capsys.readouterr().err
    assert "不是有效的 .docx 文件" in err and "Traceback" not in err


def test_no_command_prints_help(capsys):
    assert main([]) == 0
    assert "analyze" in capsys.readouterr().out


def test_version_flag_still_works(capsys):
    import pytest

    with pytest.raises(SystemExit) as info:
        main(["--version"])
    assert info.value.code == 0
    from paiban_gou import __version__

    assert f"paiban-gou {__version__}" in capsys.readouterr().out


def test_citation_in_a_heading_is_an_error_with_the_line_and_writes_nothing(md_file, tmp_path, capsys):
    path = md_file("# 引言\n\n## 方法[1]\n")
    assert main(["analyze", str(path), "-o", str(tmp_path / "s.json")]) == 1
    assert "第 10 行：各级标题里不能有引用标注" in capsys.readouterr().err
    assert not (tmp_path / "s.json").exists()


def test_analyze_refuses_to_overwrite_its_input(md_file, capsys):
    path = md_file("# 引言\n\n正文。\n")
    before = path.read_bytes()
    assert main(["analyze", str(path), "-o", str(path)]) == 1
    assert "覆盖原文件" in capsys.readouterr().err
    assert path.read_bytes() == before


def test_cli_reports_a_non_utf8_file_without_a_traceback(tmp_path, capsys):
    path = tmp_path / "t.md"
    path.write_bytes("---\nabstract: 摘要\n---\n\n# 引言\n".encode("gbk"))
    assert main(["analyze", str(path), "-o", str(tmp_path / "s.json")]) == 1
    err = capsys.readouterr().err
    assert "文件不是 UTF-8 编码，请另存为 UTF-8" in err and "Traceback" not in err
    assert not (tmp_path / "s.json").exists()


def test_cli_accepts_a_utf8_bom_file(md_file, tmp_path):
    path = md_file("# 引言\n\n正文。\n")
    path.write_bytes(b"\xef\xbb\xbf" + path.read_bytes())
    assert main(["analyze", str(path), "-o", str(tmp_path / "s.json")]) == 0


# ----- build -----------------------------------------------------------------------------------------------

def test_analyze_then_build(root, tmp_path, capsys, make_figures):
    shutil.copy(root / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    assert main(["analyze", str(tmp_path / "thesis.md"), "-o", str(tmp_path / "structure.json")]) == 0
    code = main(["build", str(tmp_path / "structure.json"), "--school", "bigc", "-o", str(tmp_path / "论文_排版.docx")])
    out = capsys.readouterr()
    assert code == 0, out.err
    assert "已生成" in out.out and "14 节" in out.out and "自检通过" in out.out
    assert len(Document(str(tmp_path / "论文_排版.docx")).sections) == 14


def test_build_lists_option(root, tmp_path, capsys, make_figures):
    shutil.copy(root / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    main(["analyze", str(tmp_path / "thesis.md"), "-o", str(tmp_path / "s.json")])
    assert main(["build", str(tmp_path / "s.json"), "--school", "bigc", "-o", str(tmp_path / "o.docx"), "--lists", ""]) == 0
    assert len(Document(str(tmp_path / "o.docx")).sections) == 11  # no figure/table/symbol list


def test_build_errors_are_reported(tmp_path, capsys):
    (tmp_path / "s.json").write_text("{}", encoding="utf-8")
    assert main(["build", str(tmp_path / "s.json"), "--school", "bigc", "-o", str(tmp_path / "o.docx")]) == 1
    assert "错误：" in capsys.readouterr().err
    assert main(["build", str(tmp_path / "s.json"), "--school", "nope", "-o", str(tmp_path / "o.docx")]) == 1


def test_build_refuses_to_overwrite_the_structure_file(md_file, tmp_path, capsys):
    path = md_file("# 引言\n\n正文。\n")
    assert main(["analyze", str(path), "-o", str(tmp_path / "s.json")]) == 0
    before = (tmp_path / "s.json").read_bytes()
    assert main(["build", str(tmp_path / "s.json"), "--school", "bigc", "-o", str(tmp_path / "s.json")]) == 1
    assert "覆盖原文件" in capsys.readouterr().err
    assert (tmp_path / "s.json").read_bytes() == before


def test_cli_unknown_school_message(tmp_path, capsys):
    (tmp_path / "s.json").write_text("{}", encoding="utf-8")
    assert main(["build", str(tmp_path / "s.json"), "--school", "bgic", "-o", str(tmp_path / "o.docx")]) == 1
    err = capsys.readouterr().err
    assert "bgic" in err and "bigc" in err


# ----- format ----------------------------------------------------------------------------------------------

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


# ----- backups and exit codes ------------------------------------------------------------------------------

def test_backup_path_adds_a_number_when_the_name_is_taken(tmp_path):
    target = tmp_path / "out.docx"
    assert backup_path(target) == tmp_path / "out.bak.docx"
    (tmp_path / "out.bak.docx").write_bytes(b"1")
    assert backup_path(target) == tmp_path / "out.bak.2.docx"
    (tmp_path / "out.bak.2.docx").write_bytes(b"2")
    assert backup_path(target) == tmp_path / "out.bak.3.docx"
    structure = tmp_path / "x.structure.json"
    assert backup_path(structure) == tmp_path / "x.structure.json.bak"
    (tmp_path / "x.structure.json.bak").write_text("{}")
    assert backup_path(structure) == tmp_path / "x.structure.json.bak.2"


@pytest.fixture()
def md(tmp_path, root, make_figures):
    shutil.copy(root / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    return tmp_path / "thesis.md"


def test_a_second_format_keeps_the_first_output(md, tmp_path, capsys):
    assert main(["format", str(md), "--school", "bigc"]) == 0
    first = (tmp_path / "thesis_排版.docx").read_bytes()
    assert not (tmp_path / "thesis_排版过程" / "thesis_排版.bak.docx").exists()
    capsys.readouterr()
    assert main(["format", str(md), "--school", "bigc"]) == 0
    out = capsys.readouterr().out
    backup = tmp_path / "thesis_排版过程" / "thesis_排版.bak.docx"
    assert backup.read_bytes() == first and str(backup) in out
    assert main(["format", str(md), "--school", "bigc"]) == 0
    assert (tmp_path / "thesis_排版过程" / "thesis_排版.bak.2.docx").is_file() and backup.read_bytes() == first


def test_the_build_command_backs_up_the_same_way(md, tmp_path, capsys):
    structure, output = tmp_path / "s.json", tmp_path / "t.docx"
    assert main(["analyze", str(md), "-o", str(structure)]) == 0
    assert main(["build", str(structure), "--school", "bigc", "-o", str(output)]) == 0
    first = output.read_bytes()
    capsys.readouterr()
    assert main(["build", str(structure), "--school", "bigc", "-o", str(output)]) == 0
    assert (tmp_path / "t过程" / "t.bak.docx").read_bytes() == first
    assert str(tmp_path / "t过程" / "t.bak.docx") in capsys.readouterr().out


def test_a_failed_build_leaves_the_old_output_alone_and_makes_no_backup(md, tmp_path, monkeypatch):
    assert main(["format", str(md), "--school", "bigc"]) == 0
    output = tmp_path / "thesis_排版.docx"
    before = output.read_bytes()

    def broken(*args, **kwargs):
        raise BuildError("boom")

    monkeypatch.setattr(cli, "build_from_markdown", broken)
    assert main(["format", str(md), "--school", "bigc"]) == 1
    assert output.read_bytes() == before and not list(tmp_path.glob("**/*.bak*.docx"))


class FakeReport:
    errors = 2

    def markdown(self):
        return "报告"

    def summary(self):
        return "错误 2 条"


def test_format_exit_codes_tell_the_cases_apart(md, tmp_path, monkeypatch):
    monkeypatch.setattr(cli, "run_check", lambda *a, **k: FakeReport())
    assert main(["format", str(md), "--school", "bigc"]) == 4  # built, but the check found errors
    assert main(["check", str(tmp_path / "thesis_排版.docx"), "--school", "bigc"]) == 1  # the check command: 1
    monkeypatch.undo()
    assert main(["format", str(md), "--school", "bigc"]) == 0
    monkeypatch.setattr(cli, "build_from_markdown", lambda *a, **k: (_ for _ in ()).throw(BuildError("x")))
    assert main(["format", str(md), "--school", "bigc"]) == 1  # the build failed
    monkeypatch.setattr(cli, "_analyze", lambda args: 1)
    (tmp_path / "thesis_排版过程" / "thesis_排版.structure.json").unlink()
    assert main(["format", str(md), "--school", "bigc"]) == 1  # analyze failed
