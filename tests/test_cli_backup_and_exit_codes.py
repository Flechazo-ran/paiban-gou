"""format and build do not silently lose the user's work, and their exit codes tell the cases apart."""
import shutil
import pytest

from paiban_gou import cli
from paiban_gou.backup import backup_path
from paiban_gou.cli import main
from paiban_gou.errors import BuildError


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
