import shutil

from docx import Document

from thesis_format.cli import main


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
