import json
import shutil

from paiban_gou.cli import main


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
