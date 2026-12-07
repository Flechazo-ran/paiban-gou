import pytest

from check_helpers import set_rpr
from thesis_format.cli import main


def test_check_writes_a_report_and_exits_with_the_error_state(edited, tmp_path, capsys):
    bad = edited(lambda d: set_rpr(d, 23, '<w:sz w:val="21"/>'))
    report = tmp_path / "r.md"
    assert main(["check", str(bad), "--school", "bigc", "-o", str(report)]) == 1
    assert "错误 1 条" in capsys.readouterr().out
    text = report.read_text(encoding="utf-8")
    assert "正文字号是五号（10.5 磅），应为小四（12 磅）" in text and "## 需人工核对" in text


def test_check_prints_the_report_without_o_and_exits_0_without_errors(docx_path, capsys):
    assert main(["check", str(docx_path), "--school", "bigc"]) == 0
    out = capsys.readouterr().out
    assert out.startswith("# 格式检查报告") and "## 错误（0）" in out


def test_check_refuses_to_overwrite_the_checked_file(docx_path, tmp_path, capsys):
    import shutil

    copy = tmp_path / "c.docx"
    shutil.copy(docx_path, copy)
    assert main(["check", str(copy), "--school", "bigc", "-o", str(copy)]) == 1
    assert "覆盖原文件" in capsys.readouterr().err


def test_check_reports_a_file_that_is_no_docx(tmp_path, capsys):
    fake = tmp_path / "x.docx"
    fake.write_text("not a docx", encoding="utf-8")
    assert main(["check", str(fake), "--school", "bigc"]) == 1
    assert "错误：" in capsys.readouterr().err


def test_check_needs_a_school(docx_path):
    with pytest.raises(SystemExit) as exit_:
        main(["check", str(docx_path)])
    assert exit_.value.code == 2
