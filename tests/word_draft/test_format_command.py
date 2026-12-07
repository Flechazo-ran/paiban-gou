import json

from thesis_format.cli import main


def test_format_stops_for_the_low_confidence_blocks_and_goes_on_after_they_are_confirmed(clean, tmp_path, capsys):
    source = clean()
    assert main(["format", str(source), "--school", "bigc"]) == 3
    out = capsys.readouterr().out
    assert "实验设置" in out and "还有 1 个块没有确认" in out
    assert not (tmp_path / "clean_排版.docx").exists()  # nothing was built

    structure = tmp_path / "clean_排版.structure.json"
    data = json.loads(structure.read_text(encoding="utf-8"))
    for block in data["blocks"]:  # what the user does: decide the role of each listed block
        if block["confidence"] < 0.8:
            block.update(role="heading_3", confirmed=True)
    structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")

    assert main(["format", str(source), "--school", "bigc"]) == 0
    out = capsys.readouterr().out
    assert "源文件没有变" in out and "错误 0 条" in out
    assert (tmp_path / "clean_排版.docx").is_file() and (tmp_path / "clean_排版.check.md").is_file()


def test_format_analyzes_again_when_the_source_changed(clean, tmp_path, capsys):
    source = clean()
    assert main(["format", str(source), "--school", "bigc"]) == 3
    capsys.readouterr()
    structure = tmp_path / "clean_排版.structure.json"
    data = json.loads(structure.read_text(encoding="utf-8"))
    data["sha256"] = "0" * 64  # as if the draft had been edited after the analysis
    structure.write_text(json.dumps(data), encoding="utf-8")
    assert main(["format", str(source), "--school", "bigc"]) == 3
    assert "源文件没有变" not in capsys.readouterr().out
