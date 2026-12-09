import json

from paiban_gou.cli import main


def test_format_builds_the_low_confidence_blocks_as_guessed_and_lists_them(clean, tmp_path, capsys):
    source = clean()
    assert main(["format", str(source), "--school", "bigc"]) in (0, 4)
    out, err = capsys.readouterr()
    assert "程序没把握" in out and "实验设置" in out
    assert "[guess] 第 40 个块: 程序没把握，按「二级标题」排了" in err
    assert (tmp_path / "clean_排版.docx").is_file() and (tmp_path / "clean_排版过程" / "clean_排版.check.md").is_file()

    structure = tmp_path / "clean_排版过程" / "clean_排版.structure.json"
    data = json.loads(structure.read_text(encoding="utf-8"))
    for block in data["blocks"]:  # the user saw the guess was wrong and said what the block is
        if block["confidence"] < 0.8:
            block.update(role="heading_3", confirmed=True)
    structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")

    assert main(["format", str(source), "--school", "bigc"]) == 0
    out, err = capsys.readouterr()
    assert "源文件没有变" in out and "错误 0 条" in out and "[guess]" not in err


def test_format_analyzes_again_when_the_source_changed(clean, tmp_path, capsys):
    source = clean()
    assert main(["format", str(source), "--school", "bigc"]) in (0, 4)
    capsys.readouterr()
    structure = tmp_path / "clean_排版过程" / "clean_排版.structure.json"
    data = json.loads(structure.read_text(encoding="utf-8"))
    data["sha256"] = "0" * 64  # as if the draft had been edited after the analysis
    structure.write_text(json.dumps(data), encoding="utf-8")
    assert main(["format", str(source), "--school", "bigc"]) in (0, 4)
    assert "源文件没有变" not in capsys.readouterr().out


def confirm_and_break_the_hash(structure):
    data = json.loads(structure.read_text(encoding="utf-8"))
    for block in data["blocks"]:
        if block["confidence"] < 0.8:
            block.update(role="heading_3", confirmed=True)
    data["sha256"] = "0" * 64  # as if the draft had been edited after the analysis
    structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    return sum(1 for b in data["blocks"] if b.get("confirmed"))


def test_a_changed_source_backs_up_the_confirmed_structure_and_says_so(clean, tmp_path, capsys):
    source = clean()
    structure = tmp_path / "clean_排版过程" / "clean_排版.structure.json"
    assert main(["format", str(source), "--school", "bigc"]) in (0, 4)
    confirmed = confirm_and_break_the_hash(structure)
    old = structure.read_bytes()
    capsys.readouterr()
    assert main(["format", str(source), "--school", "bigc"]) in (0, 4)
    out = capsys.readouterr().out
    backup = tmp_path / "clean_排版过程" / "clean_排版.structure.json.bak"
    assert backup.read_bytes() == old
    assert f"源文件改过了，之前确认的 {confirmed} 个块需要重新确认，旧结果已备份到 {backup}" in out
    confirm_and_break_the_hash(structure)  # a second time: the first backup stays
    assert main(["format", str(source), "--school", "bigc"]) in (0, 4)
    assert backup.read_bytes() == old and (tmp_path / "clean_排版过程" / "clean_排版.structure.json.bak.2").is_file()


def test_no_backup_when_nothing_was_confirmed(clean, tmp_path, capsys):
    source = clean()
    structure = tmp_path / "clean_排版过程" / "clean_排版.structure.json"
    assert main(["format", str(source), "--school", "bigc"]) in (0, 4)
    data = json.loads(structure.read_text(encoding="utf-8"))
    data["sha256"] = "0" * 64
    structure.write_text(json.dumps(data), encoding="utf-8")
    assert main(["format", str(source), "--school", "bigc"]) in (0, 4)
    assert not list(tmp_path.glob("**/*.structure.json.bak*")) and "旧结果已备份" not in capsys.readouterr().out
