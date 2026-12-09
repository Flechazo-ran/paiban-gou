import json

from paiban_gou.cli import main


def test_analyze_a_draft_prints_notices_and_the_blocks_that_need_review(make_draft, tmp_path, capsys):
    draft = make_draft()
    assert main(["analyze", str(draft), "-o", str(tmp_path / "s.json")]) == 0
    out = capsys.readouterr().out
    assert "已写入" in out and "提示：初稿里有 1 条批注，批注会保留在副本里。" in out
    assert "有 1 个块程序没把握（置信度低于 0.8）" in out and "第 40 个块 heading_2（0.5）：实验设置" in out
    data = json.loads((tmp_path / "s.json").read_text(encoding="utf-8"))
    assert data["source"] == "draft.docx" and data["blocks"][0]["role"] == "discard"


def test_analyze_stops_on_tracked_changes_with_a_chinese_message_and_exit_code_one(make_draft, tmp_path, capsys):
    assert main(["analyze", str(make_draft("revisions")), "-o", str(tmp_path / "s.json")]) == 1
    err = capsys.readouterr().err
    assert "错误：初稿里有修订（插入 1 处，删除 1 处）" in err and "接受或拒绝" in err and "Traceback" not in err
    assert not (tmp_path / "s.json").exists()


def test_build_picks_the_word_path_from_the_structure_file_and_prints_warnings(make_draft, tmp_path, capsys):
    draft = make_draft()
    main(["analyze", str(draft), "-o", str(tmp_path / "s.json")])
    data = json.loads((tmp_path / "s.json").read_text(encoding="utf-8"))
    for block in data["blocks"]:
        if block["text"] == "实验设置":
            block["role"], block["confirmed"] = "heading_3", True
    (tmp_path / "s.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    capsys.readouterr()
    assert main(["build", str(tmp_path / "s.json"), "--school", "bigc", "-o", str(tmp_path / "out.docx"), "--lists", "figures,tables"]) == 0
    captured = capsys.readouterr()
    assert f"已生成 {tmp_path / 'out.docx'}：12 节" in captured.out and "自检通过" in captured.out
    assert "警告 [table] 第 32 个块: 表头按 2 行处理" in captured.err
    assert (tmp_path / "out.docx").is_file()


def test_a_draft_without_an_abstract_gets_placeholders_and_partial_skips_them(make_draft, tmp_path, capsys):
    draft = make_draft("no_abstract")
    main(["analyze", str(draft), "-o", str(tmp_path / "s.json")])
    data = json.loads((tmp_path / "s.json").read_text(encoding="utf-8"))
    for block in data["blocks"]:
        if block["text"] == "实验设置":
            block["role"], block["confirmed"] = "heading_3", True
    (tmp_path / "s.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    capsys.readouterr()
    args = ["build", str(tmp_path / "s.json"), "--school", "bigc", "-o", str(tmp_path / "out.docx")]
    assert main(args) == 0
    captured = capsys.readouterr()
    assert "补了占位：摘要、ABSTRACT，请补写后重新排版" in captured.out and "警告 [placeholder]" in captured.err
    assert main(args + ["--partial", "-o", str(tmp_path / "part.docx")]) == 0
    captured = capsys.readouterr()
    assert "警告 [part]" in captured.err and "补了占位" not in captured.out


def test_build_refuses_to_overwrite_the_draft_and_partial_is_for_word_only(make_draft, tmp_path, capsys, md_file):
    draft = make_draft()
    main(["analyze", str(draft), "-o", str(tmp_path / "s.json")])
    capsys.readouterr()
    before = draft.read_bytes()
    assert main(["build", str(tmp_path / "s.json"), "--school", "bigc", "-o", str(draft)]) == 1
    assert "覆盖原文件" in capsys.readouterr().err and draft.read_bytes() == before
    md = md_file("# 引言\n\n正文。\n")
    main(["analyze", str(md), "-o", str(tmp_path / "m.json")])
    capsys.readouterr()
    assert main(["build", str(tmp_path / "m.json"), "--school", "bigc", "-o", str(tmp_path / "m.docx"), "--partial"]) == 2
    assert "--partial 只用于 Word 初稿" in capsys.readouterr().err


def test_a_broken_package_is_a_chinese_error_with_exit_code_one_and_no_output(tmp_path, capsys, make_draft):
    import zipfile

    from docx import Document
    from docx_samples import edit_part

    no_types = tmp_path / "no_types.docx"
    with zipfile.ZipFile(no_types, "w") as z:
        z.writestr("word/document.xml", "<w:document/>")
    plain = tmp_path / "plain.docx"
    Document().save(str(plain))
    broken_xml = edit_part(plain, tmp_path / "broken.docx", "word/document.xml", lambda xml: xml[:200])
    not_zip = tmp_path / "not_zip.docx"
    not_zip.write_bytes(b"x")
    for path in (no_types, broken_xml, not_zip):
        assert main(["analyze", str(path), "-o", str(tmp_path / "s.json")]) == 1, path.name
        err = capsys.readouterr().err
        assert "不是有效的 .docx 文件" in err and "Traceback" not in err, path.name
        assert not (tmp_path / "s.json").exists()
    # a draft that was fine at analyze time and is broken at build time
    draft = make_draft()
    main(["analyze", str(draft), "-o", str(tmp_path / "s2.json")])
    capsys.readouterr()
    (tmp_path / "s2.json").write_text((tmp_path / "s2.json").read_text(encoding="utf-8").replace('"confirmed": false', '"confirmed": true'), encoding="utf-8")
    draft.write_bytes(b"x")  # changed after analyze: the hash check comes first
    assert main(["build", str(tmp_path / "s2.json"), "--school", "bigc", "-o", str(tmp_path / "o.docx")]) == 1
    assert "重新运行 analyze" in capsys.readouterr().err and not (tmp_path / "o.docx").exists()


def test_a_failed_check_prints_the_problems_and_says_nothing_was_written(make_draft, tmp_path, capsys, monkeypatch):
    from paiban_gou.build import from_docx

    draft = make_draft()
    main(["analyze", str(draft), "-o", str(tmp_path / "s.json")])
    data = json.loads((tmp_path / "s.json").read_text(encoding="utf-8"))
    for block in data["blocks"]:
        block["confirmed"] = True
    (tmp_path / "s.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    monkeypatch.setattr(from_docx, "verify_package", lambda path: ["注入的问题"])
    capsys.readouterr()
    assert main(["build", str(tmp_path / "s.json"), "--school", "bigc", "-o", str(tmp_path / "o.docx")]) == 1
    captured = capsys.readouterr()
    assert "自检未通过：注入的问题" in captured.err and "没有写出" in captured.err and "已生成" not in captured.out
    assert not (tmp_path / "o.docx").exists()
