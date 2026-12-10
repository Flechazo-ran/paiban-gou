from docx_samples import edit_part
from tiny_drafts import H1, broken, build_tiny, plain

from paiban_gou.build.docx_audit import audit, expected_in_output_order, main
from paiban_gou.profile import load_profile
from wording import says

PROFILE = load_profile("bigc")


def test_the_built_draft_passes_and_the_expected_text_is_in_output_order(built_draft):
    assert audit(built_draft.structure, built_draft.output, PROFILE) == []
    texts, tables = expected_in_output_order(built_draft.structure, PROFILE)
    assert texts[:3] == ["针对工业表面缺陷检测问题，本文提出一种注意力机制改进的检测网络，面积为 m2。", "实验表明，该方法的检测精度提升明显。",
                         "关键词：深度学习；缺陷检测；注意力机制"]
    assert len(texts) == 20 and tables == [["类别", "样本数", "", "训练", "测试", "划痕", "1200[5]", "300", "污点", "900", "225"]]


def swap(old_a, old_b):
    """Swap two paragraph texts in the output (what a build that moved a paragraph would do)."""
    def edit(xml):
        return xml.replace(old_a, "@@").replace(old_b, old_a).replace("@@", old_b)

    return edit


def test_a_changed_a_missing_and_a_swapped_paragraph_and_a_changed_cell_are_all_reported(built_draft, tmp_path):
    text = "实验在单张显卡上完成。"
    changed = edit_part(built_draft.output, tmp_path / "c.docx", "word/document.xml", lambda x: x.replace(text, text + "多"))
    assert any("实验在单张显卡上完成。多" in p for p in audit(built_draft.structure, changed, PROFILE))
    missing = edit_part(built_draft.output, tmp_path / "m.docx", "word/document.xml", lambda x: x.replace(text, ""))
    problems = audit(built_draft.structure, missing, PROFILE)
    assert len(problems) == 1 and "实验在单张显卡上完成。" in problems[0] and "副本第" in problems[0]
    swapped = edit_part(built_draft.output, tmp_path / "s.docx", "word/document.xml",
                        swap("网络由骨干、颈部和检测头三部分组成。", "实验在单张显卡上完成。"))
    assert audit(built_draft.structure, swapped, PROFILE)  # same paragraphs, other order: a Counter would miss this
    cell = edit_part(built_draft.output, tmp_path / "t.docx", "word/document.xml", lambda x: x.replace("1200", "1201"))
    assert any("第 1 张表格的单元格文字不一致" in p for p in audit(built_draft.structure, cell, PROFILE))


def test_a_missing_table_is_reported(built_draft, tmp_path):
    def drop_table(xml):
        a, b = xml.index("<w:tbl>"), xml.index("</w:tbl>") + len("</w:tbl>")
        return xml[:a] + xml[b:]

    gone = edit_part(built_draft.output, tmp_path / "g.docx", "word/document.xml", drop_table)
    assert "表格数不一致：初稿 1 张，副本 0 张" in audit(built_draft.structure, gone, PROFILE)


def test_the_command_exits_with_one_on_a_difference_and_zero_when_the_text_is_the_same(built_draft, tmp_path, capsys):
    args = [str(built_draft.structure), str(built_draft.output), "--lists", "figures,tables"]
    assert main(args) == 0
    out = capsys.readouterr().out
    assert "文字对账：20 段、1 张表格，一致" in out
    assert says(out, "覆盖：段落文字", "不覆盖", "图片", "公式", "脚注", "包检查")
    bad = edit_part(built_draft.output, tmp_path / "b.docx", "word/document.xml", lambda x: x.replace("实验在单张显卡上完成。", "别的"))
    assert main([str(built_draft.structure), str(bad)]) == 1
    assert "有 " in capsys.readouterr().out


def test_the_symbol_list_is_expected_only_when_it_is_built(run_draft):
    run = run_draft("symbols_with_note")
    assert audit(run.structure, run.output, PROFILE) == []
    texts, tables = expected_in_output_order(run.structure, PROFILE)
    assert "表中单位均为国际单位。" in texts and len(tables) == 3
    off = run_draft("symbols_with_note", lists=["figures"])
    assert audit(off.structure, off.output, PROFILE, ["figures"]) == []
    assert "表中单位均为国际单位。" not in expected_in_output_order(off.structure, PROFILE, ["figures"])[0]


def test_a_note_before_the_symbol_table_is_audited_in_its_place(run_draft):
    run = run_draft("symbols_note_first")
    assert audit(run.structure, run.output, PROFILE) == []
    assert "下表按英文字母排列。" in expected_in_output_order(run.structure, PROFILE)[0]


# ----- the audit compares headings -------------------------------------------------------------------------

def test_a_heading_text_that_was_changed_is_reported_by_the_audit(run_source, tmp_path):
    result = build_tiny(run_source, tmp_path, H1, broken("1.1 研究", "背景"), plain("正文。"))
    assert audit(result.structure, result.output, PROFILE) == []
    flat = edit_part(result.output, tmp_path / "flat.docx", "word/document.xml", lambda x: x.replace("<w:br/>", ""))
    problems = audit(result.structure, flat, PROFILE)
    assert len(problems) == 1 and "标题" in problems[0] and "研究背景" in problems[0]


def test_a_heading_that_is_missing_or_renamed_in_the_output_is_reported(built_draft, tmp_path):
    renamed = edit_part(built_draft.output, tmp_path / "r.docx", "word/document.xml", lambda x: x.replace("网络结构</w:t>", "网络构造</w:t>", 1))
    problems = audit(built_draft.structure, renamed, PROFILE, ["figures", "tables"])
    assert any("标题" in p and "网络结构" in p and "网络构造" in p for p in problems)


def test_the_audit_says_in_chinese_that_a_file_is_missing_and_does_not_print_a_traceback(built_draft, tmp_path, capsys):
    from paiban_gou.build.docx_audit import main

    assert main([str(tmp_path / "none.json"), str(built_draft.output)]) == 2
    assert main([str(built_draft.structure), str(tmp_path / "none.docx")]) == 2
    out = capsys.readouterr().out
    assert out.count("文件不存在") == 2 and "none.json" in out and "none.docx" in out and "Traceback" not in out
