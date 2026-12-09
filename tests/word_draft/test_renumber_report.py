"""The audit and the report of the renumbering."""
from docx_samples import edit_part
from test_renumber import PROFILE, TABLE, build, draft  # noqa: F401

from paiban_gou.build.docx_audit import audit


# ----- the audit -----------------------------------------------------------------------------------

def test_the_audit_still_says_the_text_is_the_same_after_renumbering(run_source, tmp_path, png):
    result = build(run_source, tmp_path, draft(png, "由表1和表2可知，图1显示了结果。", "表1至表3同。"))
    assert audit(result.structure, result.output, PROFILE) == []


def test_the_audit_reports_a_reference_that_was_broken_and_a_caption_that_was_broken(run_source, tmp_path, png):
    result = build(run_source, tmp_path, draft(png, "由表1和表2可知，图1显示了结果。"))
    bad_ref = edit_part(result.output, tmp_path / "ref.docx", "word/document.xml", lambda x: x.replace("由表5-1和表5-2", "由表5-1和表5-3"))
    problems = audit(result.structure, bad_ref, PROFILE)
    assert len(problems) == 1 and "由表5-1和表5-3" in problems[0] and "由表5-1和表5-2" in problems[0]
    bad_caption = edit_part(result.output, tmp_path / "cap.docx", "word/document.xml", lambda x: x.replace("表6-1 对比实验", "表6-2 对比实验"))
    assert any("表6-2" in p for p in audit(result.structure, bad_caption, PROFILE))
    untouched = edit_part(result.output, tmp_path / "old.docx", "word/document.xml", lambda x: x.replace("由表5-1和表5-2", "由表1和表2"))
    assert audit(result.structure, untouched, PROFILE)  # an old number that was not replaced is a difference


# ----- the report ------------------------------------------------------------------------------------

def test_the_report_lists_every_change_with_its_block_and_old_and_new_label(run_source, tmp_path, png):
    result = build(run_source, tmp_path, draft(png, "由表1可知。"))
    lines = result.result.renumber.lines()
    assert any(l.startswith("[renumber] 第 11 个块: 表1 → 表5-1（表题）") for l in lines)
    ref = next(l for l in lines if "（引用）" in l)
    assert ref.startswith("[renumber] 第 10 个块: 表1 → 表5-1（引用）") and "由【表1】可知。" in ref
    assert len([l for l in lines if "（表题）" in l]) == 4 and len([l for l in lines if "（图题）" in l]) == 2


def test_the_command_prints_the_summary_and_writes_the_list_next_to_the_output(run_source, tmp_path, png, capsys):
    from paiban_gou.cli import main

    result = build(run_source, tmp_path, draft(png, "由表1可知。"))
    out = tmp_path / "cli_out.docx"
    code = main(["build", str(result.structure), "--school", "bigc", "-o", str(out), "--partial"])
    printed = capsys.readouterr()
    assert code == 0
    listing = tmp_path / "cli_out过程" / "cli_out.renumber.txt"
    assert "重新编号：4 个表题、2 个图题、0 个公式；改了正文引用 1 处，未改 0 处" in printed.out
    assert str(listing) in printed.out
    assert "表1 → 表5-1" in listing.read_text(encoding="utf-8")
