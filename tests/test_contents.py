"""How the user is told to update the contents: right click on the placeholder text first, F9 second, said once."""
from __future__ import annotations

import shutil

from paiban_gou.cli import main
from paiban_gou.contents import UPDATE_HOW, update_note
from wording import says

CONTENTS = "请右键更新域以生成目录"
LISTS = "请右键更新域以生成清单"


def test_the_note_puts_the_right_click_first_and_f9_second():
    text = update_note(CONTENTS, LISTS)
    assert says(text, f"选中目录里「{CONTENTS}」", "点右键", "选「更新域」", "更新两次", "全选（Ctrl+A）按 F9", "核对页码、层级、缩进和字体")
    assert text.index("右键") < text.index("F9")
    assert LISTS not in text  # no lists in the thesis: the lists are not mentioned


def test_the_note_says_every_list_is_a_field_of_its_own():
    text = update_note(CONTENTS, LISTS, lists=True)
    assert says(text, "图清单、表清单", "每一个都要", f"「{LISTS}」", "一次更新全部")
    assert text.index("右键") < text.index("F9")


def test_the_note_for_lists_only_leaves_the_contents_out():
    text = update_note(CONTENTS, LISTS, contents=False, lists=True)
    assert says(text, "图清单、表清单", LISTS, "右键", "按 F9", "核对页码") and CONTENTS not in text


def test_the_continued_table_step_says_the_same_way():
    assert says(UPDATE_HOW, "右键", "更新域", "每个清单", "全选按 F9")


def _build_output(root, tmp_path, capsys, make_figures, *extra):
    shutil.copy(root / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    assert main(["format", str(tmp_path / "thesis.md"), "--school", "bigc", *extra]) == 0
    out = capsys.readouterr().out
    report = (tmp_path / "thesis_排版过程" / "thesis_排版.check.md").read_text(encoding="utf-8")
    return out, report


def test_format_says_how_to_update_once_in_the_output_and_once_in_the_report(root, tmp_path, capsys, make_figures):
    out, report = _build_output(root, tmp_path, capsys, make_figures)
    assert out.count("F9") == 1 and out.count("点右键") == 1
    assert says(out, "自检通过", "选「更新域」", "更新两次")
    assert report.count("F9") == 1 and report.count("点右键") == 1
    assert "更新两次" in report


def test_the_output_names_the_lists_only_when_the_thesis_has_them(root, tmp_path, capsys, make_figures):
    out, report = _build_output(root, tmp_path, capsys, make_figures, "--lists", "figures,tables")
    assert says(out, "图清单、表清单", LISTS) and out.count("F9") == 1
    assert says(report, "图清单、表清单", LISTS) and report.count("F9") == 1
