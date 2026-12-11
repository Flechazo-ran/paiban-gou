import subprocess
from pathlib import Path
from types import SimpleNamespace

import pytest

from check_helpers import append_run, replace_text
from paiban_gou.check import rules_misc
from paiban_gou.check.report import ERROR, MANUAL, WARNING
from paiban_gou.check.rules_format import check_format
from paiban_gou.check.rules_misc import (add_manual_items, check_declaration, check_environment, check_placeholders,
                                            installed_fonts)
from paiban_gou.placeholders import PLACEHOLDERS
from wording import says


def test_the_built_sample_has_no_placeholder_and_a_correct_declaration(docx_path, apply_rule):
    assert apply_rule(docx_path, check_placeholders, check_declaration).findings == []


def test_a_left_over_placeholder(edited, apply_rule):
    report = apply_rule(edited(lambda d: append_run(d, 83, PLACEHOLDERS["conclusion"])), check_placeholders)
    assert report.codes() == ["placeholder.left"]
    assert PLACEHOLDERS["conclusion"] in report.of(ERROR)[0].message


def test_declaration_text_must_match_the_school_text(edited, apply_rule):
    report = apply_rule(edited(lambda d: replace_text(d, "特此声明。", "特此申明。")), check_declaration)
    assert report.codes() == ["declaration.mismatch"]
    assert "声明页第 4 段" in report.of(ERROR)[0].message and "特此申明" in report.of(ERROR)[0].message


def test_what_follows_the_declaration_page_is_not_compared_with_it(edited, apply_rule):
    report = apply_rule(edited(lambda d: d.add_paragraph("声明页后面多出来的一段")), check_declaration)
    assert report.codes() == [] and report.codes(WARNING) == ["declaration.extra"]
    assert "后面还有 1 段内容" in report.of(WARNING)[0].message


def test_the_red_of_a_placeholder_is_reported_once_by_the_placeholder_check(edited, apply_rule):
    path = edited(lambda d: append_run(d, 83, PLACEHOLDERS["conclusion"], color="C00000"))
    assert apply_rule(path, check_format, check_placeholders).codes() == ["placeholder.left"]


def test_a_red_latex_formula_is_listed_for_a_person_other_red_text_is_an_error(edited, apply_rule):
    latex = apply_rule(edited(lambda d: append_run(d, 83, "$x^{2}$", color="FF0000")), check_format)
    assert latex.codes() == [] and latex.codes(MANUAL) == ["manual.latex_formula"]
    other = apply_rule(edited(lambda d: append_run(d, 83, "红字", color="FF0000")), check_format)
    assert other.codes() == ["format.color"]


def test_a_missing_declaration_page(edited, apply_rule):
    report = apply_rule(edited(lambda d: replace_text(d, "独创性声明", "别的标题")), check_declaration)
    assert report.codes() == [] and report.codes(MANUAL) == ["manual.declaration_missing"]  # no longer an error


def test_fonts_of_this_machine(docx_path, apply_rule):
    only_song = apply_rule(docx_path, lambda ctx: check_environment(ctx, lambda: "SimSun\nArial"))
    assert only_song.codes(WARNING) == ["env.font_missing"]
    assert "没有黑体" in only_song.of(WARNING)[0].message
    both = apply_rule(docx_path, lambda ctx: check_environment(ctx, lambda: "宋体\nSimHei"))
    assert both.findings == []
    unknown = apply_rule(docx_path, lambda ctx: check_environment(ctx, lambda: None))
    assert unknown.codes(WARNING) == ["env.unknown"]


@pytest.mark.parametrize("listing, missing", [
    ("SimSun\nSimHei", []),
    ("宋体\n黑体", []),
    ("Arial,SimSun\nSimHei,黑体", []),  # fc-list writes the names of one family on one line
    ("宋体-简\n华文黑体", ["宋体", "黑体"]),  # a name that only contains the font name is another font
    ("Songti SC\nSimSun Extended\nNSimSun", ["宋体", "黑体"]),
    ("SIMSUN\nsimhei", []),  # the case of a family name does not matter
])
def test_fonts_are_matched_by_the_whole_family_name(docx_path, apply_rule, listing, missing):
    report = apply_rule(docx_path, lambda ctx: check_environment(ctx, lambda: listing))
    assert [f.message.split("：")[0] for f in report.of(WARNING)] == [f"本机没有{name}" for name in missing]


def test_installed_fonts_uses_fc_list_off_a_mac():
    calls = []

    def fake(command, **kwargs):
        calls.append(command[0])
        return SimpleNamespace(returncode=0, stdout="Noto Serif CJK SC\n")

    assert installed_fonts(run=fake, platform="linux") == "Noto Serif CJK SC\n" and calls == ["fc-list"]

    def missing(command, **kwargs):
        raise FileNotFoundError(command[0])

    assert installed_fonts(run=missing, platform="linux") is None
    assert installed_fonts(run=lambda c, **k: (_ for _ in ()).throw(subprocess.TimeoutExpired(c, 1)), platform="linux") is None


def test_installed_fonts_on_a_mac_reads_the_font_folders_and_starts_no_process(monkeypatch):
    scanned = []
    monkeypatch.setattr(rules_misc, "scan_font_families", lambda folders: scanned.append(list(folders)) or {"SimSun", "宋体", "Arial"})

    def no_process(command, **kwargs):
        raise AssertionError("no process on a mac")

    listing = installed_fonts(run=no_process, platform="darwin")
    assert sorted(listing.split("\n")) == ["Arial", "SimSun", "宋体"]
    assert [str(f) for f in scanned[0]] == ["/System/Library/Fonts", "/Library/Fonts", str(Path.home() / "Library/Fonts")]


def test_a_mac_without_readable_font_folders_is_unknown(monkeypatch):
    monkeypatch.setattr(rules_misc, "scan_font_families", lambda folders: set())
    assert installed_fonts(run=None, platform="darwin") is None


def test_manual_items_of_the_sample(docx_path, apply_rule):
    report = apply_rule(docx_path, add_manual_items)
    assert sorted(report.codes(MANUAL)) == ["manual.blank_pages", "manual.declaration_page", "manual.header_wrap",
                                            "manual.italic", "manual.terms", "manual.toc"]
    toc = next(f for f in report.of(MANUAL) if f.code == "manual.toc")
    assert says(toc.message, "还没有更新", "右键", "更新域", "请右键更新域以生成目录", "按 F9", "更新两次", "核对页码、层级、缩进和字体")
    # how to update is said once in the report: the blank-page item does not repeat it
    blank = next(f.message for f in report.of(MANUAL) if f.code == "manual.blank_pages")
    assert "F9" not in blank and "点右键" not in blank
    assert sum("F9" in f.message for f in report.of(MANUAL)) == 1


def test_long_tables_and_mathtype_objects_are_listed(doc_with, apply_rule, tmp_path):
    rows = "".join("<w:tr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr>" for _ in range(13))
    formula = ('<w:p><w:r><w:object><o:OLEObject xmlns:o="urn:schemas-microsoft-com:office:office" '
               'ProgID="Equation.DSMT4"/></w:object></w:r></w:p>')
    doc = doc_with("", f"<w:tbl><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid>{rows}</w:tbl>{formula}")
    path = tmp_path / "long.docx"
    doc.save(str(path))
    report = apply_rule(path, add_manual_items)
    codes = report.codes(MANUAL)
    assert "manual.continued_table" in codes and "manual.mathtype" in codes
    assert "13 行" in next(f.message for f in report.of(MANUAL) if f.code == "manual.continued_table")
