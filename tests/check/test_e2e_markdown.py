import re

import pytest

from check_helpers import append_run, replace_text, set_ppr, set_rpr
from docx.oxml.ns import qn
from docx.shared import Mm
from paiban_gou.check.report import ERROR, MANUAL, WARNING
from paiban_gou.check.runner import run_check


def test_the_built_sample_has_zero_errors(docx_path, built_sample):
    report = run_check(docx_path, built_sample[1])
    assert report.errors == 0, report.markdown()
    assert report.roles_from == "自动识别（analyze）"
    assert report.undetermined == {}


def vertical_line(doc):
    from check_helpers import block

    cell = block(doc, 53).find(qn("w:tr")).find(qn("w:tc"))
    left = cell.find(qn("w:tcPr")).find(qn("w:tcBorders")).find(qn("w:left"))
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), "4")


#: name -> (the change, every error and warning that must come out: (level, code, where, message), nothing else)
PROBLEMS = {
    "body size": (lambda d: set_rpr(d, 24, '<w:sz w:val="21"/>'),
                  [("error", "format.size", "第 24 块", "正文字号是五号（10.5 磅），应为小四（12 磅）")]),
    "line spacing": (lambda d: set_ppr(d, 24, '<w:spacing w:line="360" w:lineRule="auto"/>'),
                     [("error", "format.line", "第 24 块", "正文行距是1.5 倍行距，应为固定值 20 磅")]),
    "uncited reference": (lambda d: replace_text(d, "[12]", "[11]"),
                          [("error", "citation.uncited", "第 76 块", "参考文献 [12] 没有在正文里被引用")]),
    "number beyond the list": (lambda d: append_run(d, 84, "[13]", superscript=True),
                               [("error", "citation.out_of_range", "第 84 块", "引用编号 [13] 超出文献条数（共 12 条）")]),
    "citation in a heading": (lambda d: append_run(d, 23, "[1]", superscript=True),
                              [("error", "citation.in_heading", "第 23 块", "标题里不能有引用：[1]")]),
    "dangling figure reference": (lambda d: replace_text(d, "图3-1", "图3-2"),
                                  [("error", "numbering.missing_target", "第 59 块", "正文里引用了「图3-2」，文档里没有这个编号"),
                                   ("warning", "numbering.no_hint", "第 61 块", "图3-1 出现之前，正文里没有提到它（例如「如图3-1所示」）")]),
    "left-over placeholder": (lambda d: append_run(d, 84, "【此处缺少结论，请补写】"),
                              [("error", "placeholder.left", "第 84 块", "还留着占位文字 【此处缺少结论，请补写】，补写内容后重新排版")]),
    "declaration text": (lambda d: replace_text(d, "特此声明。", "特此申明。"),
                         [("error", "declaration.mismatch", "第 88 块", "声明页第 4 段和学校原文不一致：实际是「…特此申明。…」，原文是「…特此声明。…」")]),
    "left margin of one section": (lambda d: setattr(d.sections[3], "left_margin", Mm(20)),
                                   [("error", "page.margin", "第 4 节", "左边距是 20.0 mm，应为 25.0 mm")]),
    "vertical table line": (vertical_line,
                            [("error", "table.vertical", "第 53 块", "三线表不应有竖线（左右边线和列间竖线都不要）")]),
}


def signature(report) -> list[tuple[str, str, str, str]]:
    """Every error and warning as (level, code, where, message); ``where`` is cut after "第 N 块" or "第 N 节"."""
    return [(f.severity, f.code, re.match(r"第 \d+ [块节]", f.where).group(0), f.message)
            for f in report.findings if f.severity in (ERROR, WARNING)]


@pytest.mark.parametrize("name", PROBLEMS)
def test_each_problem_is_reported_exactly_and_nothing_else(name, edited, built_sample):
    change, expected = PROBLEMS[name]
    report = run_check(edited(change), built_sample[1], fonts_probe=lambda: "SimSun\nSimHei")  # the fonts of this machine are not under test
    assert signature(report) == expected, report.markdown()
    assert len(report.of(MANUAL)) == 6  # the six standing items (the blank cover page is one), nothing added
