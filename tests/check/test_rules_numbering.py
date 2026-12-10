from check_helpers import replace_text
from paiban_gou.check.report import ERROR, WARNING
from paiban_gou.check.rules_numbering import check_numbering, label_regex
from wording import says


def test_label_regex_follows_the_profile_format():
    rx = label_regex("图{chapter}-{n}")
    match = rx.match("图A-12 标题")
    assert (match.group("chapter"), match.group("n")) == ("A", "12")
    assert rx.match("图1 标题") is None and rx.match("图3-1") is not None
    assert label_regex("（{chapter}-{n}）").search("式（2-1）").group(0) == "（2-1）"


def test_the_built_sample_has_no_numbering_finding(docx_path, apply_rule):
    assert apply_rule(docx_path, check_numbering).findings == []


def test_a_reference_to_a_missing_figure_and_the_missing_hint(edited, apply_rule):
    report = apply_rule(edited(lambda d: replace_text(d, "图3-1", "图3-2")), check_numbering)
    assert report.codes() == ["numbering.missing_target"]
    assert says(report.of(ERROR)[0].message, "「图3-2」", "没有这个编号")
    assert report.codes(WARNING) == ["numbering.no_hint"]  # 图3-1 is no longer mentioned before it


def test_no_hint_alone_is_a_warning(edited, apply_rule):
    report = apply_rule(edited(lambda d: replace_text(d, "图3-1", "下图")), check_numbering)
    assert report.codes() == [] and report.codes(WARNING) == ["numbering.no_hint"]
    assert "图3-1 出现之前" in report.of(WARNING)[0].message


def test_duplicate_gap_and_wrong_chapter(edited, apply_rule):
    dup = apply_rule(edited(lambda d: replace_text(d, "表3-2 ", "表3-1 ")), check_numbering)
    assert sorted(dup.codes()) == ["numbering.duplicate", "numbering.missing_target"]  # 表3-2 is still cited
    gap = apply_rule(edited(lambda d: replace_text(d, "图3-1 ", "图3-3 ")), check_numbering)
    assert sorted(gap.codes()) == ["numbering.gap", "numbering.missing_target"]
    chapter = apply_rule(edited(lambda d: replace_text(d, "图3-1 ", "图4-1 ")), check_numbering)
    assert sorted(chapter.codes()) == ["numbering.missing_target", "numbering.wrong_chapter"]


def test_caption_without_the_school_format(edited, apply_rule):
    report = apply_rule(edited(lambda d: replace_text(d, "表3-1 ", "表1 ")), check_numbering)
    # the table that lost its number also leaves a gap before 表3-2 and makes every reference to 表3-1 dangle
    assert set(report.codes()) == {"numbering.caption_format", "numbering.gap", "numbering.missing_target"}
    assert says(" ".join(f.message for f in report.of(ERROR)), "表题", "「表章号-序号」", "「表2-1」")


def test_caption_separator(edited, apply_rule):
    report = apply_rule(edited(lambda d: replace_text(d, "表3-1 ", "表3-1  ")), check_numbering)
    assert report.codes() == ["numbering.caption_separator"]


def test_equation_numbers(edited, apply_rule):
    half = apply_rule(edited(lambda d: replace_text(d, "（2-1）", "(2-1)")), check_numbering)
    assert half.codes() == ["numbering.equation_format"]
    assert says(half.of(ERROR)[0].message, "(2-1)", "「（章号-序号）」", "全角括号", "「（2-1）」")
    missing = apply_rule(edited(lambda d: replace_text(d, "（2-3）", "")), check_numbering)
    assert sorted(missing.codes()) == ["numbering.equation_missing", "numbering.missing_target", "numbering.missing_target"]


PLACEHOLDER = "图1占位：总体框架流程图——见《图表绘制要求》"


def test_a_figure_placeholder_is_an_error_and_not_a_reference(edited, apply_rule):
    report = apply_rule(edited(lambda d: replace_text(d, "图3-1", PLACEHOLDER)), check_numbering)
    errors = report.of(ERROR)
    assert report.codes() == ["placeholder.figure"]  # no numbering.missing_target for 图1
    assert says(errors[0].message, "图1", "占位", "放上图")


def test_a_placeholder_in_brackets_and_a_table_placeholder(edited, apply_rule):
    def change(doc):
        replace_text(doc, "图3-1", "（图2占位：流程图，见表9-9）")
        replace_text(doc, "表3-1", "表1占位：对比数据")

    report = apply_rule(edited(change), check_numbering)
    assert sorted(report.codes()) == ["placeholder.figure", "placeholder.table"]
    figure, table = sorted((f.message for f in report.of(ERROR)), key=lambda m: not m.startswith("图"))
    assert says(figure, "图2", "占位", "放上图") and says(table, "表1", "占位", "放上表")


def test_not_equation_words_are_not_formula_references(edited, apply_rule):
    report = apply_rule(edited(lambda d: replace_text(d, "图3-1", "由不等式（9）可知，本式（8）成立；见图3-1")), check_numbering)
    assert report.codes() == []
