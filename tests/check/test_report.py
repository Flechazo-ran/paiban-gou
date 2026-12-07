from thesis_format.check.report import ERROR, MANUAL, MAX_PLACES, WARNING, Report


def make() -> Report:
    return Report(source="a.docx", school="bigc", roles_from="自动识别")


def test_counts_and_codes():
    report = make()
    report.add(ERROR, "format.size", "正文字号是五号，应为小四", "第 3 块")
    report.add(WARNING, "format.italic", "整段是斜体", "第 4 块")
    report.add(MANUAL, "manual.terms", "术语是否统一")
    assert report.errors == 1
    assert report.codes() == ["format.size"]
    assert report.codes(WARNING) == ["format.italic"]
    assert report.summary() == "错误 1 条，警告 1 条，需人工核对 1 条"


def test_markdown_groups_equal_findings():
    report = make()
    for n in (3, 5, 8):
        report.add(ERROR, "format.size", "正文字号是五号，应为小四", f"第 {n} 块")
    text = report.markdown()
    assert "## 错误（3）" in text
    assert text.count("正文字号是五号，应为小四") == 1
    assert "（3 处）：第 3 块；第 5 块；第 8 块" in text


def test_markdown_names_only_the_first_places():
    report = make()
    for n in range(1, MAX_PLACES + 5):
        report.add(ERROR, "format.size", "字号不对", f"第 {n} 块")
    text = report.markdown()
    assert f"第 {MAX_PLACES} 块 等" in text
    assert f"第 {MAX_PLACES + 1} 块" not in text


def test_empty_levels_say_none():
    assert make().markdown().count("（无）") == 3


def test_header_lines_and_undetermined_section():
    report = make()
    report.mark_undetermined("缩进")
    report.mark_undetermined("缩进")
    text = report.markdown()
    assert "- 文件：a.docx" in text
    assert "- 段落角色来源：自动识别" in text
    assert "## 未判定的属性" in text
    assert "- 缩进：2 处" in text
