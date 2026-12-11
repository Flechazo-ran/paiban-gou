import shutil
import zipfile

import pytest
from docx import Document
from docx.oxml.ns import qn
from lxml import etree

from paiban_gou.analyze.markdown_analyzer import analyze_markdown
from paiban_gou.build.from_markdown import build_from_markdown
from paiban_gou.layout.xmlutil import text_of
from paiban_gou.profile import load_profile
from paiban_gou.structure import StructureError, load_structure, save_structure
from wording import says


def body_paragraphs(docx_path):
    doc = Document(str(docx_path))
    return doc, [(p.style.style_id, p.text) for p in doc.paragraphs]


def test_sample_builds_clean(built_sample):
    work, profile, result = built_sample
    assert result.warnings == []
    assert result.problems == []
    assert (work / "thesis.docx").stat().st_size > 10_000


def test_sections_headers_and_page_number_formats(built_sample):
    work, profile, result = built_sample
    doc = Document(str(work / "thesis.docx"))
    rows = []
    for s in doc.sections:
        pg = s._sectPr.find(qn("w:pgNumType"))
        rows.append((s.header.paragraphs[0].text.partition("\t")[2], pg.get(qn("w:fmt")), pg.get(qn("w:start"))))
    assert rows == [
        ("", "upperRoman", None),  # the blank cover page: a section of its own, no header text
        ("摘要", "upperRoman", "1"), ("ABSTRACT", "upperRoman", None), ("目录", "upperRoman", None),
        ("图清单", "upperRoman", None), ("表清单", "upperRoman", None), ("主要符号说明", "upperRoman", None),
        ("引言", "decimal", "1"), ("方法设计", "decimal", None), ("实验与分析", "decimal", None),
        ("结论", "decimal", None), ("参考文献", "decimal", None), ("网络结构参数", "decimal", None),
        ("致谢", "decimal", None), ("独创性声明和学位论文授权使用声明", "decimal", None),
    ]


def test_headings_numbering_and_captions(built_sample):
    work, _, _ = built_sample
    _, paragraphs = body_paragraphs(work / "thesis.docx")
    headings = [t for s, t in paragraphs if s in ("Heading1", "Heading2", "Heading3")]
    assert headings == [
        "摘要", "ABSTRACT", "图清单", "表清单", "主要符号说明",
        "第1章  引言", "1.1  研究背景", "1.2  研究内容", "1.2.1  技术路线",
        "第2章  方法设计", "2.1  图像预处理", "2.2  缺陷判定", "2.2.1  实现细节",
        "第3章  实验与分析", "3.1  数据集与评价指标", "3.2  实验结果",
        "第4章  结论", "参考文献", "附录A", "致谢",
    ]
    captions = [t for s, t in paragraphs if s in ("FigureCaption", "TableCaption")]
    assert captions == [
        "图1-1 整体技术路线", "表3-1 数据集中各类缺陷的数量", "表3-2 不同方法的检测结果对比",
        "图3-1 典型样本的检测效果", "表A-1 网络各层的主要参数",
    ]
    assert ("AppendixTitle", "网络结构参数") in paragraphs


def test_cross_references_and_list_markers(built_sample):
    work, _, _ = built_sample
    _, paragraphs = body_paragraphs(work / "thesis.docx")
    text = "\n".join(t for _, t in paragraphs)
    assert "整体技术路线如图1-1所示" in text
    assert "综合得分由式（2-2）给出" in text
    assert "见式（2-3）" in text
    assert "各方法的对比结果见表3-2" in text
    assert "[@" not in text
    items = [t for s, t in paragraphs if s == "ThesisBody" and t[:1] == "(" and t[2:3] == ")"]
    assert [t[:3] for t in items] == ["(1)", "(2)", "(3)", "(4)"]


def test_citations_are_superscript_and_not_in_headings(built_sample):
    work, _, _ = built_sample
    doc = Document(str(work / "thesis.docx"))
    sup = [r.text for p in doc.paragraphs for r in p.runs if r.font.superscript]
    assert sup == ["[1]", "[2,3]", "[4-6]", "[7]", "[8]", "[9]", "[10]", "[11]"]
    for p in doc.paragraphs:
        if p.style.style_id.startswith("Heading"):
            assert not any(r.font.superscript for r in p.runs)


def test_references_use_three_digit_tiers_and_a_tab(built_sample):
    work, _, _ = built_sample
    doc, paragraphs = body_paragraphs(work / "thesis.docx")
    refs = [(s, t) for s, t in paragraphs if s.startswith("ThesisReference")]
    assert len(refs) == 12
    assert [s for s, _ in refs[:9]] == ["ThesisReference1"] * 9
    assert [s for s, _ in refs[9:]] == ["ThesisReference2"] * 3
    assert refs[0][1].startswith("[1]\t张三")
    assert refs[9][1].startswith("[10]\tKingma")


def test_equations_normal_and_wide(built_sample):
    work, _, _ = built_sample
    doc = Document(str(work / "thesis.docx"))
    eq_paragraphs = [p for p in doc.paragraphs if p.style.style_id == "ThesisEquation"]
    assert eq_paragraphs == []  # every numbered formula is in a table: beside a number on one line it would be laid out inline
    tables = doc.element.body.findall(qn("w:tbl"))
    numbered = [t for t in tables if t.xpath(".//w:pStyle[@w:val='ThesisEquationNumber']")]
    assert [text_of(t)[-6:] for t in numbered] == ["（2-1）", "（2-2）", "（2-3）"]
    # the formula of each is a display formula (m:oMathPara) alone in the middle cell
    assert all(t.xpath("count(w:tr/w:tc[2]//m:oMathPara/m:oMath)") == 1 for t in numbered)
    wide = [numbered[1]]
    # the sample's wide formula is wider than wide_threshold, so it takes the table, and it fits the formula column
    from paiban_gou.layout.equations import estimate_width_mm
    profile = built_sample[1]
    latex = next(m for m in (work / "thesis.md").read_text(encoding="utf-8").split("$$") if r"\mathrm{score}" in m)
    estimate = estimate_width_mm(latex, profile)
    grid = [int(g.get(qn("w:w"))) for g in wide[0].find(qn("w:tblGrid"))]
    assert profile.equation.wide_threshold.mm() < estimate
    assert estimate * 1.05 < grid[1] * 25.4 / 1440


def test_three_line_tables_and_merged_header(built_sample):
    work, _, _ = built_sample
    doc = Document(str(work / "thesis.docx"))
    tables = [t for t in doc.element.body.findall(qn("w:tbl")) if not t.xpath(".//w:pStyle[@w:val='ThesisEquationNumber']")]
    assert len(tables) == 4  # symbols, data, compare, layers
    compare = tables[2]
    flags = [r.find(qn("w:trPr")).find(qn("w:tblHeader")) is not None for r in compare.findall(qn("w:tr"))]
    assert flags == [True, True, False, False, False]
    first = compare.findall(qn("w:tr"))[0].findall(qn("w:tc"))
    assert first[1].find(qn("w:tcPr")).find(qn("w:gridSpan")).get(qn("w:val")) == "2"
    assert first[0].find(qn("w:tcPr")).find(qn("w:vMerge")).get(qn("w:val")) == "restart"


def test_paragraph_after_a_table_uses_the_spaced_style(built_sample):
    work, _, _ = built_sample
    _, paragraphs = body_paragraphs(work / "thesis.docx")
    index = next(i for i, (s, t) in enumerate(paragraphs) if t.startswith("评价指标采用"))
    # this paragraph also holds inline formulas, hence the "Math" variant of the after-table style
    assert paragraphs[index][0] == "ThesisBodyAfterTableMath"
    assert not paragraphs[index + 1][0].startswith("ThesisBodyAfterTable")


def test_footnote_and_figures(built_sample):
    work, _, _ = built_sample
    doc = Document(str(work / "thesis.docx"))
    with zipfile.ZipFile(work / "thesis.docx") as z:
        assert "24 GB 显存" in z.read("word/footnotes.xml").decode("utf-8")
    assert len(doc.inline_shapes) == 2
    assert all(s.width <= 150 * 36000 + 2 for s in doc.inline_shapes)


def test_declaration_is_the_last_section_with_two_titles(built_sample):
    work, _, _ = built_sample
    _, paragraphs = body_paragraphs(work / "thesis.docx")
    tail = paragraphs[-11:]
    assert tail[0] == ("DeclarationTitle", "独创性声明")
    assert tail[5] == ("DeclarationTitle", "学位论文授权使用声明")
    assert not any(s.startswith("Heading") for s, _ in tail)  # neither title is an outline-level heading


def test_build_is_deterministic(built_sample, tmp_path):
    work, profile, _ = built_sample
    build_from_markdown(work / "structure.json", profile, tmp_path / "again.docx")
    assert (tmp_path / "again.docx").read_bytes() == (work / "thesis.docx").read_bytes()


def test_lists_option_overrides_structure(built_sample, tmp_path):
    work, profile, _ = built_sample
    result = build_from_markdown(work / "structure.json", profile, tmp_path / "a.docx", lists=["tables"])
    assert [p.header_right for p in result.plans][:6] == ["", "摘要", "ABSTRACT", "目录", "表清单", "引言"]
    assert any("symbols" in w.message for w in result.warnings)
    assert result.problems == []


def test_unsupported_math_stays_red_and_is_reported(built_sample, tmp_path, fake_unsupported_math):
    work, profile, _ = built_sample
    src = tmp_path / "t.md"
    src.write_text(
        (work / "thesis.md").read_text(encoding="utf-8").replace("$3 \\times 3$ | 16", "$\\unsupportedcmd$ | 16"),
        encoding="utf-8",
    )
    shutil.copytree(work / "figures", tmp_path / "figures")
    analyze_markdown(src, tmp_path / "s.json")
    result = build_from_markdown(tmp_path / "s.json", profile, tmp_path / "o.docx")
    assert [w.kind for w in result.warnings] == ["math"]
    table_line = next(i for i, line in enumerate(src.read_text(encoding="utf-8").split("\n"), 1) if "unsupportedcmd" in line)
    first_table_line = max(i for i in range(1, table_line) if src.read_text(encoding="utf-8").split("\n")[i - 1].startswith("Table:")) + 1
    assert result.warnings[0].location == f"t.md:{first_table_line}"  # first line of the table that holds the formula
    doc = Document(str(tmp_path / "o.docx"))
    red = doc.element.body.xpath('.//w:r[w:rPr/w:color/@w:val="FF0000"]')
    assert [text_of(r) for r in red] == ["$\\unsupportedcmd$"]


def test_changed_source_is_refused(built_sample, tmp_path):
    work, profile, _ = built_sample
    shutil.copytree(work, tmp_path / "w")
    with open(tmp_path / "w" / "thesis.md", "a", encoding="utf-8") as fh:
        fh.write("\n追加。\n")
    with pytest.raises(StructureError, match="sha256"):
        build_from_markdown(tmp_path / "w" / "structure.json", profile, tmp_path / "o.docx")


def test_discarded_blocks_are_left_out(built_sample, tmp_path):
    work, profile, _ = built_sample
    shutil.copytree(work, tmp_path / "w")
    structure = load_structure(tmp_path / "w" / "structure.json")
    for b in structure.blocks:
        if b.text.startswith("感谢导师"):
            b.role = "discard"
    save_structure(structure, tmp_path / "w" / "structure.json")
    build_from_markdown(tmp_path / "w" / "structure.json", profile, tmp_path / "o.docx")
    _, paragraphs = body_paragraphs(tmp_path / "o.docx")
    assert not any(t.startswith("感谢导师") for _, t in paragraphs)
    assert ("Heading1", "致谢") in paragraphs


def test_paragraphs_with_inline_formulas_use_the_at_least_line_height(built_sample):
    work, _, _ = built_sample
    doc, paragraphs = body_paragraphs(work / "thesis.docx")
    style_of = lambda prefix: next(s for s, t in paragraphs if t.startswith(prefix))  # noqa: E731
    assert style_of("设采集到的灰度图像为") == "ThesisBodyMath"  # has $I$, $\mu$, ...
    assert style_of("印刷品在生产过程中") == "ThesisBody"  # no formula: still exactly 20 pt
    lines = {
        s.get(qn("w:styleId")): s.find(qn("w:pPr")).find(qn("w:spacing")).get(qn("w:lineRule"))
        for s in doc.styles.element.findall(qn("w:style"))
        if s.find(qn("w:pPr")) is not None and s.find(qn("w:pPr")).find(qn("w:spacing")) is not None
    }
    assert (lines["ThesisBody"], lines["ThesisBodyMath"]) == ("exact", "atLeast")


def test_a_failed_formula_does_not_change_the_line_height(md_file, build_md, fake_unsupported_math):
    path = md_file(r"# 引言" "\n\n" r"只有一个转不了的公式 $\unsupportedcmd$ 在这里。" "\n\n" "普通 $x$ 公式。\n")
    docx, result = build_md(path)
    styles = [s for s, t in body_paragraphs(docx)[1] if "公式" in t]
    assert styles == ["ThesisBody", "ThesisBodyMath"]  # red text is not a formula object


def test_symbol_table_is_sorted_by_letter_and_rows_move_whole(md_file, build_md):
    body = (
        "# 主要符号说明\n\n| 符号 | 含义 | 单位 |\n|---|---|---|\n"
        "| z | 第四个 | m |\n| $\\alpha$ | 第二个 | rad |\n| a | 第一个 | s |\n| B | 第三个 | kg |\n\n"
        "# 引言\n\n正文。\n"
    )
    docx, _ = build_md(md_file(body))
    symbols = Document(str(docx)).tables[0]
    rows = [[c.text for c in row.cells] for row in symbols.rows]
    assert rows[0] == ["符号", "含义", "单位"]
    # alpha's symbol is an equation object, so its cell text is empty; the rest of the row travels with it
    assert [r[1:] for r in rows[1:]] == [["第一个", "s"], ["第二个", "rad"], ["第三个", "kg"], ["第四个", "m"]]
    assert [r[0] for r in rows[1:]] == ["a", "", "B", "z"]


def test_sample_symbol_table_is_sorted_even_though_the_source_is_not(built_sample):
    work, _, _ = built_sample
    symbols = Document(str(work / "thesis.docx")).tables[0]
    meanings = [row.cells[1].text for row in symbols.rows]
    assert meanings == ["含义", "样本数量", "精确率", "召回率", "第  项检测得分"]  # N, P, R, s_i (the formula object between the spaces is not text)


def test_malformed_formula_that_fails_to_convert_does_not_break_the_build(md_file, build_md, fake_unsupported_math):
    path = md_file("# 引言\n\n$$ \\sqrt[3{x} \\unsupportedcmd $$\n\n正文。\n")
    docx, result = build_md(path)  # used to raise ValueError inside the width estimate
    assert [(w.kind, w.location) for w in result.warnings if w.kind != "placeholder"] == [("math", "t.md:10")]
    doc = Document(str(docx))
    red = doc.element.body.xpath('.//w:r[w:rPr/w:color/@w:val="FF0000"]')
    assert [text_of(r) for r in red] == ["$$\\sqrt[3{x} \\unsupportedcmd$$"]
    assert doc.element.body.findall(qn("w:tbl")) == []  # kept in the normal one-paragraph layout
    assert red[0].getparent().xpath("string(w:pPr/w:pStyle/@w:val)") == "ThesisEquation"


def test_citation_in_a_table_caption_is_superscript(md_file, build_md):
    body = "# 引言\n\nTable: 数据来自[3] {#tbl:a}\n| a | b |\n|---|---|\n| 1 | 2 |\n"
    docx, _ = build_md(md_file(body))
    caption = next(p for p in Document(str(docx)).paragraphs if p.style.style_id == "TableCaption")
    assert [(r.text, bool(r.font.superscript)) for r in caption.runs] == [
        ("表1-1 ", False), ("数据来自", False), ("[3]", True),
    ]


def test_declaration_fallback_builds_and_passes_the_self_check(built_sample, tmp_path):
    from paiban_gou.profile import Declaration, DeclTitle

    work, profile, _ = built_sample
    fallback = profile.model_copy(deep=True)
    fragments = list(fallback.declaration.fragments)
    fragments[0] = DeclTitle(kind="title", text="独创性声明", in_toc=True)
    fallback.declaration = Declaration(fragments=fragments)
    result = build_from_markdown(work / "structure.json", fallback, tmp_path / "f.docx")
    assert result.problems == []
    _, paragraphs = body_paragraphs(tmp_path / "f.docx")
    assert ("Heading1", "独创性声明") in paragraphs
    with zipfile.ZipFile(tmp_path / "f.docx") as z:
        xml = z.read("word/document.xml").decode("utf-8")
    assert " TC " not in xml and "\\f " not in xml


def test_first_paragraph_after_a_table_ending_section_is_plain_body(built_sample):
    work, _, _ = built_sample
    _, paragraphs = body_paragraphs(work / "thesis.docx")
    i = paragraphs.index(("Heading1", "致谢"))  # the appendix before it ends with a table
    assert paragraphs[i + 1][0] == "ThesisBody"
    assert paragraphs[i - 1][0] != "ThesisBody"  # i.e. the appendix really does end with a table block


def test_abstract_and_keywords_labels_are_bold_and_words_are_separated(built_sample):
    work, _, _ = built_sample
    doc = Document(str(work / "thesis.docx"))
    by_style = [p for p in doc.paragraphs if p.style.style_id == "ThesisKeywords"]
    zh, en = by_style
    assert [(r.text, bool(r.font.bold)) for r in zh.runs] == [
        ("关键词：", True), ("印刷品；缺陷检测；机器视觉；轻量卷积网络", False)
    ]
    assert [(r.text, bool(r.font.bold)) for r in en.runs] == [
        ("KEYWORDS：", True), ("printed products; defect detection; machine vision; lightweight CNN", False)
    ]
    abstracts = [p.text for p in doc.paragraphs[1:4]]  # paragraph 0 is the blank cover page
    assert abstracts[0] == "摘要" and abstracts[1].startswith("针对印刷品表面缺陷检测")


def test_appendix_text_after_a_table_uses_the_appendix_after_table_styles(md_file, build_md):
    body = (
        "# 引言\n\n正文。\n\n# 附录A 数据\n\n"
        "Table: 表一 {#tbl:a}\n| a | b |\n|---|---|\n| 1 | 2 |\n\n表后的附录正文。\n\n"
        "Table: 表二 {#tbl:b}\n| a | b |\n|---|---|\n| 1 | 2 |\n\n含公式 $x$ 的表后附录正文。\n"
    )
    docx, _ = build_md(md_file(body))
    doc = Document(str(docx))
    style_of = lambda prefix: next(p.style.style_id for p in doc.paragraphs if p.text.startswith(prefix))  # noqa: E731
    assert style_of("表后的附录正文") == "ThesisAppendixBodyAfterTable"
    assert style_of("含公式") == "ThesisAppendixBodyAfterTableMath"
    ids = {s.get(qn("w:styleId")) for s in doc.styles.element.findall(qn("w:style"))}
    assert {"ThesisAppendixBodyAfterTable", "ThesisAppendixBodyAfterTableMath"} <= ids  # both are defined


def test_citations_in_table_cells_are_superscript_like_in_the_body(built_sample):
    work, _, _ = built_sample
    doc = Document(str(work / "thesis.docx"))
    cell = next(c for t in doc.tables for row in t.rows for c in row.cells if c.text.startswith("文献"))
    # "文献[12]方法": a bracketed number is a superscript wherever it stands (rule 4.7.8)
    assert [(r.text, bool(r.font.superscript)) for r in cell.paragraphs[0].runs] == [
        ("文献", False), ("[12]", True), ("方法", False)
    ]


def test_one_rule_for_body_cells_captions_and_footnotes(md_file, build_md):
    body = (
        "# 引言\n\n文献[1]提出，研究[2]表明[^n]。\n\n"
        "Table: 文献[3]的数据[4] {#tbl:a}\n| 来源 | 备注 |\n|---|---|\n| 文献[5] | 见[6] |\n\n"
        "[^n]: 参考文献[7]指出[8]。\n"
    )
    docx, _ = build_md(md_file(body))
    doc = Document(str(docx))
    sup = lambda paragraph: [r.text for r in paragraph.runs if r.font.superscript]  # noqa: E731
    body_p = next(p for p in doc.paragraphs if p.text.startswith("文献"))
    assert sup(body_p) == ["[1]", "[2]"]
    caption = next(p for p in doc.paragraphs if p.style.style_id == "TableCaption")
    assert sup(caption) == ["[3]", "[4]"]
    cells = [c.paragraphs[0] for c in doc.tables[0].rows[1].cells]
    assert [sup(c) for c in cells] == [["[5]"], ["[6]"]]
    with zipfile.ZipFile(docx) as z:
        note = etree.fromstring(z.read("word/footnotes.xml"))
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    marked = note.xpath('//w:footnote[@w:id="1"]//w:r[w:rPr/w:vertAlign]/w:t/text()', namespaces={"w": W})
    assert marked == ["[7]", "[8]"]


def test_caption_formulas_and_italics_are_rendered(md_file, build_md, write_png, tmp_path):
    write_png(tmp_path / "a.png", 8, 8)
    body = (
        "# 引言\n\n![指标 *F* 与 $F_1$](a.png){#fig:a}\n\n"
        "Table: 数据 $x$ 的统计 {#tbl:t}\n| a | b |\n|---|---|\n| 1 | 2 |\n"
    )
    docx, _ = build_md(md_file(body))
    doc = Document(str(docx))
    figure = next(p for p in doc.paragraphs if p.style.style_id == "FigureCaption")._p
    assert [c.tag.split("}")[1] for c in figure if not c.tag.endswith("pPr")] == ["r", "r", "r", "r", "oMath"]  # label, text, italic F, text, formula
    assert figure.xpath("count(w:r[w:rPr/w:i])") == 1
    assert "$" not in text_of(figure) and "*" not in text_of(figure)
    table = next(p for p in doc.paragraphs if p.style.style_id == "TableCaption")._p
    assert len(table.xpath("m:oMath")) == 1
    assert text_of(table) == "表1-1 数据  的统计"  # no "{#tbl:t}" and no "Table:" left behind


def test_symbol_sort_ignores_decoration_commands(md_file, build_md):
    body = (
        "# 主要符号说明\n\n| 符号 | 含义 | 单位 |\n|---|---|---|\n"
        "| $\\mathbf{x}$ | 第四 | m |\n| $\\hat{I}$ | 第二 | A |\n| $\\mathrm{max}$ | 第三 | - |\n"
        "| $\\bar{a}$ | 第一 | s |\n\n# 引言\n\n正文。\n"
    )
    docx, _ = build_md(md_file(body))
    rows = [[c.text for c in row.cells] for row in Document(str(docx)).tables[0].rows]
    assert [r[1] for r in rows[1:]] == ["第一", "第二", "第三", "第四"]  # a, i, max, x


def test_symbol_key_examples():
    from paiban_gou.build.from_markdown import _symbol_key

    expected = {
        r"$\hat{I}$": "i", r"$\mathbf{x}$": "x", r"$\mathrm{max}$": "max",
        r"$\alpha$": "alpha", r"$\vec{v}_0$": "v0", "$s_i$": "si",
    }
    assert {text: _symbol_key(text)[0] for text in expected} == expected


def test_edited_list_items_get_real_numbers_in_the_document(md_file, tmp_path):
    path = md_file("# 引言\n\n- 甲\n- 乙\n\n丙段落\n")
    analyze_markdown(path, tmp_path / "s.json")
    structure = load_structure(tmp_path / "s.json")
    next(b for b in structure.blocks if b.text == "丙段落").role = "list_item"
    save_structure(structure, tmp_path / "s.json")
    build_from_markdown(tmp_path / "s.json", load_profile("bigc"), tmp_path / "o.docx")
    _, paragraphs = body_paragraphs(tmp_path / "o.docx")
    assert [t for _, t in paragraphs if t[:1] == "("] == ["(1)甲", "(2)乙", "(3)丙段落"]


def test_footnotes_keep_rich_text_and_formulas_in_the_document(md_file, build_md):
    docx, result = build_md(md_file("# 引言\n\n正文[^a]。\n\n[^a]: 见**粗体**、*斜体*和 $x^2$。\n"))
    assert result.problems == [] and [w for w in result.warnings if w.kind != "placeholder"] == []
    with zipfile.ZipFile(docx) as z:
        root = etree.fromstring(z.read("word/footnotes.xml"))
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "m": "http://schemas.openxmlformats.org/officeDocument/2006/math"}
    note = root.xpath('w:footnote[@w:id="1"]', namespaces=ns)[0]
    assert len(note.xpath(".//m:oMath", namespaces=ns)) == 1
    assert len(note.xpath(".//w:r[w:rPr/w:b]", namespaces=ns)) == 1 and len(note.xpath(".//w:r[w:rPr/w:i]", namespaces=ns)) == 1


def test_a_heading_with_a_formula_is_built(md_file, build_md):
    docx, result = build_md(md_file("# 引言\n\n## 数组 $a[1]$ 的用法\n\n正文。\n"))
    heading = next(p for p in Document(str(docx)).paragraphs if p.style.style_id == "Heading2")
    assert heading.text.startswith("1.1  数组") and len(heading._p.xpath("m:oMath")) == 1


# ----- header text is the rendered plain text ------------------------------------------

def test_header_uses_rendered_text_not_markdown_source(md_file, build_md):
    path = md_file("# 基于 **深度** 的 *F* 与 `code` 及 $F_1$\n\n正文。\n")
    _, result = build_md(path)
    chapter = next(p for p in result.plans if p.header_right.startswith("基于"))
    assert chapter.header_right == "基于 深度 的 F 与 code 及 F_1"


def test_header_length_warning_counts_rendered_text(md_file, build_md):
    markup = "**" + "甲" * 20 + "**"  # 24 source characters, 20 rendered
    _, result = build_md(md_file(f"# {markup}\n\n正文。\n"))
    assert not [w for w in result.warnings if "页眉" in str(w)]
    long = "乙" * 26
    _, result = build_md(md_file(f"# **{long}**\n\n正文。\n"))
    warning = next(w for w in result.warnings if "页眉" in str(w))
    assert long in str(warning) and "**" not in str(warning)


def test_appendix_header_uses_rendered_title(md_file, build_md):
    _, result = build_md(md_file("# 引言\n\n正文。\n\n# 附录A **原始** 数据\n\n内容。\n"))
    assert "原始 数据" in [p.header_right for p in result.plans]


# ----- lists without content, unused footnotes ------------------------------------------------------

def test_figure_list_without_figures_warns_and_builds_no_empty_page(md_file, build_md):
    front = "---\nabstract: 摘要内容。\nkeywords: 甲；乙\nabstract_en: Abstract text.\nkeywords_en: a; b\nlists: [figures, tables]\n---\n"
    docx, result = build_md(md_file("# 引言\n\n正文。\n", front=front))
    kinds = [w.kind for w in result.warnings]
    assert kinds.count("lists") == 2
    texts = " ".join(w.message for w in result.warnings)
    assert "图清单" in texts and "表清单" in texts
    assert result.lists == [] and result.problems == []
    titles = [p.text for p in Document(str(docx)).paragraphs]
    assert "图清单" not in titles and "表清单" not in titles


def test_list_with_content_is_still_built_without_warning(built_sample):
    work, profile, result = built_sample
    assert result.lists == ["figures", "tables", "symbols"]
    assert not [w for w in result.warnings if w.kind == "lists"]


def test_only_the_empty_list_is_dropped(md_file, build_md, write_png, tmp_path):
    write_png(tmp_path / "a.png", 8, 8)
    front = "---\nabstract: 摘要内容。\nkeywords: 甲；乙\nabstract_en: Abstract text.\nkeywords_en: a; b\nlists: [figures, tables]\n---\n"
    _, result = build_md(md_file("# 引言\n\n![图题](a.png){#fig:a}\n", front=front))
    assert result.lists == ["figures"]
    found = [w.message for w in result.warnings if w.kind == "lists"]
    assert len(found) == 1 and says(found[0], "表清单", "没有表格", "不生成")


def test_unused_footnote_definition_warns(md_file, build_md):
    _, result = build_md(md_file("# 引言\n\n正文[^a]。\n\n[^a]: 用到的。\n[^b]: 没用到的。\n"))
    unused = [w for w in result.warnings if w.kind == "footnote"]
    assert len(unused) == 1 and "[^b]" in unused[0].message and "[^a]" not in unused[0].message


def test_used_footnotes_do_not_warn(md_file, build_md):
    _, result = build_md(md_file("# 引言\n\n正文[^a]。\n\n[^a]: 用到的。\n"))
    assert [w for w in result.warnings if w.kind != "placeholder"] == []


def test_appendix_title_in_the_body_is_rendered_text(md_file, build_md):
    docx, _ = build_md(md_file("# 引言\n\n正文。\n\n# 附录A **网络**结构\n\n内容。\n"))
    texts = [p.text for p in Document(str(docx)).paragraphs]
    assert "网络结构" in texts and "附录A" in texts
    assert not [t for t in texts if "**" in t]
