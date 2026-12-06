import shutil
from pathlib import Path

import pytest

from thesis_format.analyze.markdown_analyzer import (
    analyze_markdown,
    apply_structure,
    parse_markdown,
)
from thesis_format.errors import MarkdownError
from thesis_format.structure import StructureError, load_structure

FRONT = """---
abstract: 摘要内容。
keywords: 甲；乙
abstract_en: Abstract text.
keywords_en: a; b
---
"""


def write(tmp_path: Path, body: str, front: str = FRONT) -> Path:
    path = tmp_path / "t.md"
    path.write_text(front + "\n" + body, encoding="utf-8")
    return path


def roles(parsed):
    return [(b.role, b.text) for b in parsed.blocks if b.index > 6]


@pytest.fixture()
def sample(tmp_path, root, make_figures):
    shutil.copy(root / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    return tmp_path / "thesis.md"


def test_sample_is_analyzed_into_the_expected_roles(sample, tmp_path):
    structure = analyze_markdown(sample, tmp_path / "out" / "structure.json")
    kinds = [b.role for b in structure.blocks]
    for role in ("abstract", "keywords", "abstract_en", "keywords_en", "symbol_table", "heading_1",
                 "heading_2", "heading_3", "list_item", "figure", "table_caption", "table",
                 "equation", "conclusion", "references_heading", "reference_item",
                 "appendix_heading", "acknowledgement", "body"):
        assert role in kinds, role
    assert kinds.count("reference_item") == 12
    assert kinds.count("equation") == 3
    assert structure.options.lists == ["figures", "tables", "symbols"]
    assert len({b.index for b in structure.blocks}) == len(structure.blocks)
    assert all(b.confidence == 1.0 and not b.confirmed for b in structure.blocks)
    saved = load_structure(tmp_path / "out" / "structure.json")
    assert saved.source == "../thesis.md"
    assert len(saved.sha256) == 64


def test_front_matter_paragraphs_and_keywords(tmp_path):
    front = FRONT.replace("abstract: 摘要内容。", "abstract: |\n  第一段。\n\n  第二段。")
    parsed = parse_markdown(write(tmp_path, "# 引言\n\n正文。\n", front))
    abstracts = [b for b in parsed.blocks if b.role == "abstract"]
    # real physical lines: key on line 2, first paragraph on line 3, a blank line, second paragraph on line 5
    assert [(b.index, b.text) for b in abstracts] == [(3, "第一段。"), (5, "第二段。")]
    keywords = next(b for b in parsed.blocks if b.role == "keywords")
    assert [t.content for t in keywords.tokens] == ["甲", "乙"]


def test_headings_and_special_titles(tmp_path):
    body = "# 引言\n\n## 背景\n\n### 细节\n\n# 结论\n\n# 参考文献\n\n[1] 甲. 乙[J].\n\n# 附录A 数据\n\n# 致谢\n\n谢谢。\n"
    parsed = parse_markdown(write(tmp_path, body))
    assert [r for r, _ in roles(parsed)] == [
        "heading_1", "heading_2", "heading_3", "conclusion", "references_heading",
        "reference_item", "appendix_heading", "acknowledgement", "body",
    ]


def test_figure_table_equation_attributes(tmp_path, write_png):
    write_png(tmp_path / "a.png", 8, 8)
    body = (
        "# 引言\n\n![图题](a.png){#fig:a}\n\n"
        "Table: 表题 {#tbl:t1}\n| a | b |\n|---|---|\n| 1 | 2 |\n\n"
        "$$ x=1 $$ {#eq:e1}\n\n"
        "$$\ny=2\n$$ {#eq:e2}\n\n"
        "见[@fig:a]、[@tbl:t1]、[@eq:e1]和[@eq:e2]。\n"
    )
    parsed = parse_markdown(write(tmp_path, body))
    fig = next(b for b in parsed.blocks if b.role == "figure")
    assert (fig.ident, fig.caption, fig.src.name) == ("a", "图题", "a.png")
    cap = next(b for b in parsed.blocks if b.role == "table_caption")
    assert (cap.ident, cap.caption, cap.header_rows) == ("t1", "表题", 1)
    eqs = [b for b in parsed.blocks if b.role == "equation"]
    assert [(e.latex, e.ident) for e in eqs] == [("x=1", "e1"), ("y=2", "e2")]
    assert eqs[1].index == 19  # line of the opening $$


def test_multi_row_header_merges(tmp_path):
    body = (
        "# 引言\n\nTable: 表 {#tbl:t header=2}\n"
        "| 方法 | 误差 | < | 耗时 |\n|---|---|---|---|\n| ^ | 均值 | 最大 | ^ |\n| A | 1 | 2 | 3 |\n"
    )
    parsed = parse_markdown(write(tmp_path, body))
    rows = next(b for b in parsed.blocks if b.role == "table").rows
    assert [(c.text, c.colspan, c.vmerge) for c in rows[0]] == [("方法", 1, "restart"), ("误差", 2, None), ("耗时", 1, "restart")]
    assert [(c.text, c.colspan, c.vmerge) for c in rows[1]] == [("^", 1, "continue"), ("均值", 1, None), ("最大", 1, None), ("^", 1, "continue")]
    assert len(rows[2]) == 4


def test_list_items_get_depth_and_number(tmp_path):
    parsed = parse_markdown(write(tmp_path, "# 引言\n\n- 甲\n  - 乙\n- 丙\n"))
    items = [b for b in parsed.blocks if b.role == "list_item"]
    assert [(b.text, b.level, b.number) for b in items] == [("甲", 0, 1), ("乙", 1, 1), ("丙", 0, 2)]


@pytest.mark.parametrize(
    "body,line,message",
    [
        ("# 引言\n\n见[@fig:nope]。\n", 10, "不存在的 fig:nope"),
        ("# 引言\n\n$$ x $$ {#eq:a}\n\n见[@eq:a]。\n", 12, "只有一个公式"),
        ("# 引言\n\n#### 太深\n", 10, "三级标题"),
        ("# 第1章 引言\n", 8, "不要手写编号"),
        ("# 引言\n\n## 1.1 背景\n", 10, "不要手写编号"),
        ("# 引言\n\n## 关于[1]的研究\n", 10, "不能有引用"),
        ("## 背景\n", 8, "一级标题"),
        ("正文\n", 8, "某个一级标题"),
        ("# 摘要\n", 8, "元数据区"),
        ("# 引言\n\n| a | b |\n|---|---|\n| 1 | 2 |\n", 10, "表题"),
        ("# 引言\n\nTable: 表 {#tbl:x}\n\n正文\n", 10, "紧跟一张表格"),
        ("# 引言\n\n![图](missing.png)\n", 10, "找不到图片"),
        ("# 引言\n\n文字 ![图](a.png) 文字\n", 10, "单独成段"),
        ("# 引言\n\n```\ncode\n```\n", 10, "代码块"),
        ("# 引言\n\n脚注[^x]。\n", 10, "没有对应的脚注定义"),
        ("# 引言\n\n$$ a\n", 10, "没有找到"),
        ("# 引言\n\n$$ a $$ 文字\n", 10, "只能写"),
        ("# 引言\n\n文字\n$$ a $$\n", 10, "前后各空一行"),
        ("# 参考文献\n\n[1] 甲.\n\n[3] 乙.\n", 12, "应为 [2]"),
        ("# 主要符号说明\n\n正文\n", 10, "只能放一张表格"),
    ],
)
def test_errors_name_the_line(tmp_path, write_png, body, line, message):
    write_png(tmp_path / "a.png", 8, 8)
    with pytest.raises(MarkdownError) as info:
        parse_markdown(write(tmp_path, body))
    assert info.value.line == line, str(info.value)
    assert message in info.value.message


def test_duplicate_ids_are_rejected(tmp_path, write_png):
    write_png(tmp_path / "a.png", 8, 8)
    body = "# 引言\n\n![甲](a.png){#fig:a}\n\n![乙](a.png){#fig:a}\n"
    with pytest.raises(MarkdownError, match="重复"):
        parse_markdown(write(tmp_path, body))


def test_missing_front_matter_and_keys(tmp_path):
    path = tmp_path / "t.md"
    path.write_text("# 引言\n", encoding="utf-8")
    with pytest.raises(MarkdownError, match="元数据区"):
        parse_markdown(path)
    # a missing abstract or keywords line is not an error: the build writes a placeholder for it
    parsed = parse_markdown(write(tmp_path, "# 引言\n", FRONT.replace("abstract_en: Abstract text.\n", "")))
    assert not any(b.role == "abstract_en" for b in parsed.blocks) and any(b.role == "keywords_en" for b in parsed.blocks)
    parsed = parse_markdown(write(tmp_path, "# 引言\n", "---\ntitle: x\n---\n"))
    assert not any(b.role in ("abstract", "keywords", "abstract_en", "keywords_en") for b in parsed.blocks)


def test_symbols_listed_without_table_is_an_error(tmp_path):
    front = FRONT.replace("keywords_en: a; b", "keywords_en: a; b\nlists: [symbols]")
    with pytest.raises(MarkdownError, match="symbols"):
        parse_markdown(write(tmp_path, "# 引言\n", front))


def test_apply_structure_roles(sample, tmp_path):
    out = tmp_path / "structure.json"
    structure = analyze_markdown(sample, out)
    parsed = parse_markdown(sample)
    first_body = next(b for b in structure.blocks if b.role == "body")
    first_body.role = "list_item"
    discarded = next(b for b in structure.blocks if b.role == "acknowledgement")
    discarded.role = "discard"
    kept = apply_structure(parsed, structure)
    assert next(b for b in kept if b.index == first_body.index).role == "list_item"
    assert all(b.index != discarded.index for b in kept)

    bad = next(b for b in structure.blocks if b.role == "heading_1")
    bad.role = "figure"
    with pytest.raises(StructureError, match="不能把 heading_1 改成 figure"):
        apply_structure(parse_markdown(sample), structure)


def test_apply_structure_rejects_a_structure_from_another_file(sample, tmp_path):
    structure = analyze_markdown(sample, tmp_path / "s.json")
    structure.blocks.pop()
    with pytest.raises(StructureError, match="重新运行 analyze"):
        apply_structure(parse_markdown(sample), structure)


def test_front_matter_indexes_are_real_file_lines(tmp_path):
    front = (
        "---\n"
        "title: 随便\n"
        "abstract: |\n"
        "  第一段第一行\n"
        "  第一段第二行\n"
        "\n"
        "  第二段\n"
        "\n"
        "\n"
        "  第三段\n"
        "keywords: 甲；乙\n"
        "abstract_en: Single line abstract.\n"
        "keywords_en: a; b\n"
        "---\n"
    )
    path = tmp_path / "t.md"
    path.write_text(front + "\n# 引言\n\n正文。\n", encoding="utf-8")
    lines = path.read_text(encoding="utf-8").split("\n")
    parsed = parse_markdown(path)
    for block in parsed.blocks:
        if block.role in ("abstract", "abstract_en"):
            first_words = block.text[:4]
            assert first_words in lines[block.index - 1], (block.index, block.text)
    assert [b.index for b in parsed.blocks if b.role == "abstract"] == [4, 7, 10]
    assert [b.index for b in parsed.blocks if b.role == "abstract_en"] == [12]


@pytest.mark.parametrize(
    "front_extra,message",
    [
        ("lists: 1", "lists 要写成列表"),
        ("lists: figures", "lists 要写成列表"),
        ("lists: [figures, 3]", "lists 要写成列表"),
        ("lists: [pictures]", "lists 要写成列表"),
    ],
)
def test_lists_type_errors_are_reported_in_chinese(tmp_path, front_extra, message):
    front = FRONT.replace("keywords_en: a; b", "keywords_en: a; b\n" + front_extra)
    with pytest.raises(MarkdownError, match=message) as info:
        parse_markdown(write(tmp_path, "# 引言\n", front))
    assert info.value.line == 6


@pytest.mark.parametrize(
    "replacement,message",
    [
        ("abstract: [一, 二]", "abstract 要写成文字"),
        ("abstract: 12", "abstract 要写成文字"),
        ("keywords: 3", "keywords 要写成一行文字"),
        ("keywords: {a: 1}", "keywords 要写成一行文字"),
    ],
)
def test_front_matter_value_type_errors(tmp_path, replacement, message):
    key = replacement.split(":")[0]
    front = "\n".join(replacement if line.startswith(key + ":") else line for line in FRONT.split("\n"))
    with pytest.raises(MarkdownError, match=message) as info:
        parse_markdown(write(tmp_path, "# 引言\n", front))
    assert info.value.line is not None


def test_citation_in_a_heading_is_rejected_at_the_citation_line(tmp_path):
    path = write(tmp_path, "# 引言\n\n## 方法[1]\n")
    with pytest.raises(MarkdownError, match="不能有引用") as info:
        parse_markdown(path)
    assert info.value.line == 10


@pytest.mark.parametrize("heading", ["## 数组 $a[1]$ 的用法", "## 函数 `arr[1]` 的说明", "## 方法 $x_{[2]}$"])
def test_brackets_inside_formulas_and_code_in_headings_are_not_citations(tmp_path, heading):
    parsed = parse_markdown(write(tmp_path, f"# 引言\n\n{heading}\n"))
    assert [b.role for b in parsed.blocks if b.index > 6] == ["heading_1", "heading_2"]


def test_a_citation_next_to_a_formula_in_a_heading_is_still_rejected(tmp_path):
    with pytest.raises(MarkdownError, match="不能有引用"):
        parse_markdown(write(tmp_path, "# 引言\n\n## 数组 $a$ 的用法[2]\n"))


def test_a_markdown_list_under_references_is_stripped_and_checked_like_lines(tmp_path):
    body = "# 参考文献\n\n- [1] 甲. 乙[J].\n- [2] 丙. 丁[M].\n- 戊. 己[D].\n"
    refs = [b for b in parse_markdown(write(tmp_path, body)).blocks if b.role == "reference_item"]
    assert [(b.number, "".join(t.content for t in b.tokens)) for b in refs] == [
        (1, "甲. 乙[J]."), (2, "丙. 丁[M]."), (0, "戊. 己[D].")
    ]  # no second "[1]" is left in the text
    with pytest.raises(MarkdownError, match=r"应为 \[2\]"):
        parse_markdown(write(tmp_path, "# 参考文献\n\n- [1] 甲.\n- [5] 乙.\n"))


@pytest.mark.parametrize("value", ["0", "false", '""', "{}"])
def test_falsy_lists_values_are_type_errors_not_an_empty_list(tmp_path, value):
    front = FRONT.replace("keywords_en: a; b", "keywords_en: a; b\nlists: " + value)
    with pytest.raises(MarkdownError, match="lists 要写成列表"):
        parse_markdown(write(tmp_path, "# 引言\n", front))


def test_empty_and_missing_lists_are_fine(tmp_path):
    for extra in ("lists: []", "lists:", ""):
        front = FRONT.replace("keywords_en: a; b", "keywords_en: a; b\n" + extra if extra else "keywords_en: a; b")
        assert parse_markdown(write(tmp_path, "# 引言\n", front)).lists == []


def test_abstract_whose_paragraph_lines_cannot_be_determined_is_an_error(tmp_path):
    front = FRONT.replace("abstract: 摘要内容。", 'abstract: "第一段\\n\\n第二段"')
    with pytest.raises(MarkdownError, match="没法确定每一段在第几行") as info:
        parse_markdown(write(tmp_path, "# 引言\n", front))
    assert info.value.line == 2  # the key's own line, so no index can collide with the next key


def test_symbols_heading_without_a_table_is_an_error(tmp_path):
    with pytest.raises(MarkdownError, match="必须有一张三列表格") as info:
        parse_markdown(write(tmp_path, "# 主要符号说明\n\n# 引言\n\n正文。\n"))
    assert info.value.line == 8
    with pytest.raises(MarkdownError, match="必须有一张三列表格"):
        parse_markdown(write(tmp_path, "# 引言\n\n正文。\n\n# 主要符号说明\n"))


def test_caption_tokens_keep_formulas_and_italics_without_the_markers(tmp_path, write_png):
    write_png(tmp_path / "a.png", 8, 8)
    body = (
        "# 引言\n\n![指标 *F* 与 $F_1$](a.png){#fig:a}\n\n"
        "Table: 数据 $x$ 的统计 {#tbl:t header=1}\n| a | b |\n|---|---|\n| 1 | 2 |\n"
    )
    blocks = parse_markdown(write(tmp_path, body)).blocks
    fig = next(b for b in blocks if b.role == "figure")
    assert [t.type for t in fig.tokens] == ["text", "em_open", "text", "em_close", "text", "math_inline"]
    cap = next(b for b in blocks if b.role == "table_caption")
    assert [(t.type, t.content) for t in cap.tokens] == [("text", "数据 "), ("math_inline", "x"), ("text", " 的统计")]
    assert cap.header_rows == 1 and cap.ident == "t"


def test_edited_list_items_are_renumbered(tmp_path):
    path = write(tmp_path, "# 引言\n\n- 甲\n- 乙\n\n丙段落\n\n丁段落\n")
    structure = analyze_markdown(path, tmp_path / "s.json")
    for block in structure.blocks:
        if block.text in ("丙段落", "丁段落"):
            block.role = "list_item"  # body -> list_item, directly after a real list
    kept = apply_structure(parse_markdown(path), structure)
    assert [(b.text, b.level, b.number) for b in kept if b.role == "list_item"] == [
        ("甲", 0, 1), ("乙", 0, 2), ("丙段落", 0, 3), ("丁段落", 0, 4),  # continues the list, never "(0)"
    ]
    # edited paragraphs far away from any list start at 1
    path = write(tmp_path, "# 引言\n\n甲段\n\n乙段\n\n## 节\n\n丙段\n")
    structure = analyze_markdown(path, tmp_path / "u.json")
    for block in structure.blocks:
        if block.text.endswith("段"):
            block.role = "list_item"
    kept = apply_structure(parse_markdown(path), structure)
    assert [(b.text, b.number) for b in kept if b.role == "list_item"] == [("甲段", 1), ("乙段", 2), ("丙段", 1)]


# ----- figure paths (percent-encoding, spaces) ---------------------------------------

@pytest.mark.parametrize("name,written", [
    ("中文.png", "中文.png"),
    ("中 文.png", "<中 文.png>"),
    ("图 片/a b.png", "<图 片/a b.png>"),
])
def test_figure_path_with_chinese_or_spaces_is_found(tmp_path, write_png, name, written):
    target = tmp_path / name
    target.parent.mkdir(parents=True, exist_ok=True)
    write_png(target, 8, 8)
    parsed = parse_markdown(write(tmp_path, f"# 引言\n\n![图题]({written}){{#fig:a}}\n"))
    fig = next(b for b in parsed.blocks if b.role == "figure")
    assert fig.src == target.resolve()


def test_missing_figure_error_shows_the_decoded_path(tmp_path):
    with pytest.raises(MarkdownError, match="找不到图片 中文.png") as exc:
        parse_markdown(write(tmp_path, "# 引言\n\n![图题](中文.png)\n"))
    assert exc.value.line == 10


def test_unbracketed_path_with_spaces_is_an_error_not_body_text(tmp_path, write_png):
    (tmp_path / "图 片").mkdir()
    write_png(tmp_path / "图 片" / "a.png", 8, 8)
    with pytest.raises(MarkdownError, match="路径含空格请用 <路径> 包起来") as exc:
        parse_markdown(write(tmp_path, "# 引言\n\n![图题](图 片/a.png){#fig:a}\n"))
    assert exc.value.line == 10


@pytest.mark.parametrize("body,line", [
    ("# 引言\n\n前一行\n文字 ![图题](图 片/a.png) 文字\n", 11),
    ("# 引言\n\nTable: 表 {#tbl:t}\n\n| a | b |\n|---|---|\n| ![图](图 片/a.png) | 2 |\n", 14),
    ("# 引言\n\n- 项 ![图](图 片/a.png)\n", 10),
])
def test_residual_image_syntax_is_reported_with_its_line(tmp_path, body, line):
    with pytest.raises(MarkdownError, match="路径含空格") as exc:
        parse_markdown(write(tmp_path, body))
    assert exc.value.line == line


# ----- "$" is a formula delimiter only without inner spaces -----------------------------

def test_dollar_amounts_are_not_formulas(tmp_path):
    parsed = parse_markdown(write(tmp_path, "# 引言\n\n成本从 $5 涨到 $10，约 $ x $ 元。\n"))
    body = next(b for b in parsed.blocks if b.role == "body")
    assert not [t for t in body.tokens if t.type == "math_inline"]
    assert "".join(t.content for t in body.tokens if t.type == "text") == "成本从 $5 涨到 $10，约 $ x $ 元。"


def test_dollar_formula_without_inner_spaces_still_works(tmp_path):
    parsed = parse_markdown(write(tmp_path, "# 引言\n\n令 $x_1$ 与 $\\alpha$ 为变量。\n"))
    body = next(b for b in parsed.blocks if b.role == "body")
    assert [t.content for t in body.tokens if t.type == "math_inline"] == ["x_1", "\\alpha"]


# ----- file encoding ---------------------------------------------------------------------

def test_utf8_bom_is_accepted(tmp_path):
    path = write(tmp_path, "# 引言\n\n正文。\n")
    path.write_bytes(b"\xef\xbb\xbf" + path.read_bytes())
    parsed = parse_markdown(path)
    assert any(b.role == "heading_1" for b in parsed.blocks)


def test_non_utf8_file_gives_a_chinese_error(tmp_path):
    path = tmp_path / "t.md"
    path.write_bytes(("---\nabstract: 摘要\n---\n\n# 引言\n").encode("gbk"))
    with pytest.raises(MarkdownError, match="文件不是 UTF-8 编码，请另存为 UTF-8"):
        parse_markdown(path)


# ----- list numbering after role edits (renumbered as one run of consecutive list items) --------

def _kept_after(tmp_path, body, edit):
    path = write(tmp_path, body)
    structure = analyze_markdown(path, tmp_path / "s.json")
    for block in structure.blocks:
        edit(block)
    return apply_structure(parse_markdown(path), structure)


def _numbers(kept):
    return [(b.text, b.level, b.number) for b in kept if b.role == "list_item"]


def test_body_turned_into_list_item_before_a_list_does_not_duplicate_numbers(tmp_path):
    def edit(block):
        if block.text == "前段":
            block.role = "list_item"
    kept = _kept_after(tmp_path, "# 引言\n\n前段\n\n- 甲\n- 乙\n", edit)
    assert _numbers(kept) == [("前段", 0, 1), ("甲", 0, 2), ("乙", 0, 3)]


def test_body_turned_into_list_item_between_lists_joins_one_run(tmp_path):
    def edit(block):
        if block.text == "中段":
            block.role = "list_item"
    kept = _kept_after(tmp_path, "# 引言\n\n- 甲\n\n中段\n\n1. 乙\n", edit)
    assert _numbers(kept) == [("甲", 0, 1), ("中段", 0, 2), ("乙", 0, 3)]


def test_discarded_first_item_does_not_take_a_number(tmp_path):
    def edit(block):
        if block.text == "甲":
            block.role = "discard"
    kept = _kept_after(tmp_path, "# 引言\n\n- 甲\n- 乙\n  - 乙一\n  - 乙二\n- 丙\n", edit)
    assert _numbers(kept) == [("乙", 0, 1), ("乙一", 1, 1), ("乙二", 1, 2), ("丙", 0, 2)]


def test_discarded_middle_item_leaves_no_gap(tmp_path):
    def edit(block):
        if block.text == "乙":
            block.role = "discard"
    kept = _kept_after(tmp_path, "# 引言\n\n- 甲\n- 乙\n- 丙\n", edit)
    assert _numbers(kept) == [("甲", 0, 1), ("丙", 0, 2)]


def test_list_items_after_ordinary_body_restart_at_one(tmp_path):
    def edit(block):
        if block.text == "后段":
            block.role = "list_item"
    kept = _kept_after(tmp_path, "# 引言\n\n- 甲\n- 乙\n\n正文。\n\n后段\n", edit)
    assert _numbers(kept) == [("甲", 0, 1), ("乙", 0, 2), ("后段", 0, 1)]


def test_a_second_paragraph_inside_an_item_does_not_restart_the_count(tmp_path):
    kept = _kept_after(tmp_path, "# 引言\n\n- 甲\n\n  甲的续段\n\n- 乙\n", lambda block: None)
    assert _numbers(kept) == [("甲", 0, 1), ("乙", 0, 2)]


# ----- malformed cross references stay out of the body -----------------------------------------

@pytest.mark.parametrize("body,line,bad", [
    ("# 引言\n\n见[@fig:]。\n", 10, "[@fig:]"),
    ("# 引言\n\n前一行\n见[@tbl:a b]。\n", 11, "[@tbl:a b]"),
    ("# 引言\n\n见[@fig:架构]。\n", 10, "[@fig:架构]"),
    ("# 引言\n\n见[@foo:a]。\n", 10, "[@foo:a]"),
    ("# 引言\n\n- 见[@eq:]\n", 10, "[@eq:]"),
    ("# 引言\n\nTable: 见[@fig:] {#tbl:t}\n\n| a |\n|---|\n| 1 |\n", 10, "[@fig:]"),
])
def test_malformed_cross_reference_is_an_error(tmp_path, body, line, bad):
    with pytest.raises(MarkdownError, match="交叉引用") as exc:
        parse_markdown(write(tmp_path, body))
    assert exc.value.line == line
    assert bad in exc.value.message


def test_well_formed_cross_references_are_still_fine(tmp_path, write_png):
    write_png(tmp_path / "a.png", 8, 8)
    parse_markdown(write(tmp_path, "# 引言\n\n![图](a.png){#fig:a_1}\n\n见[@fig:a_1]。\n"))


# ----- table rows must have as many cells as the header ----------------------------------------

@pytest.mark.parametrize("rows,line,found", [
    ("| a | b |\n|---|---|\n| 1 | 2 | 3 |\n", 14, 3),
    ("| a | b |\n|---|---|\n| 1 | 2 |\n| 3 | 4 | 5 | 6 |\n", 15, 4),
    ("| a | b |\n|---|---|\n| 1 |\n", 14, 1),
])
def test_table_row_with_a_different_cell_count_is_an_error(tmp_path, rows, line, found):
    body = f"# 引言\n\nTable: 表 {{#tbl:t}}\n\n{rows}"
    with pytest.raises(MarkdownError) as exc:
        parse_markdown(write(tmp_path, body))
    assert exc.value.line == line
    assert f"有 {found} 个单元格" in exc.value.message and "表头是 2 列" in exc.value.message


def test_escaped_pipes_do_not_count_as_cells(tmp_path):
    body = "# 引言\n\nTable: 表 {#tbl:t}\n\n| a | b |\n|---|---|\n| x \\| y | 2 |\n| 1 | 2 |\n"
    parsed = parse_markdown(write(tmp_path, body))
    assert len(next(b for b in parsed.blocks if b.role == "table").rows) == 3


def test_symbol_table_rows_are_checked_too(tmp_path):
    body = "# 主要符号说明\n\n| 符号 | 含义 | 单位 |\n|---|---|---|\n| a | 甲 | m | 多 |\n\n# 引言\n\n正文。\n"
    with pytest.raises(MarkdownError, match="有 4 个单元格") as exc:
        parse_markdown(write(tmp_path, body))
    assert exc.value.line == 12


# ----- accurate error messages -------------------------------------------------------------------

def test_non_ascii_figure_id_says_which_characters_are_allowed(tmp_path, write_png):
    write_png(tmp_path / "a.png", 8, 8)
    with pytest.raises(MarkdownError, match="id 只能用字母、数字、下划线、连字符") as exc:
        parse_markdown(write(tmp_path, "# 引言\n\n![图题](a.png){#fig:架构}\n"))
    assert exc.value.line == 10


def test_non_ascii_table_and_equation_ids_say_which_characters_are_allowed(tmp_path):
    table = "# 引言\n\nTable: 表 {#tbl:架构}\n\n| a |\n|---|\n| 1 |\n"
    with pytest.raises(MarkdownError, match="id 只能用字母、数字、下划线、连字符"):
        parse_markdown(write(tmp_path, table))
    with pytest.raises(MarkdownError, match="id 只能用字母、数字、下划线、连字符"):
        parse_markdown(write(tmp_path, "# 引言\n\n$$ x $$ {#eq:架构}\n"))


def test_missing_footnote_definition_names_only_the_label_and_line(tmp_path):
    long = "这是一段很长很长的正文，" * 6
    with pytest.raises(MarkdownError) as exc:
        parse_markdown(write(tmp_path, f"# 引言\n\n{long}脚注[^abc]在这里。\n"))
    assert exc.value.line == 10
    assert exc.value.message == "脚注标记 [^abc] 没有对应的脚注定义"
    assert long not in str(exc.value)


def test_figure_attributes_other_than_the_id_are_reported_as_unsupported(tmp_path, write_png):
    write_png(tmp_path / "a.png", 8, 8)
    for attrs in ("{#fig:a width=50%}", "{width=50%}"):
        with pytest.raises(MarkdownError, match="不支持的属性 width") as exc:
            parse_markdown(write(tmp_path, f"# 引言\n\n![图题](a.png){attrs}\n"))
        assert "单独成段" not in exc.value.message and exc.value.line == 10


@pytest.mark.parametrize("heading", ["3 种方法的比较", "5 个指标", "2 类样本"])
def test_a_number_and_a_measure_word_is_not_hand_numbering(tmp_path, heading):
    parsed = parse_markdown(write(tmp_path, f"# 引言\n\n## {heading}\n"))
    assert any(b.role == "heading_2" and b.text == heading for b in parsed.blocks)


@pytest.mark.parametrize("heading", ["1 引言", "1.1 背景", "2、方法", "3. 结果", "第二章 方法"])
def test_real_hand_numbering_is_still_rejected(tmp_path, heading):
    with pytest.raises(MarkdownError, match="不要手写编号"):
        parse_markdown(write(tmp_path, f"# 引言\n\n## {heading}\n"))
