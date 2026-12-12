"""The WUST profile.

The profile features it needs: multiple line spacing, a centred header, no header in the front matter, the declaration
right after the cover, numbered appendices with the title on their line, the size of the keywords label, the abstract's
own styles, a named font, a minimum table row height, half-width equation brackets.

End to end: the sample thesis (Markdown) built and checked, and what check finds when the output is spoiled in the ways
this profile allows (a page number on the declaration, a header in the front matter, a wrong header text, a keywords
label in the size of the words)."""
import shutil
from pathlib import Path

import pytest
import yaml
from docx import Document

from paiban_gou.analyze.markdown_analyzer import analyze_markdown
from paiban_gou.build.from_markdown import build_from_markdown
from paiban_gou.check.runner import run_check
from paiban_gou.layout.fields import complex_field
from paiban_gou.layout.package import new_document
from paiban_gou.layout.styles import build_styles
from paiban_gou.profile import LineMultiple, ProfileError, load_profile, schools_dir


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


@pytest.fixture(scope="module")
def wust():
    return load_profile("wust")


def _write_variant(tmp_path, edit) -> "Path":
    """A copy of the wust profile with ``edit(data)`` applied to its YAML."""
    src = schools_dir() / "wust" / "master"
    data = yaml.safe_load((src / "profile.yaml").read_text(encoding="utf-8"))
    edit(data)
    (tmp_path / "declaration.example.yaml").write_text((src / "declaration.example.yaml").read_text(encoding="utf-8"), encoding="utf-8")
    path = tmp_path / "profile.yaml"
    path.write_text(yaml.safe_dump(data, allow_unicode=True), encoding="utf-8")
    return path


def _error_of(tmp_path, edit) -> str:
    with pytest.raises(ProfileError) as info:
        load_profile(_write_variant(tmp_path, edit))
    return str(info.value)


# ----- the profile model -------------------------------------------------------------------------

def test_a_multiple_line_spacing_is_read_from_the_profile(wust):
    assert wust.styles["body"].line == LineMultiple(1.25) and wust.styles["body"].line.line == 300
    assert wust.styles["abstract_body"].line.line == 360


@pytest.mark.parametrize("value, message", [("6倍", "0.5～5 倍"), ("2字符", "字符")])
def test_a_wrong_line_spacing_is_reported(tmp_path, value, message):
    assert message in _error_of(tmp_path, lambda d: d["styles"]["body"].update(line=value))


def test_one_times_is_single_spacing(tmp_path):
    profile = load_profile(_write_variant(tmp_path, lambda d: d["styles"]["body"].update(line="1倍")))
    assert profile.styles["body"].line == "single"


@pytest.mark.parametrize("header, message", [
    ({"border": "0.75pt"}, "要写一个"),
    ({"left_text": "甲", "center_text": "乙", "right_tab": "150mm", "border": "0.75pt"}, "要写一个"),
    ({"left_text": "甲", "border": "0.75pt"}, "right_tab"),
    ({"center_text": "乙", "right_tab": "150mm", "border": "0.75pt"}, "不要写 right_tab"),
])
def test_the_header_has_one_of_two_layouts(tmp_path, header, message):
    assert message in _error_of(tmp_path, lambda d: d.update(header=header))


def test_the_declaration_in_front_has_to_come_first(tmp_path):
    def edit(d):
        d["front_order"] = ["abstract", "declaration", "abstract_en", "toc", "figures", "tables", "symbols"]
    assert "要排第一个" in _error_of(tmp_path, edit)


def test_the_declaration_stands_in_exactly_one_order(tmp_path):
    assert "现在是 2 次" in _error_of(tmp_path, lambda d: d["back_order"].append("declaration"))

    def none(d):
        d["front_order"].remove("declaration")
    assert "现在是 0 次" in _error_of(tmp_path, none)


def test_the_appendix_format_has_one_placeholder(tmp_path):
    assert "有且只有一个占位符" in _error_of(tmp_path, lambda d: d["numbering"].update(appendix="附录"))


def test_an_unknown_style_key_is_still_refused(tmp_path):
    assert "不认识的键" in _error_of(tmp_path, lambda d: d["styles"].update(abstract_xx=d["styles"]["body"]))


def test_appendix_labels_and_their_scope(wust):
    n = wust.numbering
    assert [n.appendix_label(i) for i in (1, 2)] == ["附录1", "附录2"]
    assert n.appendix_scope(2) == "B"  # the figures of 附录2 are 图B.1: chapter 2 has 图2.1
    lettered = n.model_copy(update={"appendix": "附录{letter}"})
    assert lettered.appendix_label(3) == "附录C"


def test_an_optional_style_falls_back(wust):
    bigc = load_profile("bigc")
    assert bigc.style_key("abstract_en_body") == "body"
    assert wust.style_key("abstract_en_body") == "abstract_en_body"
    without_en = wust.model_copy(update={"styles": {k: v for k, v in wust.styles.items() if k != "abstract_en_body"}})
    assert without_en.style_key("abstract_en_body") == "abstract_body"


# ----- the style sheet ---------------------------------------------------------------------------

def _style(doc, sid):
    return doc.styles.element.xpath(f'w:style[@w:styleId="{sid}"]')[0]


def test_the_style_sheet_writes_multiples_named_fonts_and_the_optional_styles(wust):
    doc = new_document()
    build_styles(doc, wust)
    spacing = _style(doc, "ThesisBody").find(f"{W}pPr/{W}spacing")
    assert (spacing.get(W + "line"), spacing.get(W + "lineRule")) == ("300", "auto")
    math = _style(doc, "ThesisBodyMath").find(f"{W}pPr/{W}spacing")  # a multiple grows by itself: no "at least"
    assert (math.get(W + "line"), math.get(W + "lineRule")) == ("300", "auto")
    assert _style(doc, "Header").find(f"{W}rPr/{W}rFonts").get(W + "eastAsia") == "楷体_GB2312"
    assert _style(doc, "Header").find(f"{W}rPr/{W}b") is not None
    assert _style(doc, "DeclarationTitle").find(f"{W}rPr/{W}rFonts").get(W + "eastAsia") == "华文中宋"
    en = _style(doc, "ThesisAbstractEnBody")
    assert en.find(f"{W}pPr/{W}ind").get(W + "firstLineChars") == "100"
    assert _style(doc, "ThesisAbstractBodyMath") is not None


def test_the_contents_indents_of_levels_2_and_3_are_the_templates_own_absolute_values(wust):
    """The written instructions give none; the template's styles.xml has toc 2 left=210 and toc 3 left=420 (10.5 pt and 21 pt)."""
    toc = {level: wust.styles[f"toc_{level}"] for level in (1, 2, 3)}
    assert toc[1].left_indent is None
    assert [toc[level].left_indent.twips() for level in (2, 3)] == [210, 420]
    assert not toc[2].left_indent.is_chars and not toc[3].left_indent.is_chars  # absolute, not in characters
    assert all(toc[level].size == 12 and toc[level].line.__class__ is LineMultiple and toc[level].line.line == 300 for level in (1, 2, 3))
    doc = new_document()
    build_styles(doc, wust)
    ind = {sid: _style(doc, sid).find(f"{W}pPr/{W}ind") for sid in ("TOC1", "TOC2", "TOC3")}
    assert ind["TOC1"] is None
    assert [(ind[sid].get(W + "left"), ind[sid].get(W + "leftChars")) for sid in ("TOC2", "TOC3")] == [("210", None), ("420", None)]


def test_bigc_keeps_the_contents_indents_of_the_written_rule():
    """北京印刷学院规范 4.5: 二级目录项左缩进 2 字符，三级 4 字符."""
    profile = load_profile("bigc")
    assert [(profile.styles[f"toc_{n}"].left_indent.value, profile.styles[f"toc_{n}"].left_indent.is_chars) for n in (2, 3)] == [(2, True), (4, True)]


def test_bigc_has_none_of_the_optional_styles():
    doc = new_document()
    build_styles(doc, load_profile("bigc"))
    assert not doc.styles.element.xpath('w:style[starts-with(@w:styleId, "ThesisAbstract")]')


# ----- the sample thesis built and checked -----------------------------------------------------------------

PROFILE = load_profile("wust")


@pytest.fixture(scope="module")
def built(tmp_path_factory, root, make_figures):
    work = tmp_path_factory.mktemp("wust")
    shutil.copy(root / "examples/bigc-sample/thesis.md", work / "thesis.md")
    make_figures(work / "figures")
    analyze_markdown(work / "thesis.md", work / "structure.json")
    result = build_from_markdown(work / "structure.json", PROFILE, work / "out.docx", lists=[])
    return work / "out.docx", result


def _paragraphs(path):
    return [p for p in Document(str(path)).paragraphs if p.text.strip()]


def spacer_pairs(path):
    """(text of the title after each empty title_spacer paragraph, whether the spacer is empty) in body order;
    and the titles of level 1 that have no spacer right above them."""
    paragraphs = Document(str(path)).paragraphs
    above, missing = [], []
    for n, p in enumerate(paragraphs):
        if p.style.style_id in ("Heading1", "TOCHeading") and p.text.strip() and not p.text.startswith("武汉科技大学"):
            previous = paragraphs[n - 1] if n else None
            if previous is not None and previous.style.style_id == "ThesisTitleSpacer" and not previous.text:
                above.append(p.text)
            else:
                missing.append(p.text)
    return above, missing


def _size(run) -> str:
    sz = run._r.find(f"{W}rPr/{W}sz")
    return sz.get(W + "val") if sz is not None else ""


def test_the_sections_cover_front_and_body(built):
    path, result = built
    assert result.problems == []
    plans = [(p.key, p.num_fmt, p.num_start, p.show_header, p.show_number) for p in result.plans]
    assert plans[0] == ("cover", "upperRoman", None, False, False)  # the blank cover page: no header, no page number
    assert plans[1] == ("cover", "upperRoman", None, False, False)  # the declaration: no header, no page number
    assert plans[2] == ("front", "upperRoman", 1, False, True)       # the abstract starts at I, without a header
    assert all(p[0] == "front" and p[2] is None and not p[3] for p in plans[3:5])
    assert plans[5] == ("body", "decimal", 1, True, True)
    doc = Document(str(path))
    for n in (0, 1):
        assert [p.text for p in doc.sections[n].header.paragraphs] == [""]
        assert "PAGE" not in doc.sections[n].footer._element.xml
    body_header = doc.sections[5].header.paragraphs
    assert [p.text for p in body_header] == ["武汉科技大学硕士学位论文"]
    assert body_header[0].style.style_id == "Header"
    assert doc.sections[2].header.paragraphs[0].style.style_id != "Header"  # no border line in the front matter


def test_the_declaration_comes_first_and_the_parts_follow_the_school_order(built):
    texts = [p.text for p in _paragraphs(built[0])]
    assert texts[:2] == ["武汉科技大学", "研究生学位论文创新性声明"]
    order = [t for t in texts if t in ("摘  要", "Abstract", "目  录", "第4章 结论与展望", "致 谢", "参考文献")]
    assert order == ["摘  要", "Abstract", "目  录", "第4章 结论与展望", "致 谢", "参考文献"]
    assert texts.index("附录1网络结构参数") > texts.index("参考文献")  # the appendix comes last


def test_numbers_captions_and_the_keywords_label(built):
    paragraphs = _paragraphs(built[0])
    texts = [p.text for p in paragraphs]
    assert "第1章 引言" in texts and "1.1 研究背景" in texts and "1.2.1 技术路线" in texts
    assert "图1.1 整体技术路线" in texts and "表3.1 数据集中各类缺陷的数量" in texts
    assert "表A.1 网络各层的主要参数" in texts  # appendix 1 numbers its tables A.1: chapter 1 has 表1.1
    # half-width brackets, as numbering.equation writes them; a numbered formula is in the table, its number in the last cell
    numbers = [row.cells[-1].text for t in Document(str(built[0])).tables for row in t.rows if len(row.cells) == 3]
    assert "(2-1)" in numbers
    keywords = next(p for p in paragraphs if p.text.startswith("关键词："))
    assert keywords.style.style_id == "ThesisKeywords"
    label, words = keywords.runs[0], keywords.runs[1]
    assert (label.text, _size(label), label.bold) == ("关键词：", "28", True)
    assert _size(words) == "" and not words.bold
    abstract = next(p for p in paragraphs if p.text.startswith("针对印刷品"))
    assert abstract.style.style_id == "ThesisAbstractBody"
    assert next(p for p in paragraphs if p.text.startswith("To reduce")).style.style_id == "ThesisAbstractEnBody"


def test_table_rows_have_the_minimum_height(built):
    doc = Document(str(built[0]))
    heights = {h.get(W + "val") + h.get(W + "hRule") for t in doc.tables for h in t._tbl.iter(W + "trHeight")}
    assert heights == {"454atLeast"}  # 0.8 cm


def test_the_built_sample_has_no_errors(built):
    report = run_check(built[0], PROFILE)
    assert report.errors == 0, report.markdown()
    codes = {f.code for f in report.findings}  # every level
    assert "declaration.extra" not in codes and "manual.header_wrap" not in codes


def _spoiled(built, tmp_path, edit) -> Path:
    doc = Document(str(built[0]))
    edit(doc)
    path = tmp_path / "spoiled.docx"
    doc.save(str(path))
    return path


def test_a_page_number_on_the_declaration_page_is_an_error(built, tmp_path):
    def edit(doc):
        p = doc.sections[1].footer.paragraphs[0]._p
        for run in complex_field("PAGE", "1"):
            p.append(run)
    assert "page.number_unwanted" in run_check(_spoiled(built, tmp_path, edit), PROFILE).codes()


def test_a_header_in_the_front_matter_is_an_error(built, tmp_path):
    def edit(doc):
        doc.sections[2].header.paragraphs[0].text = "武汉科技大学硕士学位论文"
    assert "page.header_unwanted" in run_check(_spoiled(built, tmp_path, edit), PROFILE).codes()


def test_a_wrong_centred_header_is_an_error(built, tmp_path):
    def edit(doc):
        doc.sections[5].header.paragraphs[0].runs[0].text = "武汉科技大学博士学位论文"
    assert "page.header_text" in run_check(_spoiled(built, tmp_path, edit), PROFILE).codes()


def test_a_keywords_label_in_the_size_of_the_words_is_an_error(built, tmp_path):
    def edit(doc):
        label = next(p for p in doc.paragraphs if p.text.startswith("关键词：")).runs[0]
        label.font.size = None
    report = run_check(_spoiled(built, tmp_path, edit), PROFILE)
    assert any(f.code == "format.size" and "标签" in f.message for f in report.findings), report.markdown()


def test_an_empty_xiaosi_line_stands_above_every_level_1_title(built):
    """"(空小四字体一行)": a real empty paragraph, since WPS drops the space before a title at the top of a page."""
    path, _ = built
    above, missing = spacer_pairs(path)
    assert missing == [] and above[:3] == ["摘  要", "Abstract", "目  录"] and "参考文献" in above and "致 谢" in above
    spacer = Document(str(path)).styles["标题前空行"]
    assert spacer.font.size.pt == 12 and spacer.paragraph_format.keep_with_next
    heading = Document(str(path)).styles["heading 1"]
    assert not heading.paragraph_format.space_before  # the blank line is the spacer, not space before the title
    texts = [p.text for p in _paragraphs(path)]
    assert all(p.text == "" for p in Document(str(path)).paragraphs if p.style.style_id == "ThesisTitleSpacer")
    assert texts[:2] == ["武汉科技大学", "研究生学位论文创新性声明"]  # no spacer on the declaration page


def test_a_profile_without_title_spacer_writes_none(root, tmp_path, make_figures):
    shutil.copy(root / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    analyze_markdown(tmp_path / "thesis.md", tmp_path / "structure.json")
    result = build_from_markdown(tmp_path / "structure.json", load_profile("bigc"), tmp_path / "bigc.docx", lists=[])
    assert result.problems == [] and "ThesisTitleSpacer" not in Document(str(tmp_path / "bigc.docx")).element.xml


def test_the_rows_of_a_table_keep_together_except_the_last(built):
    """A short table is moved to the next page whole instead of split across two (seen in WPS, 2026-12-09)."""
    for table in Document(str(built[0])).tables:
        rows = table._tbl.findall(f"{W}tr")
        keeps = [all(p.find(f"{W}pPr/{W}keepNext") is not None for p in row.iter(f"{W}p")) for row in rows]
        assert keeps[:-1] == [True] * (len(rows) - 1) and not any(
            p.find(f"{W}pPr/{W}keepNext") is not None for p in rows[-1].iter(f"{W}p"))
