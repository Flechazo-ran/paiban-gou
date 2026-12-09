"""The WUST profile end to end: the sample thesis (Markdown) built and checked, and what check finds when the
output is spoiled in the ways this profile allows (a page number on the declaration, a header in the front matter,
a wrong header text, a keywords label in the size of the words)."""
import shutil
from pathlib import Path

import pytest
from docx import Document

from paiban_gou.analyze.markdown_analyzer import analyze_markdown
from paiban_gou.build.from_markdown import build_from_markdown
from paiban_gou.check.runner import run_check
from paiban_gou.layout.fields import complex_field
from paiban_gou.profile import load_profile

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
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
    assert plans[0] == ("cover", "upperRoman", None, False, False)  # the declaration: no header, no page number
    assert plans[1] == ("front", "upperRoman", 1, False, True)       # the abstract starts at I, without a header
    assert all(p[0] == "front" and p[2] is None and not p[3] for p in plans[2:4])
    assert plans[4] == ("body", "decimal", 1, True, True)
    doc = Document(str(path))
    assert [p.text for p in doc.sections[0].header.paragraphs] == [""]
    assert "PAGE" not in doc.sections[0].footer._element.xml
    body_header = doc.sections[4].header.paragraphs
    assert [p.text for p in body_header] == ["武汉科技大学硕士学位论文"]
    assert body_header[0].style.style_id == "Header"
    assert doc.sections[1].header.paragraphs[0].style.style_id != "Header"  # no border line in the front matter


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
    assert any(t.endswith("(2-1)") for t in texts)  # half-width brackets, as numbering.equation writes them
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
        p = doc.sections[0].footer.paragraphs[0]._p
        for run in complex_field("PAGE", "1"):
            p.append(run)
    assert "page.number_unwanted" in run_check(_spoiled(built, tmp_path, edit), PROFILE).codes()


def test_a_header_in_the_front_matter_is_an_error(built, tmp_path):
    def edit(doc):
        doc.sections[1].header.paragraphs[0].text = "武汉科技大学硕士学位论文"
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
