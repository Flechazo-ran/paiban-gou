"""Markdown path, default mode: a missing abstract, English abstract, conclusion, references or acknowledgement
gets its title, section and header with a red placeholder and a warning (the same rule as for the Word draft)."""
import pytest
from docx import Document
from docx.oxml.ns import qn

from paiban_gou.build.docx_package import verify_package
from paiban_gou.cli import main
from paiban_gou.errors import BuildError
from paiban_gou.placeholders import PLACEHOLDER_COLOR, PLACEHOLDERS
from wording import says

FULL_FRONT = """---
abstract: 摘要内容。
keywords: 甲；乙
abstract_en: Abstract text.
keywords_en: a; b
---
"""
BODY = "# 引言\n\n正文一。\n\n## 背景\n\n正文二。\n\n# 方法\n\n正文三。\n"
TAIL = "\n# 结论\n\n结论内容。\n\n# 参考文献\n\n[1] 张三. 综述[J]. 学报, 2020.\n\n# 致谢\n\n感谢导师。\n"


def paragraphs(path):
    return list(Document(str(path)).element.body.iterfind(qn("w:p")))


def style_of(p) -> str:
    style = p.find(qn("w:pPr") + "/" + qn("w:pStyle"))
    return style.get(qn("w:val")) if style is not None else ""


def text_of(p) -> str:
    return "".join(t.text or "" for t in p.iter(qn("w:t")))


def runs(p):
    out = []
    for r in p.iter(qn("w:r")):
        text = "".join(t.text or "" for t in r.iter(qn("w:t")))
        if text:
            color = r.find(qn("w:rPr") + "/" + qn("w:color"))
            out.append((text, color.get(qn("w:val")) if color is not None else None, r.find(qn("w:rPr") + "/" + qn("w:b")) is not None))
    return out


def after(path, title):
    ps = paragraphs(path)
    start = next(i for i, p in enumerate(ps) if style_of(p) == "Heading1" and text_of(p).strip() == title)
    out = []
    for p in ps[start + 1:]:
        if style_of(p) in ("Heading1", "DeclarationTitle", "TOCHeading"):
            break
        out.append(p)
    return out


def right_headers(path):
    texts = [s.header.paragraphs[0].text for s in Document(str(path)).sections]
    return [t.split("\t")[1] for t in texts if "\t" in t]  # the blank cover page has a header without a right part


def placeholder_warnings(result):
    return [w.message for w in result.warnings if w.kind == "placeholder"]


def test_a_complete_thesis_gets_no_placeholder(built_sample):
    _, _, result = built_sample
    assert result.placeholders == [] and placeholder_warnings(result) == []


def test_missing_abstracts_get_titles_placeholders_and_sections(md_file, build_md):
    path = md_file(BODY + TAIL, front="---\ntitle: x\n---\n")
    output, result = build_md(path)
    assert result.problems == [] and verify_package(output) == []
    assert result.placeholders == ["摘要", "ABSTRACT"]
    zh_warning, en_warning = placeholder_warnings(result)
    assert says(zh_warning, "缺少摘要", "红字占位", "补写") and says(en_warning, "缺少ABSTRACT", "红字占位", "补写")
    zh, en = after(output, "摘要"), after(output, "ABSTRACT")
    assert [(style_of(p), text_of(p)) for p in zh] == [("ThesisBody", PLACEHOLDERS["abstract"]),
                                                       ("ThesisKeywords", "关键词：" + PLACEHOLDERS["keywords"])]
    assert runs(zh[0]) == [(PLACEHOLDERS["abstract"], PLACEHOLDER_COLOR, False)]
    assert runs(zh[1]) == [("关键词：", None, True), (PLACEHOLDERS["keywords"], PLACEHOLDER_COLOR, False)]
    assert runs(en[1]) == [("KEYWORDS：", None, True), (PLACEHOLDERS["keywords_en"], PLACEHOLDER_COLOR, False)]
    assert [(style_of(p), text_of(p)) for p in en][0] == ("ThesisBody", PLACEHOLDERS["abstract_en"])
    assert right_headers(output)[:2] == ["摘要", "ABSTRACT"]


def test_a_missing_keywords_line_gets_only_the_keywords_placeholder(md_file, build_md):
    front = "---\nabstract: 摘要内容。\nabstract_en: Abstract text.\nkeywords_en: a; b\n---\n"
    output, result = build_md(md_file(BODY + TAIL, front=front))
    assert result.placeholders == ["摘要的关键词"]
    zh = after(output, "摘要")
    assert [text_of(p) for p in zh] == ["摘要内容。", "关键词：" + PLACEHOLDERS["keywords"]]
    assert runs(zh[1])[1] == (PLACEHOLDERS["keywords"], PLACEHOLDER_COLOR, False)


def test_a_missing_conclusion_is_the_last_numbered_chapter(md_file, build_md):
    tail = TAIL.replace("\n# 结论\n\n结论内容。\n", "")
    output, result = build_md(md_file(BODY + tail, front=FULL_FRONT))
    assert result.placeholders == ["结论"]
    warning, = placeholder_warnings(result)
    assert says(warning, "缺少结论", "红字占位", "补写")
    titles = [text_of(p) for p in paragraphs(output) if style_of(p) == "Heading1"]
    assert titles.index("第3章  结论") == titles.index("第2章  方法") + 1
    body = after(output, "第3章  结论")
    assert [(style_of(p), runs(p)) for p in body] == [("ThesisBody", [(PLACEHOLDERS["conclusion"], PLACEHOLDER_COLOR, False)])]
    assert right_headers(output)[-4:] == ["结论", "参考文献", "致谢", "独创性声明和学位论文授权使用声明"]
    assert result.problems == [] and verify_package(output) == []


@pytest.mark.parametrize("cut,title,key,style", [
    ("\n# 参考文献\n\n[1] 张三. 综述[J]. 学报, 2020.\n", "参考文献", "references", "ThesisReference1"),
    ("\n# 致谢\n\n感谢导师。\n", "致谢", "acknowledgement", "ThesisBody")])
def test_missing_references_and_acknowledgement_get_title_and_placeholder(md_file, build_md, cut, title, key, style):
    output, result = build_md(md_file(BODY + TAIL.replace(cut, ""), front=FULL_FRONT))
    assert result.placeholders == [title]
    assert [(style_of(p), runs(p)) for p in after(output, title)] == [(style, [(PLACEHOLDERS[key], PLACEHOLDER_COLOR, False)])]
    assert title in right_headers(output)
    assert result.problems == [] and verify_package(output) == []


def test_the_placeholder_sections_are_in_the_order_of_the_profile(md_file, build_md):
    output, result = build_md(md_file(BODY, front="---\ntitle: x\n---\n"))
    assert result.placeholders == ["摘要", "ABSTRACT", "结论", "参考文献", "致谢"]
    titles = [text_of(p) for p in paragraphs(output) if style_of(p) == "Heading1"]
    assert titles[:2] == ["摘要", "ABSTRACT"]
    assert titles[-3:] == ["第3章  结论", "参考文献", "致谢"]
    assert right_headers(output)[-4:] == ["结论", "参考文献", "致谢", "独创性声明和学位论文授权使用声明"]


def test_a_thesis_without_any_chapter_is_refused(md_file, build_md):
    with pytest.raises(BuildError, match="没有任何正文内容"):
        build_md(md_file("# 致谢\n\n感谢导师。\n", front=FULL_FRONT))


def test_the_cli_prints_the_summary_line(md_file, tmp_path, capsys):
    path = md_file(BODY + TAIL.replace("\n# 致谢\n\n感谢导师。\n", ""), front=FULL_FRONT.replace("abstract_en: Abstract text.\nkeywords_en: a; b\n", ""))
    assert main(["analyze", str(path), "-o", str(tmp_path / "s.json")]) == 0
    capsys.readouterr()
    assert main(["build", str(tmp_path / "s.json"), "--school", "bigc", "-o", str(tmp_path / "o.docx")]) == 0
    captured = capsys.readouterr()
    assert "补了占位：ABSTRACT、致谢，请补写后重新排版" in captured.out
    assert "警告 [placeholder] 缺少ABSTRACT" in captured.err
