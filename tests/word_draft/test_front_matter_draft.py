"""A Word draft that has its own filled cover keeps it (and its declaration) even when a template is given."""
from docx import Document

from paiban_gou.profile import load_profile
from test_front_matter import SHIPPED, make_template, texts


def test_the_draft_keeps_its_own_cover_and_declaration_before_the_template(tmp_path, make_draft, write_png):
    png = tmp_path / "logo.png"
    write_png(png, 20, 20)
    template = make_template(tmp_path / "模板.docx", png)
    draft = make_draft()
    doc = Document(str(draft))
    first = doc.paragraphs[0]
    for line in ("作者姓名：张三", "导师姓名：李四"):
        first.insert_paragraph_before(line)
    doc.save(str(draft))
    from paiban_gou.analyze.docx_analyzer import analyze_docx
    from paiban_gou.build.from_docx import build_from_docx

    analyze_docx(draft, tmp_path / "s.json")
    result = build_from_docx(tmp_path / "s.json", load_profile(SHIPPED), tmp_path / "o.docx", None, False,
                             template=template)
    front = texts(result.front_file)
    assert front[0] == "作者姓名：张三" and "学校代码：10015" not in front
    assert "作者姓名：张三" not in texts(tmp_path / "o.docx")
    assert any("初稿自己的" in w.message for w in result.warnings if w.kind == "cover")


def test_a_word_draft_gets_blank_pages_in_the_thesis_and_its_own_pages_in_the_file(tmp_path, make_draft):
    from paiban_gou.analyze.docx_analyzer import analyze_docx
    from paiban_gou.build.from_docx import build_from_docx
    from wording import says

    draft = make_draft()
    analyze_docx(draft, tmp_path / "s.json")
    result = build_from_docx(tmp_path / "s.json", load_profile(SHIPPED), tmp_path / "o.docx", None, False)
    assert result.front_file == tmp_path / "o_封面和声明.docx"  # the draft has its own cover and declaration
    assert says(result.reminders[0], "论文第 1 页是封面空白页", "最后一页是声明页空白页", "o_封面和声明.docx")
    first = Document(str(tmp_path / "o.docx")).sections[0]
    assert [p.text for p in first.header.paragraphs] == [""] and "PAGE" not in first.footer._element.xml
    assert not any("旧稿里的声明正文第一段" in t for t in texts(tmp_path / "o.docx"))  # the thesis keeps only a blank page
    assert any("旧稿里的声明正文第一段" in t for t in texts(result.front_file))
