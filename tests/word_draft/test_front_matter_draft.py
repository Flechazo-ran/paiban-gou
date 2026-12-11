"""A Word draft that has its own filled cover (and declaration) keeps them where they are: the thesis is built on the draft's
file (build.base_file). A template's declaration is used only when the draft has none, and it goes to a file of its own."""
from docx import Document

from paiban_gou.analyze.docx_analyzer import analyze_docx
from paiban_gou.build.from_docx import build_from_docx
from paiban_gou.profile import load_profile
from test_front_matter import SHIPPED, make_template, texts
from wording import says

DECLARATION = "旧稿里的声明正文第一段"


def with_cover_lines(draft):
    doc = Document(str(draft))
    first = doc.paragraphs[0]
    for line in ("作者姓名：张三", "导师姓名：李四"):
        first.insert_paragraph_before(line)
    doc.save(str(draft))
    return draft


def without_declaration(draft):
    """The compliant draft ends with the two declarations (five paragraphs): take them out."""
    doc = Document(str(draft))
    for p in doc.paragraphs[-5:]:
        p._p.getparent().remove(p._p)
    doc.save(str(draft))
    return draft


def build(tmp_path, draft, **kwargs):
    analyze_docx(draft, tmp_path / "s.json")
    return build_from_docx(tmp_path / "s.json", load_profile(SHIPPED), tmp_path / "o.docx", None, False, **kwargs)


def test_the_draft_keeps_its_own_cover_and_declaration_before_the_template(tmp_path, make_draft, write_png):
    png = tmp_path / "logo.png"
    write_png(png, 20, 20)
    template = make_template(tmp_path / "模板.docx", png)
    result = build(tmp_path, with_cover_lines(make_draft()), template=template)
    shown = [t for t in texts(tmp_path / "o.docx") if t]
    assert result.front_file is None and shown[0] == "作者姓名：张三" and "学校代码：10015" not in shown
    assert any(DECLARATION in t for t in shown) and shown[-1] == "旧稿里的授权声明正文。"  # the draft's declaration, at the end
    assert any("初稿自己的" in w.message for w in result.warnings if w.kind == "cover")


def test_a_word_draft_with_a_declaration_only_gets_blank_pages_in_the_thesis_and_its_declaration_in_the_file(tmp_path, make_draft):
    """The compliant draft's cover is no filled cover (one cover word): no cover to build the thesis on; its declaration is a
    file of its own, the blank pages stay."""
    result = build(tmp_path, make_draft())
    assert result.front_file == tmp_path / "o_封面和声明.docx"
    assert says(result.reminders[0], "论文第 1 页是封面空白页", "最后一页是声明页空白页", "o_封面和声明.docx")
    first = Document(str(tmp_path / "o.docx")).sections[0]
    assert [p.text for p in first.header.paragraphs] == [""] and "PAGE" not in first.footer._element.xml
    assert not any(DECLARATION in t for t in texts(tmp_path / "o.docx"))  # the thesis keeps only a blank page
    assert any(DECLARATION in t for t in texts(result.front_file))


def test_a_draft_with_a_filled_cover_has_its_own_pages_in_the_thesis(tmp_path, make_draft):
    result = build(tmp_path, with_cover_lines(make_draft()))
    assert result.front_file is None and not list(tmp_path.glob("*封面*"))
    assert says(result.reminders[0], "封面和声明页已经在论文里了", "初稿自己的")
    out = Document(str(tmp_path / "o.docx"))
    first = out.sections[0]
    assert [p.text for p in first.header.paragraphs] == [""] and "PAGE" not in first.footer._element.xml  # no header, no number
    assert "旧封面页眉" not in "".join(texts(tmp_path / "o.docx"))
    assert [t for t in texts(tmp_path / "o.docx") if t][:2] == ["作者姓名：张三", "导师姓名：李四"]


def test_a_declaration_from_the_template_cannot_join_the_cover_of_the_draft(tmp_path, make_draft, write_png):
    """The two files have default settings of their own: the declaration goes to a file of its own, the thesis keeps a blank page."""
    png = tmp_path / "logo.png"
    write_png(png, 20, 20)
    template = make_template(tmp_path / "模板.docx", png)
    result = build(tmp_path, without_declaration(with_cover_lines(make_draft())), template=template)
    out = tmp_path / "o.docx"
    assert result.front_file == tmp_path / "o_封面和声明.docx"
    assert texts(out)[0] == "作者姓名：张三" or [t for t in texts(out) if t][0] == "作者姓名：张三"
    assert "本人完全了解学校有关保留、使用学位论文的规定。" in texts(result.front_file) and "作者姓名：张三" not in texts(result.front_file)
    assert not any("本人完全了解" in t for t in texts(out))  # the thesis has only a blank page for it
    assert any("不在同一个文件" in w.message for w in result.warnings if w.kind == "cover")
    assert says(result.reminders[0], "封面已经在论文里了", "声明页空白页", "把声明页放进初稿，或者只给模板，就能合成一份")
