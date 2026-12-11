"""A draft written like a journal paper (title, authors, units, fund, author notes, then "1 引言") and a draft without
a "摘要" title: no cover is made of the text, and the front matter is reported (analyze and build say the same)."""
import json

from docx import Document
from docx.shared import Pt

from paiban_gou.analyze.docx_analyzer import analyze_docx
from paiban_gou.build.front_matter import _text, locate
from paiban_gou.build.from_docx import build_from_docx
from paiban_gou.profile import load_profile
from test_front_matter import SHIPPED, make_template, texts
from wording import says

BODY = ("国家标准是规定统一技术要求的重要标准化文件，其中的技术指标是管理的基础数据。", "本文的作者按分类号整理了全部条款。")


def make_journal(path, *, chapter="1 引言", after=()):
    """Title, authors (digits raised), two unit lines, abstract in a line, keywords, class number, fund, notes, then text."""
    doc = Document()
    title = doc.add_paragraph().add_run("面向国家标准的结构感知技术指标抽取")
    title.bold, title.font.size = True, Pt(18)  # made like a title only by its font: the program guesses a heading
    authors = doc.add_paragraph("温耀然")
    authors.add_run("1").font.superscript = True
    authors.add_run("　柳晓菁")
    authors.add_run("2").font.superscript = True
    doc.add_paragraph("1. 北京印刷学院机电工程学院，北京市大兴区兴华大街二段1号，102600")
    doc.add_paragraph("2. 机械工业仪器仪表综合技术经济研究所，北京市西城区，100055")
    doc.add_paragraph("摘要：〖目的〗国家标准含多层条款，直接抽取技术指标易产生过拆。")
    doc.add_paragraph("[分类号] TP391.1")
    doc.add_paragraph("基金项目：国家重点研发计划项目（项目编号：2024YFF0617200）。")
    doc.add_paragraph("作者简介：温耀然，硕士研究生。E-mail：a@b.cn。")
    doc.add_paragraph(chapter, style="Heading 1")
    for line in BODY:
        doc.add_paragraph(line)
    for line in after:
        doc.add_paragraph(line)
    doc.save(str(path))
    return path


def make_plain(path, chapter="1 引言", before=()):
    doc = Document()
    for line in before:
        doc.add_paragraph(line)
    doc.add_paragraph(chapter, style="Heading 1")
    for line in BODY:
        doc.add_paragraph(line)
    doc.add_paragraph("Abstract")
    doc.add_paragraph("This paper studies standards.")
    doc.save(str(path))
    return path


def roles(structure):
    return [b.role for b in structure.blocks]


def test_a_draft_without_an_abstract_title_and_with_numbered_chapters_has_no_cover(tmp_path):
    draft = make_plain(tmp_path / "d.docx", before=("某某问题研究",))
    assert locate(draft, draft=True).cover == []
    structure = analyze_docx(draft, tmp_path / "s.json").structure
    assert roles(structure)[:4] == ["body", "heading_1", "body", "body"]  # an "Abstract" at the end is no cover end


def test_the_text_is_no_cover_even_when_two_cover_words_are_in_it(tmp_path):
    draft = make_plain(tmp_path / "d.docx")
    doc = Document(str(draft))
    doc.add_paragraph("参考文献")
    doc.add_paragraph("作者姓名和分类号写在正文里，也写在这里。")
    doc.save(str(draft))
    found = locate(draft, draft=True)
    assert found.cover == [] and found.cover_end is None


def test_a_journal_front_is_no_cover(tmp_path):
    draft = make_journal(tmp_path / "j.docx")
    assert locate(draft, draft=True).cover == []
    structure = analyze_docx(draft, tmp_path / "s.json").structure
    assert "discard" not in roles(structure)


def test_with_a_template_the_cover_is_the_templates(tmp_path, write_png):
    png = tmp_path / "logo.png"
    write_png(png, 20, 20)
    template = make_template(tmp_path / "模板.docx", png)
    draft = make_journal(tmp_path / "j.docx")
    analyze_docx(draft, tmp_path / "s.json")
    result = build_from_docx(tmp_path / "s.json", load_profile(SHIPPED), tmp_path / "o.docx", None, False, template=template)
    assert result.front_file is None  # the thesis is built on the template's file
    assert [t for t in texts(tmp_path / "o.docx") if t][0] == "学校代码：10015"
    assert not any("初稿自己的" in w.message for w in result.warnings)
    assert any("模板" in w.message for w in result.warnings if w.kind == "cover")


def test_without_a_template_there_is_no_cover_file(tmp_path):
    draft = make_journal(tmp_path / "j.docx")
    analyze_docx(draft, tmp_path / "s.json")
    result = build_from_docx(tmp_path / "s.json", load_profile(SHIPPED), tmp_path / "o.docx", None, False)
    assert result.front_file is None
    assert not any("初稿自己的" in w.message for w in result.warnings)


def test_a_thesis_cover_before_a_numbered_first_chapter_is_kept_and_analyze_agrees(tmp_path):
    lines = ("北京印刷学院", "硕士学位论文", "作者姓名：张三", "导师姓名：李四", "学科名称：计算机")
    draft = make_plain(tmp_path / "d.docx", chapter="1 绪论", before=lines)
    found = locate(draft, draft=True)
    assert [_text(b) for b in found.cover] == list(lines)
    structure = analyze_docx(draft, tmp_path / "s.json").structure
    assert roles(structure)[:6] == ["discard"] * 5 + ["heading_1"]


def test_a_thesis_cover_before_the_abstract_is_as_before(tmp_path):
    doc = Document()
    for line in ("北京印刷学院", "硕士学位论文", "作者姓名：张三", "导师姓名：李四"):
        doc.add_paragraph(line)
    doc.add_paragraph("摘要")
    doc.add_paragraph("摘要正文。")
    doc.add_paragraph("1 绪论", style="Heading 1")
    doc.save(str(tmp_path / "d.docx"))
    assert len(locate(tmp_path / "d.docx", draft=True).cover) == 4
    assert roles(analyze_docx(tmp_path / "d.docx", tmp_path / "s.json").structure)[:5] == ["discard"] * 5


def test_the_front_of_a_journal_stays_in_place_and_is_reported_by_analyze_and_build(tmp_path):
    draft = make_journal(tmp_path / "j.docx")
    analysis = analyze_docx(draft, tmp_path / "s.json")
    assert roles(analysis.structure)[:8] != ["discard"] * 8
    note = next(n for n in analysis.notices if "不像学位论文" in n)
    says(note, "第 1～8 个块", "作者", "单位", "基金项目", "discard", "重排")
    result = build_from_docx(tmp_path / "s.json", load_profile(SHIPPED), tmp_path / "o.docx", None, False)
    warning = next(w.message for w in result.warnings if w.kind == "journal")
    says(warning, "第 1～8 个块", "不像学位论文", "discard", "重排")
    assert any("基金项目" in t for t in texts(tmp_path / "o.docx"))  # nothing was thrown away


def test_blocks_marked_discard_are_no_longer_reported(tmp_path):
    draft = make_journal(tmp_path / "j.docx")
    analyze_docx(draft, tmp_path / "s.json")
    data = json.loads((tmp_path / "s.json").read_text(encoding="utf-8"))
    for block in data["blocks"][:8]:
        block["role"], block["confirmed"] = "discard", True
    (tmp_path / "s.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    result = build_from_docx(tmp_path / "s.json", load_profile(SHIPPED), tmp_path / "o.docx", None, False)
    assert not [w for w in result.warnings if w.kind == "journal"]


def test_a_thesis_draft_that_starts_with_a_numbered_chapter_gets_no_journal_notice(tmp_path):
    draft = make_plain(tmp_path / "d.docx", chapter="1 绪论")
    analysis = analyze_docx(draft, tmp_path / "s.json")
    assert not [n for n in analysis.notices if "不像学位论文" in n]
    result = build_from_docx(tmp_path / "s.json", load_profile(SHIPPED), tmp_path / "o.docx", None, False)
    assert not [w for w in result.warnings if w.kind == "journal"]


def test_one_kind_of_journal_mark_is_not_enough_to_report(tmp_path):
    draft = make_plain(tmp_path / "d.docx", chapter="1 绪论", before=("某某问题研究", "基金项目：某某项目。"))
    assert not [n for n in analyze_docx(draft, tmp_path / "s.json").notices if "不像学位论文" in n]
