"""The cover and the declaration page taken from a Word file (build.front_matter): the school's template given with
--template, or the draft's own filled cover. The thesis is built on that file (build.base_file): its cover and
declaration stay where they are, as they are, and the thesis comes in between; a declaration that is in another file
goes to a file of its own, and the thesis keeps a blank page for it. The template here is made by the test: a cover
with a picture, a table, direct formatting, an instruction in parentheses and a section break inside it, then the
abstract, and the declaration at the end."""
import re
import shutil
from pathlib import Path

import pytest
from docx import Document
from docx.enum.section import WD_SECTION
from docx.shared import Pt

from paiban_gou.analyze.markdown_analyzer import analyze_markdown
from paiban_gou.build.front_matter import _text, blank_pages_of, front_file_name, front_file_of, instructions, locate
from paiban_gou.build.from_markdown import build_from_markdown
from paiban_gou.check.report import ERROR, MANUAL
from paiban_gou.check.runner import run_check
from paiban_gou.cli import main
from paiban_gou.profile import load_profile
from wording import says

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
ROOT = Path(__file__).resolve().parents[1]
#: the shipped profile, whose declaration has placeholders (load_profile("bigc") is a copy with made-up wording)
SHIPPED = ROOT / "schools" / "bigc" / "master" / "profile.yaml"
WORDING = "本人声明所呈交的学位论文是在导师指导下完成的。"


def make_template(path: Path, png: Path, *, page_break_inside: bool = False) -> Path:
    doc = Document()
    doc.styles["Normal"].font.size = Pt(10.5)
    first = doc.add_paragraph()
    run = first.add_run("学校代码：10015")
    run.bold, run.font.size = True, Pt(14)
    doc.add_paragraph().add_run().add_picture(str(png))
    doc.add_paragraph("论文题目（黑体一号加粗居中）")
    red = doc.add_paragraph().add_run("（论文封面为浅绿色）")
    red.font.color.rgb = __import__("docx").shared.RGBColor(0xFF, 0, 0)
    table = doc.add_table(rows=2, cols=2)
    for row, (label, value) in enumerate((("作者姓名：", "仿宋_GB2312三号加粗靠下居中"), ("导师姓名：", ""))):
        table.cell(row, 0).text, table.cell(row, 1).text = label, value
        table.cell(row, 1).paragraphs[0].runs[0].bold = True if value else None
    doc.add_section(WD_SECTION.NEW_PAGE)  # a section break inside the cover
    doc.add_paragraph("English Title")
    doc.add_paragraph("学科名称：        学位级别：硕士")
    doc.add_section(WD_SECTION.NEW_PAGE)
    doc.add_paragraph("摘要")
    doc.add_paragraph("模板的摘要说明。")
    doc.add_section(WD_SECTION.NEW_PAGE)
    if page_break_inside:
        p = doc.add_paragraph()
        p.add_run().add_break(__import__("docx").enum.text.WD_BREAK.PAGE)
        p.add_run("独创性声明")
    else:
        doc.add_paragraph("独创性声明")
    doc.add_paragraph(WORDING)
    doc.add_paragraph("学位论文作者签名：        签字日期：")
    doc.add_paragraph("学位论文授权使用声明")
    doc.add_paragraph("本人完全了解学校有关保留、使用学位论文的规定。")
    doc.save(str(path))
    return path


@pytest.fixture()
def template(tmp_path, write_png) -> Path:
    png = tmp_path / "logo.png"
    write_png(png, 60, 60)
    return make_template(tmp_path / "模板.docx", png)


@pytest.fixture()
def built(tmp_path, template, make_figures):
    work = tmp_path / "md"
    work.mkdir()
    shutil.copy(ROOT / "examples/bigc-sample/thesis.md", work / "thesis.md")
    make_figures(work / "figures")
    analyze_markdown(work / "thesis.md", work / "structure.json")
    out = work / "out.docx"
    result = build_from_markdown(work / "structure.json", load_profile(SHIPPED), out, lists=[], template=template)
    assert result.problems == []
    return out, result


def texts(path: Path) -> list[str]:
    return [_text(b).strip() for b in Document(str(path)).element.body if b.tag in (W + "p", W + "tbl")]


# -- finding the pages ------------------------------------------------------------------------------------------------

def test_the_template_cover_ends_at_the_abstract_and_the_declaration_runs_to_the_end(template):
    found = locate(template, draft=False)
    cover = [_text(b).strip() for b in found.cover]
    assert cover[0] == "学校代码：10015" and cover[-1].startswith("学科名称") and "摘要" not in cover
    assert any(b.tag == W + "tbl" for b in found.cover) and found.cover_setup is not None
    declaration = [_text(b).strip() for b in found.declaration]
    assert declaration[0] == "独创性声明" and declaration[-1].startswith("本人完全了解") and WORDING in declaration


def test_a_declaration_title_after_a_page_break_in_the_same_paragraph_starts_the_page(tmp_path, write_png):
    png = tmp_path / "logo.png"
    write_png(png, 20, 20)
    found = locate(make_template(tmp_path / "t.docx", png, page_break_inside=True), draft=False)
    assert _text(found.declaration[0]).strip() == "独创性声明"
    assert not list(found.declaration[0].iter(W + "br"))  # the break itself stays behind


def test_a_draft_whose_first_lines_are_only_a_title_has_no_cover(tmp_path):
    doc = Document()
    doc.add_paragraph("面向某某问题的研究")
    doc.add_paragraph("摘要")
    doc.add_paragraph("正文。")
    doc.save(str(tmp_path / "d.docx"))
    assert locate(tmp_path / "d.docx", draft=True).cover == []


def test_a_draft_with_a_filled_cover_keeps_it(tmp_path):
    doc = Document()
    for line in ("北京印刷学院", "硕士学位论文", "作者姓名：张三", "导师姓名：李四", "学科名称：计算机"):
        doc.add_paragraph(line)
    doc.add_paragraph("摘要")
    doc.save(str(tmp_path / "d.docx"))
    found = locate(tmp_path / "d.docx", draft=True)
    assert [_text(b) for b in found.cover][2] == "作者姓名：张三"


def test_the_instructions_of_a_template_are_found():
    assert instructions(["论文题目（黑体一号加粗居中）", "全日制/非全日制（二选一）", "（论文封面为浅绿色）", "作者：（张三）"]) == \
        ["（黑体一号加粗居中）", "（二选一）", "（论文封面为浅绿色）"]


# -- the formatted copy ------------------------------------------------------------------------------------------------

def test_the_cover_and_the_declaration_stay_in_the_thesis_and_there_is_no_file_of_their_own(built):
    """The thesis is built on the template's file: the cover first, the declaration last (as the template has them)."""
    out, result = built
    assert result.front_file is None and not list(out.parent.glob("*封面*"))
    shown = [t for t in texts(out) if t]
    assert shown[0] == "学校代码：10015" and shown[-1].startswith("本人完全了解")
    assert shown.index("独创性声明") > shown.index("学科名称：        学位级别：硕士")  # the cover, then the thesis, the declaration
    assert re.sub(r"\s+", "", shown[shown.index("学科名称：        学位级别：硕士") + 1]) == "摘要"  # the abstract right after the cover
    assert "模板的摘要说明。" not in shown  # the template's sample text is gone
    assert any("原样放进了论文" in w.message for w in result.warnings if w.kind == "cover")
    assert front_file_of(Document(str(out))) is None
    assert result.plans[0].key == "cover" and result.plans[0].header_right == ""


def test_the_picture_and_the_styles_of_the_template_stay_as_they_are_in_the_thesis(built):
    out, _ = built
    doc = Document(str(out))
    blip = next(doc.element.body.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}blip"))
    rid = blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
    assert doc.part.rels[rid].target_part.blob[:4] == b"\x89PNG"
    assert doc.styles["Normal"].font.size == Pt(10.5)  # the template's own Normal is the default style of the thesis file
    run = doc.paragraphs[0].runs[0]
    assert run.font.size == Pt(14) and run.bold  # its direct formatting is kept
    names = [s.get(W + "styleId") + "=" + s.find(W + "name").get(W + "val") for s in doc.styles.element.findall(W + "style")]
    assert "PG_ThesisBody=论文·论文正文" in names and "Heading1=heading 1" in names  # ours: named apart, and the built-in names we need
    assert [n for n in names if n.endswith("=Normal")] == ["Normal=Normal"] or len([n for n in names if n.endswith("=Normal")]) == 1
    body = doc.styles.element.xpath('w:style[@w:styleId="PG_ThesisBody"]')[0]
    assert body.find(W + "basedOn") is None and body.find(f"{W}pPr/{W}ind").get(W + "firstLineChars") is None  # written out in full


def test_the_declaration_of_the_template_is_in_the_thesis_and_there_is_no_blank_page(built):
    out, result = built
    assert WORDING in texts(out)
    assert blank_sections(out) == []  # no blank page is left
    doc = Document(str(out))
    assert len(tc_fields(out)) == 1  # the declaration has its one line of the contents (the profile has one): see the tests below
    assert not [w for w in result.warnings if "占位文字" in w.message]
    assert any(w.kind == "cover" and "声明页" in w.message and "模板" in w.message for w in result.warnings)
    assert says(result.reminders[0], "封面和声明页已经在论文里了", "模板.docx", "请在 WPS 里填上自己的信息", "没有页眉、不编页码")
    assert "右键" not in result.reminders[0] and "F9" not in result.reminders[0]  # how to update the contents is said once, at the end


def tc_fields(path: Path) -> list[str]:
    return [(t.text or "").strip() for t in Document(str(path)).element.body.iter(W + "instrText") if " TC " in " " + (t.text or "")]


def test_the_declaration_has_one_tc_field_and_the_title_is_not_touched(built, template):
    """The profile has a line of the contents for the declaration (北印: 独创性声明和学位论文授权使用声明): a hidden TC field at the
    start of the first paragraph of the declaration; the contents field collects it (TOC … \\f). Nothing else of the page changes."""
    from lxml import etree

    out, result = built
    entry = load_profile(SHIPPED).declaration_toc_entry
    assert tc_fields(out) == [f'TC "{entry}" \\l 1'] and entry
    toc = [(t.text or "").strip() for t in Document(str(out)).element.body.iter(W + "instrText") if "TOC" in (t.text or "")]
    assert any(i.startswith("TOC \\o") and "\\f" in i.split() for i in toc)
    got = next(p for p in Document(str(out)).element.body.iter(W + "p") if p.find(f".//{W}instrText") is not None and " TC " in " " + "".join(
        t.text or "" for t in p.iter(W + "instrText")))
    source = next(p for p in Document(str(template)).element.body.iter(W + "p") if _text(p).strip() == "独创性声明")
    assert _text(got) == _text(source) == "独创性声明"
    format_of = lambda p: None if p.find(W + "pPr") is None else etree.tostring(p.find(W + "pPr"), method="c14n")  # noqa: E731
    assert format_of(got) == format_of(source)  # its format
    runs = list(got.findall(W + "r"))
    assert len(runs) == 4 and all(r.find(f"{W}rPr/{W}vanish") is not None for r in runs[:3])  # begin, instruction, end: hidden
    assert [etree.tostring(r, method="c14n") for r in runs[3:]] == [etree.tostring(r, method="c14n") for r in source.findall(W + "r")]
    assert says(result.reminders[0], "声明页在目录里有一项", entry, "目录项域", "WPS 不认这个域")
    assert "请在最后一次更新目录之后，自己在目录里加上这一条" not in result.reminders[0].replace("请在最后一次更新目录之后自己加上", "")


def test_the_check_of_the_build_wants_the_tc_field(built):
    from paiban_gou.build.base_file import check_result

    out, _ = built
    entry = load_profile(SHIPPED).declaration_toc_entry
    assert check_result(out, entry) == []
    doc = Document(str(out))
    for t in list(doc.element.body.iter(W + "instrText")):
        if " TC " in " " + (t.text or ""):
            t.text = " XE "  # no TC field any more
    broken = out.with_name("broken.docx")
    doc.save(str(broken))
    assert check_result(broken, entry) == [f"声明页应该有一个目录项域「{entry}」，实际有 0 个"]


def test_check_accepts_the_cover_and_the_declaration_in_the_thesis(built):
    out, _ = built
    report = run_check(out, load_profile(SHIPPED))
    assert report.codes(ERROR) == [], report.markdown()
    assert "manual.blank_pages" not in report.codes(MANUAL)  # nothing is blank any more
    assert "manual.front_pages" in report.codes(MANUAL)  # the user has to put in the personal details


def test_the_instructions_of_the_template_are_taken_out_and_named(built):
    out, result = built
    front = texts(out)
    assert "论文题目" in front and not any("黑体一号加粗居中" in t for t in front)
    note = next(w.message for w in result.warnings if w.kind == "cover")
    assert says(note, "删掉", "说明文字", "（黑体一号加粗居中）")
    report = run_check(out, load_profile(SHIPPED))
    assert not [f for f in report.of(MANUAL) if f.code == "manual.cover_instructions"]
    assert "模板.docx" in next(f.message for f in report.of(MANUAL) if f.code == "manual.front_pages")


def test_a_profile_with_the_users_own_wording_keeps_it(tmp_path, template, make_figures):
    """load_profile("bigc") of the tests has made-up wording, as a user's own declaration.yaml would."""
    shutil.copy(ROOT / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    analyze_markdown(tmp_path / "thesis.md", tmp_path / "structure.json")
    out = tmp_path / "out.docx"
    result = build_from_markdown(tmp_path / "structure.json", load_profile("bigc"), out, lists=[], template=template)
    assert WORDING not in texts(out)  # the template's declaration is not used: the user's own wording is
    assert [t for t in texts(out) if t][0] == "学校代码：10015"  # the cover still comes from the template
    assert result.front_file is None


def test_the_command_takes_the_template_and_refuses_a_doc_file(tmp_path, template, capsys):
    source = tmp_path / "t.md"
    source.write_text("---\nabstract: 摘要。\nkeywords: 甲；乙\nabstract_en: A.\nkeywords_en: a; b\n---\n\n# 引言\n\n正文。\n",
                      encoding="utf-8")
    assert main(["format", str(source), "--school", str(SHIPPED), "--template", str(template)]) in (0, 4)
    captured = capsys.readouterr()
    assert "原样放进了论文" in captured.err
    assert "提醒：封面和声明页已经在论文里了" in captured.out
    assert not (tmp_path / "t_排版_封面和声明.docx").exists()
    assert [t for t in texts(tmp_path / "t_排版.docx") if t][0] == "学校代码：10015"
    old = tmp_path / "旧模板.doc"
    old.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"\0" * 100)
    assert main(["format", str(source), "--school", str(SHIPPED), "--template", str(old), "-o", str(tmp_path / "x.docx")]) == 1
    assert "另存为 .docx" in capsys.readouterr().err
    assert main(["format", str(source), "--school", str(SHIPPED), "--template", str(tmp_path / "无.docx"),
                 "-o", str(tmp_path / "y.docx")]) == 1
    assert "找不到模板" in capsys.readouterr().err


def test_a_red_line_and_a_format_only_value_go_and_the_value_cell_keeps_its_format(built):
    out, _ = built
    front = texts(out)
    assert not any("浅绿色" in t for t in front) and not any("仿宋_GB2312" in t for t in front)
    table = Document(str(out)).tables[0]
    assert table.cell(0, 0).text == "作者姓名：" and table.cell(0, 1).text == ""
    mark = table.cell(0, 1).paragraphs[0]._p.find(f"{W}pPr/{W}rPr")
    assert mark is not None and mark.find(W + "b") is not None  # what the user types there is bold, as the template's


def test_the_section_breaks_inside_the_cover_stay_and_the_cover_has_no_header_anywhere(built):
    out, _ = built
    doc = Document(str(out))
    for section in doc.sections[:2]:  # the template's cover has a section break inside: two sections
        assert [p.text for p in section.header.paragraphs] == [""] and "PAGE" not in section.footer._element.xml
    assert doc.sections[2].header.paragraphs[0].text != "" or "PAGE" in doc.sections[2].footer._element.xml  # the abstract has its own
    front = texts(out)
    assert front.index("English Title") > front.index("论文题目")


def test_two_columns_and_a_continuous_break_of_a_cover_are_kept(tmp_path, write_png, make_figures):
    """The BIGC template: 学校代码 and 密级 in two columns at the top, the cover continuing on the same page."""
    from docx.oxml.ns import qn

    png = tmp_path / "logo.png"
    write_png(png, 20, 20)
    doc = Document()
    doc.add_paragraph("学校代码：10015")
    doc.add_paragraph("密级：公开")
    first = doc.sections[0]._sectPr
    first.find(qn("w:cols")).set(qn("w:num"), "2")
    second = doc.add_section(WD_SECTION.CONTINUOUS)
    second._sectPr.find(qn("w:cols")).set(qn("w:num"), "1")
    doc.add_paragraph("硕士学位论文")
    doc.add_paragraph("作者姓名：")
    doc.add_paragraph("导师姓名：")
    doc.add_section(WD_SECTION.NEW_PAGE)
    doc.add_paragraph("摘要")
    template = tmp_path / "two.docx"
    doc.save(str(template))
    shutil.copy(ROOT / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    analyze_markdown(tmp_path / "thesis.md", tmp_path / "structure.json")
    out = tmp_path / "out.docx"
    result = build_from_markdown(tmp_path / "structure.json", load_profile(SHIPPED), out, lists=[], template=template)
    assert result.problems == [] and result.front_file is None
    sections = Document(str(out)).sections
    cols = [s._sectPr.find(qn("w:cols")).get(qn("w:num")) for s in sections[:2]]
    kinds = [s._sectPr.find(qn("w:type")) for s in sections[:2]]
    assert cols == ["2", "1"] and kinds[1] is not None and kinds[1].get(qn("w:val")) == "continuous"
    assert [t for t in texts(out) if t][:5] == ["学校代码：10015", "密级：公开", "硕士学位论文", "作者姓名：", "导师姓名："]
    errors = run_check(out, load_profile(SHIPPED)).codes(ERROR)
    assert [c for c in errors if c != "placeholder.left"] == []  # this template has no declaration: its placeholders


def test_the_layout_settings_of_the_template_are_the_settings_of_the_thesis(tmp_path, template, make_figures):
    from docx.oxml import parse_xml

    doc = Document(str(template))
    settings = doc.settings.element
    compat = settings.find(f"{W}compat")
    if compat is None:
        compat = parse_xml(f'<w:compat xmlns:w="{W[1:-1]}"/>')
        settings.append(compat)
    for flag in ("ulTrailSpace", "balanceSingleByteDoubleByteWidth"):
        compat.insert(0, parse_xml(f'<w:{flag} xmlns:w="{W[1:-1]}"/>'))
    doc.save(str(template))
    shutil.copy(ROOT / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    analyze_markdown(tmp_path / "thesis.md", tmp_path / "structure.json")
    out = tmp_path / "out.docx"
    build_from_markdown(tmp_path / "structure.json", load_profile(SHIPPED), out, lists=[], template=template)
    from lxml import etree

    ours, theirs = Document(str(out)).settings.element, Document(str(template)).settings.element
    for tag in ("compat", "defaultTabStop", "characterSpacingControl"):  # the file is the template's: its settings, as they are
        found, wanted = ours.find(W + tag), theirs.find(W + tag)
        assert (found is None) == (wanted is None)
        if wanted is not None:
            assert etree.tostring(found, method="c14n") == etree.tostring(wanted, method="c14n")
    flags = {c.tag.split("}")[1] for c in ours.find(f"{W}compat")}
    assert {"ulTrailSpace", "balanceSingleByteDoubleByteWidth"} <= flags
    a, b = (Document(str(p)).styles.element.find(W + "docDefaults") for p in (out, template))
    assert etree.tostring(a, method="c14n") == etree.tostring(b, method="c14n")  # so are its document defaults


def test_strip_instructions_keeps_the_text_around_them():
    from docx.oxml import parse_xml

    from paiban_gou.build.front_matter import strip_instructions

    ns = f'xmlns:w="{W[1:-1]}"'
    p = parse_xml(f'<w:p {ns}><w:r><w:t>June, 2022</w:t></w:r><w:r><w:t>（填写实际答辩时间）</w:t></w:r></w:p>')
    assert strip_instructions(p) == ["（填写实际答辩时间）"] and _text(p) == "June, 2022"
    p = parse_xml(f'<w:p {ns}><w:r><w:t>全日制/非全日制</w:t></w:r><w:r><w:rPr><w:color w:val="FF0000"/></w:rPr>'
                  f'<w:t>（二选</w:t></w:r><w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>一）</w:t></w:r></w:p>')
    assert strip_instructions(p) == ["（二选一）"] and _text(p) == "全日制/非全日制"
    p = parse_xml(f'<w:p {ns}><w:r><w:rPr><w:u w:val="thick"/></w:rPr><w:tab/></w:r><w:r><w:t>学号</w:t></w:r></w:p>')
    assert strip_instructions(p) == [] and p.find(f".//{W}tab") is not None


def test_copied_titles_are_not_in_the_contents():
    """The BIGC template's declaration titles have an outline level: the contents listed them besides the profile's
    one TC entry."""
    from docx.oxml import parse_xml

    from paiban_gou.build.front_matter import fix_units

    ns = f'xmlns:w="{W[1:-1]}"'
    p = parse_xml(f'<w:p {ns}><w:pPr><w:ind w:left="1132" w:leftChars="534"/><w:outlineLvl w:val="0"/></w:pPr>'
                  f'<w:r><w:t>独创性声明</w:t></w:r></w:p>')
    fix_units(p)
    assert p.find(f"{W}pPr/{W}outlineLvl") is None
    assert p.find(f"{W}pPr/{W}ind").get(W + "leftChars") == "534"  # the template's own units stay


def test_a_second_build_keeps_the_thesis_the_user_filled_in_in_the_work_folder(tmp_path, template):
    """The cover is in the thesis now: a build that writes over a thesis the user has filled in backs it up first."""
    source = tmp_path / "t.md"
    source.write_text("---\nabstract: 摘要。\nkeywords: 甲；乙\nabstract_en: A.\nkeywords_en: a; b\n---\n\n# 引言\n\n正文。\n",
                      encoding="utf-8")
    assert main(["format", str(source), "--school", str(SHIPPED), "--template", str(template)]) in (0, 4)
    out = tmp_path / "t_排版.docx"
    first = out.read_bytes()
    assert main(["format", str(source), "--school", str(SHIPPED), "--template", str(template)]) in (0, 4)
    backups = list((tmp_path / "t_排版过程").glob("*.docx"))
    assert [b.read_bytes() for b in backups] == [first]


# -- blank pages for what the user did not give, and the file of what the user gave --------------------------------

def build_md(tmp_path, root_figures, profile=SHIPPED, template=None, name="out.docx"):
    """The sample thesis built with ``profile`` (a path or a name) and maybe a template; returns (output, result)."""
    work = tmp_path / "w"
    work.mkdir(exist_ok=True)
    shutil.copy(ROOT / "examples/bigc-sample/thesis.md", work / "thesis.md")
    root_figures(work / "figures")
    analyze_markdown(work / "thesis.md", work / "structure.json")
    out = work / name
    result = build_from_markdown(work / "structure.json", load_profile(profile), out, lists=[], template=template)
    assert result.problems == []
    return out, result


def blank_sections(path: Path) -> list[int]:
    """The 1-based numbers of the sections of ``path`` that hold nothing: no text, table or picture."""
    doc = Document(str(path))
    found, section, text = [], 1, False
    for block in doc.element.body:
        if block.tag == W + "sectPr":
            continue
        text = text or bool(_text(block).strip()) or block.tag == W + "tbl" or block.find(f".//{W}drawing") is not None
        if block.tag == W + "p" and block.find(f"{W}pPr/{W}sectPr") is not None:
            if not text:
                found.append(section)
            section, text = section + 1, False
    if not text:
        found.append(section)
    return found


def test_page_count_is_one_plus_the_page_breaks():
    from docx.oxml import parse_xml

    from paiban_gou.build.front_matter import page_count

    ns = f'xmlns:w="{W[1:-1]}"'
    plain = parse_xml(f"<w:p {ns}><w:r><w:t>x</w:t></w:r></w:p>")
    broken = parse_xml(f'<w:p {ns}><w:r><w:br w:type="page"/></w:r></w:p>')
    before = parse_xml(f'<w:p {ns}><w:pPr><w:pageBreakBefore/></w:pPr></w:p>')
    off = parse_xml(f'<w:p {ns}><w:pPr><w:pageBreakBefore w:val="0"/></w:pPr></w:p>')
    section = parse_xml(f'<w:p {ns}><w:pPr><w:sectPr/></w:pPr></w:p>')
    continuous = parse_xml(f'<w:p {ns}><w:pPr><w:sectPr><w:type w:val="continuous"/></w:sectPr></w:pPr></w:p>')
    assert page_count([plain]) == 1 and page_count([plain, off, continuous]) == 1
    assert page_count([plain, broken, before, section]) == 4


def test_without_a_cover_and_a_declaration_the_thesis_has_two_blank_pages_and_no_file(tmp_path, make_figures):
    out, result = build_md(tmp_path, make_figures)
    assert result.front_file is None and not list(out.parent.glob("*封面*"))
    assert blank_sections(out) == [1, len(Document(str(out)).sections)]  # the cover first, the declaration last
    assert "学校代码" not in "".join(texts(out)) and "请从学校模板复制" not in "".join(texts(out))
    assert [(p.key, p.header_right, p.show_header, p.show_number) for p in result.plans[:1]] == [("cover", "", False, False)]
    assert not [w for w in result.warnings if w.kind in ("cover", "declaration")]
    assert says(result.reminders[0], "论文第 1 页是封面空白页", "最后一页是声明页空白页", "按 1 页留", "请用学校的封面和声明页替换", "更新目录")
    assert front_file_of(Document(str(out))) is None


def test_check_lists_the_blank_pages_and_reports_no_error_for_them(tmp_path, make_figures):
    out, result = build_md(tmp_path, make_figures)
    report = run_check(out, load_profile(SHIPPED))
    assert not [c for c in report.codes(ERROR) if c.startswith(("declaration.", "placeholder.", "page."))], report.markdown()
    assert [f.message for f in report.of(MANUAL) if f.code == "manual.blank_pages"] == result.reminders
    assert "manual.declaration_page" not in report.codes(MANUAL)  # no declaration to look at


def test_a_blank_page_the_user_has_filled_in_is_not_reminded_of_again(tmp_path, make_figures):
    out, _ = build_md(tmp_path, make_figures)
    doc = Document(str(out))
    doc.paragraphs[0].add_run("论文题目")  # the user typed the cover into the first page
    doc.save(str(out))
    message = next(f.message for f in run_check(out, load_profile(SHIPPED)).of(MANUAL) if f.code == "manual.blank_pages")
    assert "封面空白页" not in message and "声明页空白页" in message


def test_the_blank_cover_page_is_not_in_the_contents_and_the_declaration_has_no_entry(tmp_path, make_figures):
    out, _ = build_md(tmp_path, make_figures)
    doc = Document(str(out))
    assert not any("TC " in (t.text or "") for t in doc.element.body.iter(W + "instrText"))
    assert not [p for p in doc.paragraphs if p.style.style_id in ("Heading1", "TOCHeading") and not p.text.strip()]


def test_the_page_a_declaration_of_the_template_takes_is_counted_from_it(tmp_path, template, make_figures):
    doc = Document(str(template))
    last = next(p for p in doc.paragraphs if p.text == "学位论文授权使用声明")
    last.paragraph_format.page_break_before = True  # the second declaration starts a page of its own
    doc.save(str(template))
    out, result = build_md(tmp_path, make_figures, template=template)
    assert blank_sections(out) == []
    blank = blank_pages_of(Document(str(out)))
    assert blank.declaration == 2 and blank.counted and blank.placed == ["cover", "declaration"] and blank.at == "back"
    last_section = [b for b in Document(str(out)).element.body if b.tag == W + "p"][-2:]
    assert [p.find(f"{W}pPr/{W}pageBreakBefore") is not None for p in last_section] == [True, False]  # as the template has them


def test_a_profile_with_the_users_own_wording_leaves_a_blank_page_only_for_the_cover(tmp_path, make_figures):
    out, result = build_md(tmp_path, make_figures, profile="bigc")
    assert blank_sections(out) == [1]
    assert any("声明" in t for t in texts(out))  # the declaration is written into the thesis
    assert says(result.reminders[0], "论文第 1 页是封面空白页") and "声明页空白页" not in result.reminders[0]


def test_the_thesis_holds_the_blocks_of_the_source_exactly_the_cover_first_the_declaration_last(tmp_path, write_png, make_figures):
    """No instruction in this template, so nothing is taken out: every block is the source's, byte for byte."""
    from lxml import etree

    png = tmp_path / "logo.png"
    write_png(png, 20, 20)
    source = Document()
    source.add_paragraph("学校代码：10015")
    source.add_paragraph().add_run().add_picture(str(png))
    source.add_paragraph("作者姓名：")
    source.add_section(WD_SECTION.NEW_PAGE)
    source.add_paragraph("摘要")
    source.add_paragraph("模板的摘要说明。")
    source.add_section(WD_SECTION.NEW_PAGE)
    source.add_paragraph("独创性声明")
    source.add_paragraph(WORDING)
    source.add_paragraph("学位论文授权使用声明")
    source.add_paragraph("本人完全了解学校有关保留、使用学位论文的规定。")
    path = tmp_path / "plain.docx"
    source.save(str(path))
    out, result = build_md(tmp_path, make_figures, template=path)
    blocks = lambda p: [b for b in Document(str(p)).element.body if b.tag in (W + "p", W + "tbl")]  # noqa: E731
    canon = lambda b: etree.tostring(b, method="c14n")  # noqa: E731
    whole, got = blocks(path), blocks(out)
    assert [_text(b).strip() for b in whole[4:6]] == ["摘要", "模板的摘要说明。"]
    assert [canon(b) for b in got[:3]] == [canon(b) for b in whole[:3]]  # the cover, as it is
    holder = got[3]  # the paragraph that holds the cover's section break: only its header and footer are the thesis's
    assert _text(holder).strip() == "" and holder.find(f"{W}pPr/{W}sectPr") is not None
    for run in [r for r in got[-4].findall(W + "r") if r.find(f"{W}rPr/{W}vanish") is not None]:
        got[-4].remove(run)  # the first paragraph of the declaration has the hidden TC field of the contents: take it out
    assert [canon(b) for b in got[-4:]] == [canon(b) for b in whole[-4:]]  # the declaration, as it is
    assert "模板的摘要说明。" not in [_text(b).strip() for b in got]
    last = Document(str(out)).sections[-1]._sectPr.find(f"{W}type")
    assert last is None or last.get(W + "val") == "nextPage"  # the declaration starts a page of its own


def test_a_declaration_of_the_template_goes_after_the_cover_of_the_draft_in_the_file(tmp_path, template, write_png):
    """Without a base file that has both (blocked: the old way): the declaration is copied after the draft's cover."""
    from paiban_gou.build.front_matter import prepare, write_front_file

    draft = Document()
    for line in ("北京印刷学院", "硕士学位论文", "作者姓名：张三", "导师姓名：李四", "学科名称：计算机"):
        draft.add_paragraph(line)
    draft.add_paragraph("摘要")
    draft.save(str(tmp_path / "d.docx"))
    pages = prepare(template=template, draft=tmp_path / "d.docx")
    assert pages.cover[0] == "初稿" and pages.declaration[0] == "模板"
    removed, holds, _ = write_front_file(pages, tmp_path / "f.docx")
    front = [t for t in texts(tmp_path / "f.docx") if t]
    assert holds == ["cover", "declaration"] and front[:3] == ["北京印刷学院", "硕士学位论文", "作者姓名：张三"]
    assert front.index("独创性声明") > front.index("学科名称：计算机") and WORDING in front
    assert "学校代码：10015" not in front  # the template's own cover is not used


def test_a_declaration_right_after_the_cover_stays_where_the_template_has_it(tmp_path, make_figures):
    """The WUST way: the declaration follows the cover, in the same file and the same section: the thesis keeps them so."""
    from docx.enum.text import WD_BREAK

    doc = Document()
    doc.add_paragraph("学校代码：10488")
    doc.add_paragraph("作者姓名：")
    p = doc.add_paragraph()
    p.add_run().add_break(WD_BREAK.PAGE)
    p.add_run("研究生学位论文创新性声明")
    doc.add_paragraph(WORDING)
    doc.add_section(WD_SECTION.NEW_PAGE)
    doc.add_paragraph("摘要")
    template = tmp_path / "wust.docx"
    doc.save(str(template))
    out, result = build_md(tmp_path, make_figures, profile=ROOT / "schools" / "wust" / "master" / "profile.yaml", template=template)
    assert blank_sections(out) == [] and result.front_file is None
    assert tc_fields(out) == []  # the school's profile has no line of the contents for the declaration
    shown = [t for t in texts(out) if t]
    assert shown[:4] == ["学校代码：10488", "作者姓名：", "研究生学位论文创新性声明", WORDING]  # in one go, as the template has them
    assert re.sub(r"\s+", "", shown[4]) == "摘要"
    blank = blank_pages_of(Document(str(out)))
    assert blank.placed == ["cover", "declaration"] and blank.at == "front" and blank.merged == [1]
    assert says(result.reminders[0], "封面和声明页已经在论文里了", "没有页眉、不编页码", "学校的目录里要列出声明页的话")
    report = run_check(out, load_profile(ROOT / "schools" / "wust" / "master" / "profile.yaml"))
    assert not [c for c in report.codes(ERROR) if c.startswith(("declaration.", "page."))], report.markdown()


