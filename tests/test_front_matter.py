"""The cover and the declaration page taken from a Word file (build.front_matter): the school's template given with
--template, or the draft's own filled cover. The template here is made by the test: a cover with a picture, a table,
direct formatting, an instruction in parentheses and a section break inside it, then the abstract, and the
declaration at the end."""
import shutil
from pathlib import Path

import pytest
from docx import Document
from docx.enum.section import WD_SECTION
from docx.shared import Pt

from paiban_gou.analyze.markdown_analyzer import analyze_markdown
from paiban_gou.build.front_matter import _text, instructions, locate
from paiban_gou.build.from_markdown import build_from_markdown
from paiban_gou.check.report import ERROR, MANUAL
from paiban_gou.check.runner import run_check
from paiban_gou.cli import main
from paiban_gou.profile import load_profile

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
ROOT = Path(__file__).resolve().parents[1]
#: the shipped profile, whose declaration has placeholders (load_profile("bigc") is a copy with made-up wording)
SHIPPED = ROOT / "schools" / "bigc" / "profile.yaml"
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

def test_the_cover_of_the_template_is_the_first_section_without_header_or_page_number(built):
    out, result = built
    doc = Document(str(out))
    assert texts(out)[0] == "学校代码：10015"
    first = doc.sections[0]
    assert [p.text for p in first.header.paragraphs] == [""] and "PAGE" not in first.footer._element.xml
    assert result.plans[0].key == "cover" and not result.plans[0].show_number
    second_text = next(t for t in texts(out)[texts(out).index("English Title"):] if t)
    assert second_text == "English Title"  # the section break inside the cover became a page break
    assert sum(1 for b in doc.element.body if b.find(f"{W}pPr/{W}sectPr") is not None) == len(result.plans) - 1


def test_the_picture_and_the_styles_of_the_template_come_along(built):
    out, _ = built
    doc = Document(str(out))
    blip = next(doc.element.body.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}blip"))
    rid = blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
    assert doc.part.rels[rid].target_part.blob[:4] == b"\x89PNG"
    names = {s.get(W + "styleId"): s.find(W + "name").get(W + "val") for s in doc.styles.element.findall(W + "style")}
    first = doc.element.body.find(W + "p")
    sid = first.find(f"{W}pPr/{W}pStyle").get(W + "val")
    assert names[sid] == "模板·Normal"  # not the thesis's Normal
    normal = doc.styles.element.find(f'{W}style[@{W}styleId="{sid}"]')
    assert normal.find(f"{W}rPr/{W}sz").get(W + "val") == "21"  # the template's own 10.5 pt
    assert first.find(f".//{W}r/{W}rPr/{W}b") is not None  # its direct formatting is kept
    run = Document(str(out)).paragraphs[0].runs[0]
    assert run.font.size == Pt(14)


def test_the_declaration_comes_from_the_template_with_its_contents_entry(built):
    out, result = built
    all_texts = texts(out)
    assert WORDING in all_texts and not any("请从学校模板复制" in t for t in all_texts)
    title = next(p for p in Document(str(out)).element.body.iter(W + "p") if _text(p).strip() == "独创性声明")
    assert any("TC " in (t.text or "") for t in title.iter(W + "instrText"))
    assert not [w for w in result.warnings if "占位文字" in w.message]
    assert any(w.kind == "declaration" and "模板" in w.message for w in result.warnings)


def test_check_accepts_the_copied_cover_and_declaration(built):
    out, _ = built
    report = run_check(out, load_profile(SHIPPED))
    assert report.codes(ERROR) == [], report.markdown()


def test_the_instructions_of_the_template_are_taken_out_and_named(built):
    out, result = built
    all_texts = texts(out)
    assert "论文题目" in all_texts and not any("黑体一号加粗居中" in t for t in all_texts)
    note = next(w.message for w in result.warnings if w.kind == "cover")
    assert "已删掉模板的说明文字：（黑体一号加粗居中）" in note
    assert not [f for f in run_check(out, load_profile(SHIPPED)).of(MANUAL) if f.code == "manual.cover_instructions"]


def test_a_profile_with_the_users_own_wording_keeps_it(tmp_path, template, make_figures):
    """load_profile("bigc") of the tests has made-up wording, as a user's own declaration.yaml would."""
    shutil.copy(ROOT / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    analyze_markdown(tmp_path / "thesis.md", tmp_path / "structure.json")
    out = tmp_path / "out.docx"
    build_from_markdown(tmp_path / "structure.json", load_profile("bigc"), out, lists=[], template=template)
    assert WORDING not in texts(out) and texts(out)[0] == "学校代码：10015"  # the cover still comes from the template


def test_the_command_takes_the_template_and_refuses_a_doc_file(tmp_path, template, capsys):
    source = tmp_path / "t.md"
    source.write_text("---\nabstract: 摘要。\nkeywords: 甲；乙\nabstract_en: A.\nkeywords_en: a; b\n---\n\n# 引言\n\n正文。\n",
                      encoding="utf-8")
    assert main(["format", str(source), "--school", str(SHIPPED), "--template", str(template)]) in (0, 4)
    assert "封面从模板" in capsys.readouterr().err
    assert texts(tmp_path / "t_排版.docx")[0] == "学校代码：10015"
    old = tmp_path / "旧模板.doc"
    old.write_bytes(bytes.fromhex("D0CF11E0A1B11AE1") + b"\0" * 100)
    assert main(["format", str(source), "--school", str(SHIPPED), "--template", str(old), "-o", str(tmp_path / "x.docx")]) == 1
    assert "另存为 .docx" in capsys.readouterr().err
    assert main(["format", str(source), "--school", str(SHIPPED), "--template", str(tmp_path / "无.docx"),
                 "-o", str(tmp_path / "y.docx")]) == 1
    assert "找不到模板" in capsys.readouterr().err


def test_a_red_line_and_a_format_only_value_go_and_the_value_cell_keeps_its_format(built):
    out, _ = built
    all_texts = texts(out)
    assert not any("浅绿色" in t for t in all_texts) and not any("仿宋_GB2312" in t for t in all_texts)
    table = Document(str(out)).tables[0]
    assert table.cell(0, 0).text == "作者姓名：" and table.cell(0, 1).text == ""
    mark = table.cell(0, 1).paragraphs[0]._p.find(f"{W}pPr/{W}rPr")
    assert mark is not None and mark.find(W + "b") is not None  # what the user types there is bold, as the template's


def test_the_section_breaks_inside_the_cover_stay_and_the_cover_has_no_header_anywhere(built):
    out, result = built
    doc = Document(str(out))
    keys = [p.key for p in result.plans]
    assert keys[:2] == ["cover", "cover"]  # the template's cover has a section break inside
    for section in doc.sections[:2]:
        assert [p.text for p in section.header.paragraphs] == [""] and "PAGE" not in section.footer._element.xml
    assert texts(out).index("English Title") > texts(out).index("论文题目")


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
    assert result.problems == []
    built_doc = Document(str(out))
    cols = [s._sectPr.find(qn("w:cols")).get(qn("w:num")) for s in built_doc.sections[:2]]
    kinds = [s._sectPr.find(qn("w:type")) for s in built_doc.sections[:2]]
    assert cols == ["2", "1"] and kinds[1] is not None and kinds[1].get(qn("w:val")) == "continuous"
    assert [t for t in texts(out) if t][:3] == ["学校代码：10015", "密级：公开", "硕士学位论文"]
    cover = list(built_doc.element.body)[:4]
    assert not [br for b in cover for br in b.iter(f"{W}br") if br.get(f"{W}type") == "page"]  # no page break added
    errors = run_check(out, load_profile(SHIPPED)).codes(ERROR)
    assert [c for c in errors if c != "placeholder.left"] == []  # this template has no declaration: its placeholders


def test_the_layout_settings_of_the_template_come_along(tmp_path, template, make_figures):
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
    flags = {c.tag.split("}")[1] for c in Document(str(out)).settings.element.find(f"{W}compat")}
    assert {"ulTrailSpace", "balanceSingleByteDoubleByteWidth", "useFELayout"} <= flags
    mode = Document(str(out)).settings.element.find(f'{W}compat/{W}compatSetting[@{W}name="compatibilityMode"]')
    assert mode.get(W + "val") == "15"  # the copy's own mode stays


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


def test_copied_titles_are_not_in_the_contents_and_keep_their_absolute_indents():
    """The BIGC template's declaration titles have an outline level (the contents listed them besides the profile's
    one TC entry); WUST indents its title in characters, which the copy's Normal size would widen."""
    from docx.oxml import parse_xml

    from paiban_gou.build.front_matter import fix_units

    ns = f'xmlns:w="{W[1:-1]}"'
    p = parse_xml(f'<w:p {ns}><w:pPr><w:spacing w:before="0" w:beforeLines="50"/><w:ind w:left="1132" w:leftChars="534"'
                  f' w:firstLineChars="200"/><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>独创性声明</w:t></w:r></w:p>')
    fix_units(p)
    ind, spacing = p.find(f"{W}pPr/{W}ind"), p.find(f"{W}pPr/{W}spacing")
    assert ind.get(W + "leftChars") is None and ind.get(W + "left") == "1132"
    assert ind.get(W + "firstLineChars") == "200"  # no absolute value next to it: kept
    assert spacing.get(W + "beforeLines") is None and p.find(f"{W}pPr/{W}outlineLvl") is None


def test_the_character_grid_keeps_the_pitch_of_the_template():
    """pitch = Normal size + charSpace/4096: the WUST template has Normal 10.5 pt and charSpace 614; the copy's Normal
    is 12 pt, so charSpace becomes 614 - 1.5 * 4096."""
    from docx.oxml import parse_xml

    from paiban_gou.build.front_matter import compensate_grid

    sect = parse_xml(f'<w:sectPr xmlns:w="{W[1:-1]}"><w:docGrid w:type="linesAndChars" w:linePitch="312" w:charSpace="614"/></w:sectPr>')
    compensate_grid(sect, 10.5, 12)
    assert sect.find(f"{W}docGrid").get(W + "charSpace") == str(614 - 6144)
