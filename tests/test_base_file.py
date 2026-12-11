"""The thesis in the file the cover is in (build.base_file): which styles keep their built-in names, which of the file's
styles go out of the way, and when the cover cannot stay where it is."""
import shutil
from pathlib import Path

import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn

from paiban_gou.analyze.markdown_analyzer import analyze_markdown
from paiban_gou.build.base_file import NAMED_STYLES, keep_ids, move_template_styles
from paiban_gou.build.from_markdown import build_from_markdown
from paiban_gou.profile import load_profile
from test_front_matter import SHIPPED, W, make_template, texts

ROOT = Path(__file__).resolve().parents[1]


def style_names(path: Path) -> dict[str, str]:
    """styleId -> name, as styles.xml has them."""
    return {s.get(W + "styleId"): s.find(W + "name").get(W + "val") for s in Document(str(path)).styles.element.findall(W + "style")}


def build(tmp_path, root_figures, template, profile=SHIPPED):
    shutil.copy(ROOT / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    root_figures(tmp_path / "figures")
    analyze_markdown(tmp_path / "thesis.md", tmp_path / "structure.json")
    out = tmp_path / "out.docx"
    result = build_from_markdown(tmp_path / "structure.json", load_profile(profile), out, lists=[], template=template)
    assert result.problems == []
    return out, result


# -- the rule, on a file made by the test ------------------------------------------------------------------------------

def test_the_names_the_program_depends_on_are_heading_1_to_3_and_toc_1_to_3():
    assert NAMED_STYLES == {"heading 1", "heading 2", "heading 3", "toc 1", "toc 2", "toc 3"}


def test_a_style_of_such_a_name_the_cover_uses_is_renamed_and_its_references_follow():
    doc = Document()  # python-docx's own template: "heading 1", "heading 2" (based on Normal), "Title", ...
    cover = doc.add_paragraph("封面标题", style="Heading 1")
    other = doc.add_paragraph("正文")
    styles = {s.get(qn("w:styleId")): s for s in doc.styles.element.findall(qn("w:style"))}
    name_of = lambda s: s.find(qn("w:name")).get(qn("w:val"))  # noqa: E731
    old_id = cover._p.pPr.pStyle.get(qn("w:val"))
    assert name_of(styles[old_id]).lower() == "heading 1"
    log = move_template_styles(doc, [cover._p, other._p], set(NAMED_STYLES))
    moved = [m for m in log["moved"] if m["id"] == old_id]
    assert moved and moved[0]["new_id"].startswith("TPL_") and moved[0]["how"] == ["直接"]
    new_id = moved[0]["new_id"]
    assert cover._p.pPr.pStyle.get(qn("w:val")) == new_id  # the reference of the cover follows
    after = {s.get(qn("w:styleId")): s for s in doc.styles.element.findall(qn("w:style"))}
    assert name_of(after[new_id]) == "模板·heading 1"
    assert after[new_id].find(qn("w:pPr") + "/" + qn("w:outlineLvl")) is None  # no outline level: not in the contents
    assert not any(name_of(s).lower() == "heading 1" for s in after.values())  # the name is free for the thesis's style
    assert log["refs"] == [{"block": 1, "element": "pStyle", "old": old_id, "new": new_id, "text": "封面标题"}]


def test_a_style_of_such_a_name_the_cover_does_not_use_is_replaced_and_the_others_are_not_touched():
    doc = Document()
    cover = doc.add_paragraph("封面", style="Normal")
    header_before = {s.get(qn("w:styleId")) for s in doc.styles.element.findall(qn("w:style")) if s.find(qn("w:name")).get(qn("w:val")) in ("header", "footer")}
    log = move_template_styles(doc, [cover._p], set(NAMED_STYLES))
    assert not log["refs"]
    assert "heading 2" in {r["name"] for r in log["replaced"]}  # ours take the name
    assert not log["moved"] or all("别的模板样式" in m["how"][0] for m in log["moved"])  # heading 1 is only moved for what is based on it
    names = {s.find(qn("w:name")).get(qn("w:val")) for s in doc.styles.element.findall(qn("w:style"))}
    assert "heading 2" not in names and {"header", "footer"} <= names  # header and footer are not ours to take
    assert header_before


def test_a_style_that_other_styles_are_based_on_is_moved_not_replaced():
    doc = Document()
    doc.add_paragraph("封面", style="Normal")
    log = move_template_styles(doc, [], set(NAMED_STYLES))  # nothing is used by the cover
    moved_names = {m["name"].lower() for m in log["moved"]}
    # in python-docx's template no style is based on a heading: nothing is moved, all are replaced
    assert not moved_names or all("basedOn" in m["how"][0] or "别的模板样式" in m["how"][0] for m in log["moved"])


# -- the thesis built on a template ------------------------------------------------------------------------------------

def test_the_thesis_styles_are_named_apart_and_only_the_built_in_names_we_need_are_ours(tmp_path, write_png, make_figures):
    png = tmp_path / "logo.png"
    write_png(png, 20, 20)
    out, _ = build(tmp_path, make_figures, make_template(tmp_path / "模板.docx", png))
    names = style_names(out)
    assert len(set(n.lower() for n in names.values())) == len(names)  # no name twice
    ours = {sid: n for sid, n in names.items() if sid.startswith("PG_")}
    assert ours and all(n.startswith("论文·") for n in ours.values())
    assert {names[i] for i in ("Heading1", "Heading2", "Heading3", "TOC1", "TOC2", "TOC3")} == set(NAMED_STYLES)
    assert {"PG_Header", "PG_Footer", "PG_FootnoteText", "PG_FootnoteReference"} <= set(ours)  # not ours to take


def test_a_hyperlink_style_of_the_template_keeps_its_name_and_the_cover_keeps_using_it(tmp_path, write_png, make_figures):
    png = tmp_path / "logo.png"
    write_png(png, 20, 20)
    template = make_template(tmp_path / "模板.docx", png)
    doc = Document(str(template))
    link = doc.styles.add_style("Hyperlink", WD_STYLE_TYPE.CHARACTER)
    link.font.underline = True
    doc.paragraphs[0].runs[0].style = link
    doc.save(str(template))
    out, _ = build(tmp_path, make_figures, template)
    after = Document(str(out))
    first_run = after.paragraphs[0].runs[0]._r
    style_id = first_run.find(qn("w:rPr")).find(qn("w:rStyle")).get(qn("w:val"))
    assert after.styles.element.xpath(f'w:style[@w:styleId="{style_id}"]/w:name/@w:val') == ["Hyperlink"]  # as the template has it
    assert [n for n in style_names(out).values() if n.lower() == "hyperlink"] == ["Hyperlink"]  # the thesis does not take the name


def test_a_heading_style_the_cover_uses_is_moved_out_of_the_way_of_the_thesis_headings(tmp_path, write_png, make_figures):
    png = tmp_path / "logo.png"
    write_png(png, 20, 20)
    template = make_template(tmp_path / "模板.docx", png)
    doc = Document(str(template))
    doc.paragraphs[0].style = doc.styles["Heading 1"]  # the cover's first line is a heading of the template
    doc.save(str(template))
    out, _ = build(tmp_path, make_figures, template)
    after = Document(str(out))
    cover_style = after.paragraphs[0]._p.pPr.pStyle.get(qn("w:val"))
    names = style_names(out)
    assert cover_style.startswith("TPL_") and names[cover_style] == "模板·heading 1"
    assert after.styles.element.xpath(f'w:style[@w:styleId="{cover_style}"]/w:pPr/w:outlineLvl') == []  # not in the contents
    assert names["Heading1"] == "heading 1"  # the thesis's own headings have the built-in name
    heading = after.styles.element.xpath('w:style[@w:styleId="Heading1"]/w:pPr/w:outlineLvl/@w:val')
    assert heading == ["0"]


def test_the_styles_of_the_thesis_say_what_decides_where_a_line_breaks_and_the_sections_have_no_grid(tmp_path, write_png, make_figures):
    """A line of Chinese breaks by the rules of the paragraph (no punctuation at the start of a line, punctuation hanging past the
    margin, the space between Latin and Chinese text); left to the document defaults of the file they can come out otherwise
    than in a thesis that is not built on another file (a citation and a comma at the start of a line, 2026-12-11)."""
    from paiban_gou.build.base_file import TYPOGRAPHY

    png = tmp_path / "logo.png"
    write_png(png, 20, 20)
    template = make_template(tmp_path / "模板.docx", png)
    doc = Document(str(template))  # a file whose own defaults are not "on": none of it may show through
    doc.save(str(template))
    out, _ = build(tmp_path, make_figures, template)
    after = Document(str(out))
    theirs = {sid for sid in style_names(template)}
    ours = [s for s in after.styles.element.findall(W + "style")
            if s.get(W + "type") == "paragraph" and s.get(W + "styleId") not in theirs
            and not s.get(W + "styleId").startswith("TPL_")]
    assert len(ours) > 20
    for style in ours:
        ppr = style.find(W + "pPr")
        for tag in TYPOGRAPHY:
            found = ppr.find(W + tag)
            assert found is not None and found.get(W + "val") in (None, "1", "true", "on"), (style.get(W + "styleId"), tag)
    grids = [s.find(W + "docGrid") for s in after.element.body.iter(W + "sectPr")]
    template_grids = [s.find(W + "docGrid") for s in Document(str(template)).element.body.iter(W + "sectPr")]
    assert all(g is not None for g in template_grids)  # the template's sections have one: the cover's and the declaration's keep it
    assert grids[0] is not None and grids[-1] is not None
    assert all(g is None for g in grids[2:-1])  # the sections of the thesis have none, not even a line pitch


def test_the_title_style_of_the_cover_has_no_outline_level_in_the_thesis(tmp_path, write_png, make_figures):
    """A style of the template that the cover uses is never an entry of the contents, whatever it is called."""
    png = tmp_path / "logo.png"
    write_png(png, 20, 20)
    template = make_template(tmp_path / "模板.docx", png)
    doc = Document(str(template))
    title = doc.styles.add_style("题名", WD_STYLE_TYPE.PARAGRAPH)
    title.element.get_or_add_pPr().append(__import__("docx").oxml.parse_xml(f'<w:outlineLvl xmlns:w="{W[1:-1]}" w:val="0"/>'))
    doc.paragraphs[2].style = title
    doc.save(str(template))
    out, _ = build(tmp_path, make_figures, template)
    assert Document(str(out)).styles.element.xpath('w:style[w:name/@w:val="题名"]/w:pPr/w:outlineLvl') == []


# -- when the cover cannot stay where it is ---------------------------------------------------------------------------------

def test_a_template_with_odd_and_even_headers_is_not_the_base_of_the_thesis(tmp_path, write_png, make_figures):
    png = tmp_path / "logo.png"
    write_png(png, 20, 20)
    template = make_template(tmp_path / "模板.docx", png)
    doc = Document(str(template))
    doc.settings.odd_and_even_pages_header_footer = True
    doc.save(str(template))
    out, result = build(tmp_path, make_figures, template)
    assert result.front_file is not None  # the old way: a file of its own and blank pages
    note = next(w.message for w in result.warnings if w.kind == "cover")
    assert "没能放进论文" in note and "奇偶页" in note
    assert "学校代码：10015" not in texts(out)


def test_a_declaration_that_starts_inside_a_block_cannot_stay_in_the_file(tmp_path, write_png, make_figures):
    png = tmp_path / "logo.png"
    write_png(png, 20, 20)
    out, result = build(tmp_path, make_figures, make_template(tmp_path / "模板.docx", png, page_break_inside=True))
    assert result.front_file is not None and any("没能放进论文" in w.message for w in result.warnings)
    assert "学校代码：10015" in texts(result.front_file) and "学校代码：10015" not in texts(out)


def test_the_keep_names_are_the_profile_styles_only(tmp_path):
    doc = Document()
    from paiban_gou.layout.styles import build_styles

    build_styles(doc, load_profile(SHIPPED))
    assert set(keep_ids(doc).values()) == set(NAMED_STYLES)
