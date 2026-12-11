"""The contents and the figure and table lists: their fields, and a long contents built through the command line."""
import importlib.util

import pytest
from docx import Document
from docx.oxml.ns import qn

from paiban_gou.cli import main
from paiban_gou.layout.package import new_document
from paiban_gou.layout.xmlutil import text_of
from paiban_gou.layout.toc import add_list, add_toc, list_instruction, main_toc_instruction
from paiban_gou.profile import load_profile


@pytest.fixture(scope="module")
def profile():
    return load_profile("bigc")


def field_parts(p):
    kinds = []
    for run in p.findall(qn("w:r")):
        fld = run.find(qn("w:fldChar"))
        if fld is not None:
            kinds.append(fld.get(qn("w:fldCharType")))
        elif run.find(qn("w:instrText")) is not None:
            kinds.append("instr:" + run.find(qn("w:instrText")).text.strip())
        else:
            kinds.append("text:" + "".join(t.text for t in run.findall(qn("w:t"))))
    return kinds


def test_main_toc_is_a_complete_field(profile):
    doc = new_document()
    add_toc(doc, profile)
    title, first, last = doc.element.body.findall(qn("w:p"))
    assert title.xpath("string(w:pPr/w:pStyle/@w:val)") == "TOCHeading"
    assert text_of(title) == "目录"
    assert field_parts(first) == [
        "begin",
        'instr:TOC \\o "1-3" \\h \\z \\u \\f',
        "separate",
        "text:请右键更新域以生成目录",
    ]
    assert field_parts(last) == ["end"]  # the closing paragraph, like Word's own TOC


def test_figure_and_table_lists_use_style_name_switch(profile):
    assert list_instruction(profile, "figures") == 'TOC \\h \\z \\t "图题,1"'
    assert list_instruction(profile, "tables") == 'TOC \\h \\z \\t "表题,1"'
    # \f lets the TOC collect the declaration page's TC field
    assert main_toc_instruction(profile) == 'TOC \\o "1-3" \\h \\z \\u \\f'


def test_list_title_is_heading_1_so_it_is_listed_in_the_toc(profile):
    doc = new_document()
    add_list(doc, profile, "figures")
    title, first, last = doc.element.body.findall(qn("w:p"))
    assert title.xpath("string(w:pPr/w:pStyle/@w:val)") == "Heading1"
    assert text_of(title) == "图清单"
    assert field_parts(first)[1] == 'instr:TOC \\h \\z \\t "图题,1"'


def test_toc_and_list_fields_are_marked_dirty_so_they_update_when_opened(profile):
    doc = new_document()
    add_toc(doc, profile)
    add_list(doc, profile, "tables")
    begins = doc.element.body.xpath('.//w:fldChar[@w:fldCharType="begin"]')
    assert [b.get(qn("w:dirty")) for b in begins] == ["true", "true"]
    ends = doc.element.body.xpath('.//w:fldChar[@w:fldCharType="end"]')
    assert [e.get(qn("w:dirty")) for e in ends] == [None, None]


def test_table_list_uses_the_table_caption_style_name(profile):
    doc = new_document()
    add_list(doc, profile, "tables")
    title, first, last = doc.element.body.findall(qn("w:p"))
    assert text_of(title) == "表清单"
    assert title.xpath("string(w:pPr/w:pStyle/@w:val)") == "Heading1"
    assert field_parts(first) == ['begin', 'instr:TOC \\h \\z \\t "表题,1"', "separate", "text:请右键更新域以生成清单"]
    assert field_parts(last) == ["end"]


def test_tc_entry_with_a_double_quote_is_rejected():
    from paiban_gou.layout.fields import tc_field

    with pytest.raises(ValueError, match="TC 条目不能含双引号"):
        tc_field('含"引号"的标题', 1)
    assert tc_field("普通标题", 1)


# ----- a long contents through the command line ------------------------------------------------------------

def load(root):
    spec = importlib.util.spec_from_file_location("make_long_toc", root / "examples/bigc-sample/make_long_toc.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_long_toc_sample_builds_and_has_many_toc_entries(root, tmp_path, capsys, make_figures):
    md = tmp_path / "long-toc.md"
    md.write_text(load(root).make(), encoding="utf-8")
    make_figures(tmp_path / "figures")  # the sample refers to figures/fig-system.png
    assert main(["analyze", str(md), "-o", str(tmp_path / "s.json")]) == 0
    assert main(["build", str(tmp_path / "s.json"), "--school", "bigc", "-o", str(tmp_path / "o.docx")]) == 0
    assert "自检通过" in capsys.readouterr().out
    doc = Document(str(tmp_path / "o.docx"))
    headings = [p for p in doc.paragraphs if p.style.style_id in ("Heading1", "Heading2", "Heading3")]
    # 8 + 32 + 64 numbered headings, plus abstract, ABSTRACT, figure list, table list, references,
    # acknowledgement: the sample has one figure and one table so that both lists are built.
    # The sample has no conclusion: its heading is a placeholder (default mode), so one more
    assert len(headings) == 104 + 6 + 1
    # at 20 pt per entry about 34 fit on a page: the TOC runs over three pages
    assert len(headings) / 34 > 2
    assert len(doc.sections) == 1 + 2 + 1 + 2 + 8 + 1 + 2 + 1  # blank cover, abstracts, TOC, two lists, chapters, conclusion placeholder, refs+ack, declaration
