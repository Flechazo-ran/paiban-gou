import pytest
from docx import Document
from docx.oxml.ns import qn

from thesis_format.layout.package import new_document, save_document
from thesis_format.layout.sections import SectionPlan, close_section
from thesis_format.layout.settings import apply_settings
from thesis_format.layout.styles import build_styles
from thesis_format.layout.xmlutil import el, new_paragraph, text_of, text_run
from thesis_format.profile import load_profile
from thesis_format.report import BuildWarning


@pytest.fixture(scope="module")
def profile():
    return load_profile("bigc")


def para(doc, text, style="ThesisBody"):
    p = new_paragraph(style)
    p.append(text_run(text))
    body = doc.element.body
    body.insert(len(body) - 1, p)  # before the body-level sectPr
    return p


def make(profile, warnings=None):
    doc = new_document()
    build_styles(doc, profile)
    apply_settings(doc, profile, footnotes=False)
    para(doc, "摘要内容")
    close_section(doc, SectionPlan("abstract", "摘要", "upperRoman", 1), profile, last=False, warnings=warnings)
    para(doc, "第一章内容")
    close_section(doc, SectionPlan("chapter", "绪论", "decimal", 1), profile, last=False, warnings=warnings)
    para(doc, "致谢内容")
    close_section(doc, SectionPlan("ack", "致谢", "decimal", None), profile, last=True, warnings=warnings)
    return doc


def test_three_sections_with_page_number_formats(profile, tmp_path):
    save_document(make(profile), tmp_path / "t.docx")
    doc = Document(tmp_path / "t.docx")
    assert len(doc.sections) == 3
    got = []
    for s in doc.sections:
        pg = s._sectPr.find(qn("w:pgNumType"))
        got.append((pg.get(qn("w:fmt")), pg.get(qn("w:start"))))
        assert s._sectPr.find(qn("w:type")).get(qn("w:val")) == "nextPage"
    assert got == [("upperRoman", "1"), ("decimal", "1"), ("decimal", None)]


def test_page_geometry(profile, tmp_path):
    save_document(make(profile), tmp_path / "t.docx")
    sect = Document(tmp_path / "t.docx").sections[0]._sectPr
    pg_sz, pg_mar = sect.find(qn("w:pgSz")), sect.find(qn("w:pgMar"))
    assert (pg_sz.get(qn("w:w")), pg_sz.get(qn("w:h"))) == ("11906", "16838")
    assert {k: pg_mar.get(qn(f"w:{k}")) for k in ("top", "bottom", "left", "right", "gutter", "header", "footer")} == {
        "top": "1701", "bottom": "1417", "left": "1417", "right": "1417",
        "gutter": "567", "header": "907", "footer": "850",
    }


def test_each_section_has_own_header_and_page_footer(profile, tmp_path):
    save_document(make(profile), tmp_path / "t.docx")
    doc = Document(tmp_path / "t.docx")
    rights = []
    for s in doc.sections:
        assert not s.header.is_linked_to_previous
        assert not s.footer.is_linked_to_previous
        p = s.header.paragraphs[0]
        assert p.style.style_id == "Header"
        assert p.text == "北京印刷学院硕士学位论文\t" + p.text.split("\t")[1]
        rights.append(p.text.split("\t")[1])
        assert "PAGE" in s.footer._element.xml
        assert s.footer.paragraphs[0].style.style_id == "Footer"
    assert rights == ["摘要", "绪论", "致谢"]
    assert len({s.header.part.partname for s in doc.sections}) == 3


def test_section_break_lives_in_the_last_paragraph_not_an_empty_one(profile, tmp_path):
    save_document(make(profile), tmp_path / "t.docx")
    doc = Document(tmp_path / "t.docx")
    texts = [p.text for p in doc.paragraphs]
    assert texts == ["摘要内容", "第一章内容", "致谢内容"]  # no empty paragraphs
    assert doc.paragraphs[0]._p.pPr.find(qn("w:sectPr")) is not None


def test_section_ending_with_a_table_gets_a_closing_paragraph(profile):
    doc = new_document()
    build_styles(doc, profile)
    para(doc, "x")
    body = doc.element.body
    body.insert(len(body) - 1, el("tbl"))
    close_section(doc, SectionPlan("symbols", "主要符号说明", "upperRoman", None), profile, last=False)
    tags = [c.tag.split("}")[1] for c in body]
    assert tags == ["p", "tbl", "p", "sectPr"]


def test_long_header_text_warns(profile):
    warnings: list[BuildWarning] = []
    doc = new_document()
    build_styles(doc, profile)
    para(doc, "x")
    close_section(doc, SectionPlan("chapter", "这是一个非常非常非常非常非常非常非常非常非常非常长的章名称啊啊啊", "decimal", 1), profile, last=True, warnings=warnings)
    assert [w.kind for w in warnings] == ["header"]


def test_an_empty_section_gets_its_own_paragraph_so_no_paragraph_carries_two_sect_prs(profile, tmp_path):
    doc = new_document()
    build_styles(doc, profile)
    para(doc, "内容")
    close_section(doc, SectionPlan("a", "甲", "decimal", 1), profile, last=False)
    close_section(doc, SectionPlan("b", "乙", "decimal", None), profile, last=False)  # nothing added in between
    close_section(doc, SectionPlan("c", "丙", "decimal", None), profile, last=True)
    paragraphs = doc.element.body.findall(qn("w:p"))
    assert [len(p.xpath("w:pPr/w:sectPr")) for p in paragraphs] == [1, 1]
    save_document(doc, tmp_path / "t.docx")
    assert [s.header.paragraphs[0].text.split("\t")[1] for s in Document(tmp_path / "t.docx").sections] == ["甲", "乙", "丙"]


def test_footer_is_a_complete_page_field_with_preserved_space(profile, tmp_path):
    save_document(make(profile), tmp_path / "t.docx")
    doc = Document(tmp_path / "t.docx")
    for section in doc.sections:
        (p,) = section.footer._element.findall(qn("w:p"))
        steps = []
        for run in p.findall(qn("w:r")):
            fld = run.find(qn("w:fldChar"))
            if fld is not None:
                steps.append(fld.get(qn("w:fldCharType")))
            elif run.find(qn("w:instrText")) is not None:
                instr = run.find(qn("w:instrText"))
                assert instr.get("{http://www.w3.org/XML/1998/namespace}space") == "preserve"
                steps.append("instr:" + instr.text.strip())
            else:
                steps.append("text:" + text_of(run))
        assert steps == ["begin", "instr:PAGE", "separate", "text:1", "end"]
        assert all(f.get(qn("w:dirty")) is None for f in p.xpath(".//w:fldChar"))  # PAGE updates by itself
        assert p.find(qn("w:pPr")).find(qn("w:ind")) is None
