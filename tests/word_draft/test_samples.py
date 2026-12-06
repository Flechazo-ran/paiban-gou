"""The generated drafts really contain what the other tests rely on."""
import zipfile

import pytest
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx_samples import PROBLEMS, make_compliant_draft
from lxml import etree


def part(path, name):
    with zipfile.ZipFile(path) as z:
        return z.read(name).decode("utf-8")


def test_the_compliant_draft_has_every_feature_a_real_messy_draft_has(make_draft):
    path = make_draft()
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
    assert {"word/comments.xml", "word/footnotes.xml", "word/embeddings/oleObject1.bin", "word/media/image1.png",
            "word/theme/theme1.xml", "word/stylesWithEffects.xml", "word/drawings/vmlDrawing1.vml", "customXml/item1.xml",
            "word/header1.xml", "word/header2.xml", "word/footer1.xml", "word/footer2.xml"} <= names
    doc = Document(str(path))
    assert len(doc.sections) == 2 and len(doc.tables) == 1
    xml = part(path, "word/document.xml")
    for marker in ('w:asciiTheme="majorHAnsi"', 'w:line="360"', "<w:hyperlink", "<m:oMath>", "<w:object", "<w:numPr>", "w:vMerge", "w:gridSpan",
                   "TOC \\o", "PAGEREF", "<w:commentReference", "<w:footnoteReference", "<w:drawing>", 'w:br w:type="page"',
                   '<w:bookmarkStart w:id="11" w:name="_Toc1"/>'):
        assert marker in xml, marker
    assert xml.count("<m:oMath>") == 3 and "w:ins " not in xml and "w:del " not in xml


def test_the_compliant_draft_has_no_tracked_changes_and_an_inline_picture(make_draft):
    path = make_draft()
    xml = part(path, "word/document.xml")
    assert "<wp:inline" in xml and "<wp:anchor" not in xml and "txbxContent" not in xml


def test_the_vml_part_is_related_but_nothing_in_the_body_uses_it(make_draft):
    """Not an orphan: it is reachable through a relationship, so it must survive; the body has no reference to it."""
    path = make_draft()
    rels = part(path, "word/_rels/document.xml.rels")
    assert 'Target="drawings/vmlDrawing1.vml"' in rels and "vmlDrawing1" not in part(path, "word/document.xml")


def test_a_part_without_any_relationship_is_not_written_at_all(tmp_path):
    doc = Document()
    Part(PackURI("/word/orphan.bin"), "application/octet-stream", b"x", doc.part.package)
    doc.save(str(tmp_path / "o.docx"))
    assert "word/orphan.bin" not in zipfile.ZipFile(tmp_path / "o.docx").namelist()
    doc = Document()
    related = Part(PackURI("/word/related.bin"), "application/octet-stream", b"x", doc.part.package)
    doc.part.relate_to(related, RT.OLE_OBJECT)
    doc.save(str(tmp_path / "r.docx"))
    assert "word/related.bin" in zipfile.ZipFile(tmp_path / "r.docx").namelist()


@pytest.mark.parametrize("problem, marker", [
    ("heading_citation", "研究背景[1]"),
    ("revisions", "<w:ins "),
    ("duplicate_figure", "图1-1 第二张图"),
    ("unsupported_sdt", "<w:sdt>"),
    ("heading_in_appendix", "A.1 参数说明"),
    ("textbox", "txbxContent"),
    ("wide_picture", "图1-2 过宽的图"),
    ("reference_gap", "[4] 王五"),
    ("chapter_number_mismatch", "第三章 方法设计"),
    ("body_markers", 'w:name="loose"'),
    ("anchor_paragraph", 'w:name="anchor_only"'),
    ("alt_chunk", "<w:altChunk"),
    ("symbols_with_note", "表中单位均为国际单位。"),
    ("figure_in_abstract", "图1-1 摘要里的图"),
    ("symbols_note_first", "下表按英文字母排列。"),
    ("heading_digit_title", "1.3 3D模型"),
])
def test_each_problem_draft_carries_its_one_problem(make_draft, problem, marker):
    assert marker in part(make_draft(problem), "word/document.xml")
    assert marker not in part(make_draft(None, name="plain.docx"), "word/document.xml")


def test_the_draft_without_references_has_no_references_title_or_entries(make_draft):
    xml = part(make_draft("no_references"), "word/document.xml")
    assert "参考文献" not in xml and "[1] 张三" not in xml and "致  谢" in xml


def test_the_draft_without_an_abstract_has_no_abstract_titles(make_draft):
    xml = part(make_draft("no_abstract"), "word/document.xml")
    assert "摘  要" not in xml and "ABSTRACT" not in xml and "第1章 绪论" in xml


def test_every_listed_problem_has_a_test_above():
    assert set(PROBLEMS) == {"heading_citation", "revisions", "duplicate_figure", "unsupported_sdt", "no_abstract",
                             "heading_in_appendix", "textbox", "wide_picture", "reference_gap", "chapter_number_mismatch",
                             "body_markers", "anchor_paragraph", "alt_chunk", "symbols_with_note", "figure_in_abstract",
                             "no_references", "symbols_note_first", "heading_digit_title", "no_conclusion",
                             "no_acknowledgement", "no_keywords"}


def test_an_unknown_problem_name_is_refused(tmp_path, png):
    with pytest.raises(AssertionError):
        make_compliant_draft(tmp_path / "x.docx", png, problem="nonsense")


@pytest.mark.parametrize("problem", [None, "heading_citation", "symbols_with_note", "figure_in_abstract", "body_markers"])
def test_the_body_and_the_notes_of_the_samples_are_schema_valid_too(make_draft, wml_schema, problem):
    """The element order of the hand-written XML is legal, so a failure later is not the sample's fault.

    (The text box sample is left out: ``mc:AlternateContent`` is resolved by Word before validation.)
    """
    schema = wml_schema
    path = make_draft(problem)
    for name in ("word/document.xml", "word/footnotes.xml", "word/comments.xml"):
        root = etree.fromstring(zipfile.ZipFile(path).read(name))
        for element in root.iter():
            element.attrib.pop("{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable", None)
        assert schema.validate(root), (name, [e.message[:200] for e in list(schema.error_log)[:3]])
