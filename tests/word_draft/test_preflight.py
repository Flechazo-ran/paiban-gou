import os
from pathlib import Path

import pytest
from docx import Document
from docx_samples import append_xml, edit_part
from lxml import etree

from paiban_gou.analyze.docx_preflight import (
    REVISION_LABELS, InvalidDocxError, RevisionError, UnsupportedDocxError, count_comments, count_revisions, find_textboxes,
    preflight,
)
from wording import says

_A = 'w:id="1" w:author="a" w:date="2026-01-01T00:00:00Z"'
#: one snippet per tracked-change element of ECMA-376, each in a place where Word writes it
REVISIONS = {
    "ins": f'<w:p><w:ins {_A}><w:r><w:t>x</w:t></w:r></w:ins></w:p>',
    "del": f'<w:p><w:del {_A}><w:r><w:delText>x</w:delText></w:r></w:del></w:p>',
    "moveFrom": f'<w:p><w:moveFrom {_A}><w:r><w:t>x</w:t></w:r></w:moveFrom></w:p>',
    "moveTo": f'<w:p><w:moveTo {_A}><w:r><w:t>x</w:t></w:r></w:moveTo></w:p>',
    "moveFromRangeStart": f'<w:p><w:moveFromRangeStart {_A} w:name="m1"/></w:p>',
    "moveToRangeStart": f'<w:p><w:moveToRangeStart {_A} w:name="m1"/></w:p>',
    "rPrChange": f'<w:p><w:r><w:rPr><w:b/><w:rPrChange {_A}><w:rPr/></w:rPrChange></w:rPr><w:t>x</w:t></w:r></w:p>',
    "pPrChange": f'<w:p><w:pPr><w:jc w:val="center"/><w:pPrChange {_A}><w:pPr/></w:pPrChange></w:pPr></w:p>',
    "sectPrChange": f'<w:p><w:pPr><w:sectPr><w:sectPrChange {_A}><w:sectPr/></w:sectPrChange></w:sectPr></w:pPr></w:p>',
    "tblPrChange": f'<w:tbl><w:tblPr><w:tblPrChange {_A}><w:tblPr/></w:tblPrChange></w:tblPr><w:tblGrid/></w:tbl>',
    "tcPrChange": f'<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:tcPr><w:tcPrChange {_A}><w:tcPr/></w:tcPrChange></w:tcPr><w:p/></w:tc></w:tr></w:tbl>',
    "trPrChange": f'<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:trPr><w:trPrChange {_A}><w:trPr/></w:trPrChange></w:trPr></w:tr></w:tbl>',
    "tblGridChange": f'<w:tbl><w:tblPr/><w:tblGrid><w:tblGridChange {_A}><w:tblGrid/></w:tblGridChange></w:tblGrid></w:tbl>',
    "tblPrExChange": f'<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tblPrEx><w:tblPrExChange {_A}><w:tblPrEx/></w:tblPrExChange></w:tblPrEx></w:tr></w:tbl>',
    "cellDel": f'<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:tcPr><w:cellDel {_A}/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>',
    "cellMerge": f'<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:tcPr><w:cellMerge {_A}/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>',
    "customXmlInsRangeStart": f'<w:p><w:customXmlInsRangeStart {_A}/></w:p>',
    "customXmlDelRangeStart": f'<w:p><w:customXmlDelRangeStart {_A}/></w:p>',
    "customXmlMoveFromRangeStart": f'<w:p><w:customXmlMoveFromRangeStart {_A}/></w:p>',
    "customXmlMoveToRangeStart": f'<w:p><w:customXmlMoveToRangeStart {_A}/></w:p>',
    "numberingChange": f'<w:p><w:pPr><w:numberingChange {_A} w:original="1"/></w:pPr></w:p>',
    "cellIns": f'<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:tcPr><w:cellIns {_A}/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>',
    "paragraph mark": f'<w:p><w:pPr><w:rPr><w:ins {_A}/></w:rPr></w:pPr></w:p>',
}


def doc_with(xml: str):
    doc = Document()
    append_xml(doc, xml)
    return doc


def test_every_revision_label_has_a_sample_that_is_really_run():
    assert set(REVISION_LABELS) <= set(REVISIONS)  # 22 element names, none left without an example below


@pytest.mark.parametrize("kind", sorted(REVISIONS))
def test_every_kind_of_tracked_change_stops_the_run(kind):
    with pytest.raises(RevisionError) as exc:
        preflight(doc_with(REVISIONS[kind]))
    assert "接受或拒绝" in str(exc.value) and "处" in str(exc.value)


def test_the_message_lists_the_counts_by_kind():
    doc = doc_with(REVISIONS["ins"] + REVISIONS["ins"] + REVISIONS["del"] + REVISIONS["rPrChange"])
    assert count_revisions(doc) == {"插入": 2, "删除": 1, "文字格式修订": 1}
    with pytest.raises(RevisionError, match="插入 2 处，删除 1 处，文字格式修订 1 处"):
        preflight(doc)


def test_a_draft_without_tracked_changes_passes_and_comments_are_announced(make_draft):
    doc = Document(str(make_draft()))
    assert count_revisions(doc) == {}
    assert count_comments(doc) == 1
    notice, = preflight(doc)
    assert says(notice, "1 条批注", "保留")
    assert preflight(Document()) == []


def test_tracked_changes_in_the_footnotes_part_are_found_too(make_draft, tmp_path):
    path = edit_part(make_draft(), tmp_path / "fn.docx", "word/footnotes.xml",
                     lambda xml: xml.replace("<w:p><w:pPr>", f'<w:p><w:ins {_A}><w:r><w:t>x</w:t></w:r></w:ins><w:pPr>', 1))
    assert count_revisions(Document(str(path))) == {"插入": 1}


def test_text_boxes_are_listed_once_per_paragraph_even_with_a_fallback_copy(make_draft):
    from docx_samples import _TEXTBOX

    doc = doc_with("<w:p><w:r><w:t>前</w:t></w:r></w:p>" + _TEXTBOX)
    assert find_textboxes(doc) == [2]
    assert find_textboxes(Document(str(make_draft()))) == []


XSD_DIR = os.environ.get("OOXML_XSD_DIR", "")


@pytest.mark.skipif(not (XSD_DIR and (Path(XSD_DIR) / "wml.xsd").is_file()), reason="set OOXML_XSD_DIR (see test_schema_validation.py)")
def test_every_tracked_change_element_of_the_schema_is_covered():
    """The elements of wml.xsd whose type derives from CT_TrackChange (minus the comment itself), plus the grid change."""
    ns = {"x": "http://www.w3.org/2001/XMLSchema"}
    tree = etree.parse(str(Path(XSD_DIR) / "wml.xsd"))
    base = {ct.get("name"): ext.get("base") for ct in tree.iterfind(".//x:complexType", ns)
            for ext in ct.iterfind(".//x:extension", ns)}

    def derives_from_track_change(type_name: str) -> bool:
        while type_name:
            if type_name == "CT_TrackChange":
                return True
            type_name = base.get(type_name, "").split(":")[-1]
        return False

    names = {e.get("name") for e in tree.iterfind(".//x:element", ns)
             if e.get("name") and derives_from_track_change((e.get("type") or "").split(":")[-1])}
    assert names - {"comment"} <= set(REVISION_LABELS)
    assert "tblGridChange" in REVISION_LABELS and "moveFromRangeStart" in REVISION_LABELS


def test_a_tracked_change_in_a_header_or_footer_stops_the_run_too(make_draft, tmp_path):
    for part in ("word/header1.xml", "word/footer2.xml"):
        path = edit_part(make_draft(), tmp_path / "h.docx", part,
                         lambda xml: xml.replace("<w:p>", f'<w:p><w:ins {_A}><w:r><w:t>x</w:t></w:r></w:ins>', 1))
        with pytest.raises(RevisionError, match="插入 1 处"):
            preflight(Document(str(path)))


def test_a_part_that_is_not_xml_is_an_error_not_a_skipped_part(make_draft, tmp_path):
    path = edit_part(make_draft(), tmp_path / "bad.docx", "word/footnotes.xml", lambda xml: xml[: len(xml) // 2])
    with pytest.raises(InvalidDocxError, match="word/footnotes.xml 不是合法的 XML"):
        preflight(Document(str(path)))


def test_revisions_in_a_custom_xml_part_are_found(make_draft, tmp_path):
    path = edit_part(make_draft(), tmp_path / "c.docx", "customXml/item1.xml",
                     lambda xml: '<root xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                                 f'<w:ins {_A}/></root>')
    with pytest.raises(RevisionError, match="插入 1 处"):
        preflight(Document(str(path)))


@pytest.mark.parametrize("child, name", [('<w:altChunk r:id="rId9"/>', "altChunk"), ("<w:customXml w:element='x'><w:p/></w:customXml>", "customXml")])
def test_a_body_child_that_is_no_block_and_no_marker_is_refused_with_its_position(child, name):
    with pytest.raises(UnsupportedDocxError) as exc:
        preflight(doc_with("<w:p/><w:p/>" + child))
    assert f"正文的第 3 个子节点是 {name}" in str(exc.value)


def test_markers_between_blocks_are_fine():
    markers = ('<w:bookmarkStart w:id="1" w:name="a"/><w:bookmarkEnd w:id="1"/><w:commentRangeStart w:id="2"/><w:commentRangeEnd w:id="2"/>'
               '<w:proofErr w:type="spellStart"/><w:permStart w:id="3" w:edGrp="everyone"/><w:permEnd w:id="3"/>')
    assert preflight(doc_with("<w:p/>" + markers + "<w:p/>")) == []


def test_an_ordinary_content_control_is_refused_in_preflight_and_a_generated_page_is_not():
    from docx_samples import _SDT

    with pytest.raises(UnsupportedDocxError, match="第 2 个块是内容控件"):
        preflight(doc_with("<w:p/>" + _SDT))
    toc = _SDT.replace("<w:alias", '<w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj><w:alias')
    assert preflight(doc_with("<w:p/>" + toc)) == []


def test_open_docx_turns_a_broken_package_into_a_chinese_error(tmp_path):
    import zipfile

    from paiban_gou.analyze.docx_preflight import open_docx

    bad = tmp_path / "bad.docx"
    bad.write_bytes(b"not a zip")
    no_types = tmp_path / "no_types.docx"
    with zipfile.ZipFile(no_types, "w") as z:
        z.writestr("word/document.xml", "<w:document/>")
    broken_xml = tmp_path / "broken.docx"
    Document().save(str(broken_xml))
    broken_xml = edit_part(broken_xml, tmp_path / "broken2.docx", "word/document.xml", lambda xml: xml[:200])
    for path in (bad, no_types, broken_xml):
        with pytest.raises(InvalidDocxError, match="不是有效的 .docx 文件"):
            open_docx(str(path))


def test_opening_a_missing_encrypted_or_broken_file_gives_three_different_chinese_errors(tmp_path):
    from paiban_gou.analyze.docx_preflight import InvalidDocxError, open_docx

    with pytest.raises(InvalidDocxError, match="文件不存在"):
        open_docx(str(tmp_path / "none.docx"))
    ole = tmp_path / "locked.docx"
    ole.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 512)
    with pytest.raises(InvalidDocxError) as error:
        open_docx(str(ole))
    assert "加密" in str(error.value) and ".doc" in str(error.value) and "WPS" in str(error.value) and "另存为 .docx" in str(error.value)
    junk = tmp_path / "junk.docx"
    junk.write_bytes(b"this is not a zip file")
    with pytest.raises(InvalidDocxError) as error:
        open_docx(str(junk))
    assert "不是有效的 .docx" in str(error.value) and "加密" not in str(error.value) and "不存在" not in str(error.value)
