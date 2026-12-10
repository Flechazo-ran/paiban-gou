import re
import zipfile

from docx import Document
from docx_samples import edit_part

from paiban_gou.build.docx_package import drop_old_parts, drop_unreferenced_relationships, verify_package


def without(src, dst, name):
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename != name:
                zout.writestr(item, zin.read(item.filename))
    return dst


def test_a_draft_saved_by_python_docx_has_a_consistent_package(make_draft):
    assert verify_package(make_draft()) == []


def test_verify_package_reports_a_missing_target_a_dangling_id_and_missing_content_types(make_draft, tmp_path):
    draft = make_draft()
    path = without(draft, tmp_path / "a.docx", "word/media/image1.png")
    assert any("word/media/image1.png" in p for p in verify_package(path))
    path = edit_part(draft, tmp_path / "b.docx", "word/document.xml",
                     lambda xml: re.sub(r'r:embed="rId\d+"', 'r:embed="rId999"', xml, count=1))
    assert any("embed=rId999" in p for p in verify_package(path))
    path = edit_part(draft, tmp_path / "c.docx", "[Content_Types].xml",
                     lambda xml: xml.replace('<Override PartName="/word/footnotes.xml"', '<Override PartName="/word/gone.xml"'))
    problems = verify_package(path)
    assert any("word/footnotes.xml 没有内容类型" in p for p in problems) and any("/word/gone.xml" in p for p in problems)


def test_old_headers_footers_and_the_stale_style_copy_are_dropped_and_their_parts_leave_the_package(make_draft, tmp_path):
    doc = Document(str(make_draft()))
    types = lambda: sorted(r.reltype.rsplit("/", 1)[-1] for r in doc.part.rels.values())  # noqa: E731
    assert types().count("header") == 2 and types().count("footer") == 2 and "stylesWithEffects" in types()
    for section in doc.sections:  # the references are removed first, as the build does
        for ref in list(section._sectPr):
            if ref.tag.endswith(("headerReference", "footerReference")):
                section._sectPr.remove(ref)
    drop_old_parts(doc)
    assert "header" not in types() and "footer" not in types() and "stylesWithEffects" not in types()
    doc.save(str(tmp_path / "x.docx"))
    names = zipfile.ZipFile(tmp_path / "x.docx").namelist()
    assert not [n for n in names if "header" in n or "footer" in n or "stylesWithEffects" in n]
    assert verify_package(tmp_path / "x.docx") == []


def test_unused_pictures_links_and_objects_are_dropped_but_the_used_ones_stay(make_draft):
    doc = Document(str(make_draft()))
    used = {r.reltype.rsplit("/", 1)[-1] for r in doc.part.rels.values()}
    assert {"image", "hyperlink", "oleObject"} <= used
    assert drop_unreferenced_relationships(doc.part, doc.element) == 0  # all of them are in use
    body = doc.element.body
    for child in list(body):
        if not child.tag.endswith("sectPr"):
            body.remove(child)
    assert drop_unreferenced_relationships(doc.part, doc.element) == 3  # image, hyperlink, OLE object
    left = {r.reltype.rsplit("/", 1)[-1] for r in doc.part.rels.values()}
    assert not left & {"image", "hyperlink", "oleObject"} and {"styles", "settings", "footnotes", "comments"} <= left


def rewrite(src, dst, edits):
    """Copy ``src`` to ``dst`` with ``edits`` ({member name: new bytes, or None to drop it, or a function of the old text})."""
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename in edits:
                edit = edits[item.filename]
                if edit is None:
                    continue
                zout.writestr(item, edit(zin.read(item.filename).decode()).encode() if callable(edit) else edit)
            else:
                zout.writestr(item, zin.read(item.filename))
        for name, edit in edits.items():
            if name not in zin.namelist() and not callable(edit) and edit is not None:
                zout.writestr(name, edit)
    return dst


def test_the_root_relationships_are_checked_too(make_draft, tmp_path):
    path = rewrite(make_draft(), tmp_path / "root.docx", {"_rels/.rels": lambda x: x.replace("word/document.xml", "word/gone.xml")})
    problems = verify_package(path)
    assert any("_rels/.rels 的关系" in p and "word/gone.xml" in p for p in problems)
    path = rewrite(make_draft(), tmp_path / "root2.docx", {"_rels/.rels": lambda x: x.replace("officeDocument\"", "other\"")})
    assert any("officeDocument" in p for p in verify_package(path))


def test_the_relationships_of_a_vml_part_are_checked_too(make_draft, tmp_path):
    rels = ('<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/none.png"/>'
            "</Relationships>")
    path = rewrite(make_draft(), tmp_path / "vml.docx", {"word/drawings/_rels/vmlDrawing1.vml.rels": rels})
    assert any("vmlDrawing1.vml.rels" in p and "word/media/none.png" in p for p in verify_package(path))
    path = rewrite(make_draft(), tmp_path / "vml2.docx", {"word/drawings/_rels/other.vml.rels": rels})
    assert any("other.vml.rels 的主部件" in p for p in verify_package(path))


def test_an_id_in_a_part_needs_a_relationship_in_that_parts_own_file(make_draft, tmp_path):
    vml = '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><v:imagedata o:relid="rId7"/></xml>'
    path = rewrite(make_draft(), tmp_path / "relid.docx", {"word/drawings/vmlDrawing1.vml": vml})
    assert any("vmlDrawing1.vml 里的 relid=rId7" in p for p in verify_package(path))


def test_bookmarks_in_pairs_hyperlink_targets_and_comment_and_note_ids(make_draft, tmp_path):
    draft = make_draft()
    path = rewrite(draft, tmp_path / "bm.docx", {"word/document.xml": lambda x: x.replace('<w:bookmarkEnd w:id="11"/>', "", 1)})
    assert any("书签 11 只有开始或只有结束" in p for p in verify_package(path))
    path = rewrite(draft, tmp_path / "link.docx", {"word/document.xml": lambda x: x.replace('w:name="_Toc1"', 'w:name="_Toc9"')})
    assert any("超链接指向的书签 _Toc1 不存在" in p for p in verify_package(path))
    path = rewrite(draft, tmp_path / "cm.docx", {"word/comments.xml": lambda x: x.replace('w:id="0"', 'w:id="5"')})
    assert any("commentRangeStart 0 在 comments.xml 里没有对应的批注" in p for p in verify_package(path))
    path = rewrite(draft, tmp_path / "cm2.docx", {"word/document.xml": lambda x: x.replace('<w:commentRangeEnd w:id="0"/>', "")})
    assert any("批注 0 的范围只有开始或只有结束" in p for p in verify_package(path))
    path = rewrite(draft, tmp_path / "fn.docx", {"word/footnotes.xml": lambda x: x.replace('w:id="1"', 'w:id="8"')})
    assert any("footnoteReference 1 在 word/footnotes.xml 里没有对应的注释" in p for p in verify_package(path))


def test_comment_and_note_references_are_checked_in_every_part_not_only_the_body(make_draft, tmp_path):
    draft = make_draft()
    run_with = '<w:r><w:commentReference w:id="7"/></w:r>'
    for part in ("word/header1.xml", "word/footer1.xml", "word/footnotes.xml"):
        path = rewrite(draft, tmp_path / "c.docx", {part: lambda x: x.replace("<w:p>", f"<w:p>{run_with}", 1)})
        assert any(f"{part} 里的 commentReference 7 在 comments.xml 里没有对应的批注" in p for p in verify_package(path)), part
    path = rewrite(draft, tmp_path / "range.docx", {"word/footnotes.xml": lambda x: x.replace("<w:p>", '<w:p><w:commentRangeStart w:id="0"/>', 1)})
    assert any("word/footnotes.xml" in p and "批注 0" in p and "范围" in p for p in verify_package(path))
    path = rewrite(draft, tmp_path / "note.docx", {"word/footnotes.xml": lambda x: x.replace("<w:p>", '<w:p><w:r><w:footnoteReference w:id="9"/></w:r>', 1)})
    assert any("word/footnotes.xml 里的 footnoteReference 9 在 word/footnotes.xml 里没有对应的注释" in p for p in verify_package(path))
    path = rewrite(draft, tmp_path / "end.docx", {"word/header2.xml": lambda x: x.replace("<w:p>", '<w:p><w:r><w:endnoteReference w:id="1"/></w:r>', 1)})
    assert any("word/header2.xml 里的 endnoteReference 1 在 word/endnotes.xml 里没有对应的注释" in p for p in verify_package(path))


def test_the_dead_helpers_are_gone():
    from paiban_gou.build import docx_package, from_docx

    assert not hasattr(docx_package, "_owner_of") and not hasattr(from_docx, "_FRONT_ROLES")
