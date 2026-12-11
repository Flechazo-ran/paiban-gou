"""End to end: the compliant draft through analyze and build, the problem drafts, and small drafts of a few blocks
that each carry one case (hand-typed heading numbers, Word fields, landscape pages, text under the references)."""
import hashlib
import json
import posixpath
import re
import zipfile
from pathlib import Path

import pytest
from docx import Document
from docx_samples import para, run
from lxml import etree
from tiny_drafts import H1, NOTE, REFS, analyzed, broken, build_tiny, make, messages, out_paragraphs, plain, rpr_run

from paiban_gou.analyze.docx_reader import W, body_blocks, para_text
from paiban_gou.build.docx_audit import audit
from paiban_gou.build.docx_package import verify_package
from paiban_gou.analyze.docx_preflight import UnsupportedDocxError
from paiban_gou.build.from_docx import build_from_docx
from paiban_gou.errors import BuildError
from paiban_gou.profile import load_profile
from paiban_gou.structure import StructureError, sha256_of
from wording import says

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "{http://schemas.openxmlformats.org/package/2006/relationships}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
PROFILE = load_profile("bigc")


def xml_of(path: Path, part: str) -> etree._Element:
    with zipfile.ZipFile(path) as z:
        return etree.fromstring(z.read(part))


def style_of(p) -> str:
    style = p.find(f"{W}pPr/{W}pStyle")
    return style.get(W + "val") if style is not None else ""


def output_paragraphs(path: Path) -> list[etree._Element]:
    return list(xml_of(path, "word/document.xml").iterfind(f"{W}body/{W}p"))


def rels_of(path: Path, part: str = "word/document.xml") -> dict[str, tuple[str, str, bool]]:
    folder, name = posixpath.split(part)
    root = xml_of(path, posixpath.join(folder, "_rels", name + ".rels"))
    return {r.get("Id"): (r.get("Type"), r.get("Target"), r.get("TargetMode") == "External") for r in root.findall(PKG + "Relationship")}


def run_of(path: Path, text: str):
    """The first run of the output document whose text is exactly ``text``."""
    for run in xml_of(path, "word/document.xml").iter(W + "r"):
        if "".join(t.text or "" for t in run.iter(W + "t")) == text:
            return run
    raise AssertionError(f"no run with the text {text!r}")


# ----- the result as a whole -----------------------------------------------------------------------

def test_the_output_passes_the_self_check_and_the_package_check_and_has_thirteen_sections(built_draft):
    assert built_draft.result.problems == []
    assert verify_package(built_draft.output) == []
    assert len(built_draft.result.plans) == 13 and len(Document(str(built_draft.output)).sections) == 13  # the blank cover page is one


def test_the_draft_is_never_written_and_the_output_is_a_different_file(built_draft):
    assert sha256_of(built_draft.source) == built_draft.analysis.structure.sha256
    assert built_draft.output != built_draft.source and built_draft.output.stat().st_size > 0


def test_building_twice_gives_the_same_bytes(built_draft, tmp_path):
    again = tmp_path / "again.docx"
    build_from_docx(built_draft.structure, load_profile("bigc"), again, ["figures", "tables"])
    assert again.read_bytes() == built_draft.output.read_bytes()


def test_headings_are_numbered_again_and_the_order_follows_the_profile(built_draft):
    headings = [para_text(p) for p in output_paragraphs(built_draft.output)
                if style_of(p) in ("Heading1", "Heading2", "Heading3", "AppendixTitle")]
    assert headings == ["摘要", "ABSTRACT", "图清单", "表清单", "第1章  绪论", "1.1  研究背景", "1.2  研究内容", "1.2.1  研究现状",
                        "第2章  方法设计", "2.1  网络结构", "2.1.1  实验设置", "第3章  结论", "参考文献", "附录A", "网络结构参数", "致谢"]
    assert [p.header_right for p in built_draft.result.plans] == [
        "", "摘要", "ABSTRACT", "目录", "图清单", "表清单", "绪论", "方法设计", "结论", "参考文献", "网络结构参数", "致谢",
        "独创性声明和学位论文授权使用声明"]


def test_a_word_numbered_heading_loses_its_list_reference_and_a_list_item_keeps_it(built_draft):
    paragraphs = {para_text(p): p for p in output_paragraphs(built_draft.output)}
    assert paragraphs["1.2  研究内容"].find(f".//{W}numPr") is None
    numbering = paragraphs["自动编号的列表项。"].find(f"{W}pPr/{W}numPr")
    assert (numbering.find(W + "ilvl").get(W + "val"), numbering.find(W + "numId").get(W + "val")) == ("0", "2")
    assert style_of(paragraphs["自动编号的列表项。"]) == "ThesisBody"


def test_formatting_the_output_again_gives_the_same_headings_and_needs_no_review(built_draft, tmp_path):
    from paiban_gou.analyze.docx_analyzer import analyze_docx

    def headings(path):
        return [para_text(p) for p in output_paragraphs(path)
                if style_of(p) in ("Heading1", "Heading2", "Heading3", "AppendixTitle")]

    again = analyze_docx(built_draft.output, tmp_path / "again.json")
    assert again.structure.needs_review() == []
    result = build_from_docx(tmp_path / "again.json", load_profile("bigc"), tmp_path / "again.docx", ["figures", "tables"])
    assert result.problems == [] and headings(tmp_path / "again.docx") == headings(built_draft.output)


# ----- content -------------------------------------------------------------------------------------

BODY_STYLES = {"ThesisBody", "ThesisBodyMath", "ThesisBodyAfterTable", "ThesisAppendixBody", "ThesisKeywords",
               "FigureCaption", "TableCaption"}
BODY_ROLES = {"body", "list_item", "abstract", "abstract_en", "keywords", "keywords_en", "figure_caption", "table_caption"}


def is_equation_table(tbl) -> bool:
    """The three-column table of a numbered formula: its paragraphs have the equation cell styles, it is no data table."""
    style = tbl.find(f".//{W}pStyle")
    return style is not None and style.get(W + "val") == "ThesisEquationCell"


def data_tables(path):
    return [t for t in Document(str(path)).tables if not is_equation_table(t._tbl)]


def test_no_text_is_lost_or_added_in_body_text_captions_and_tables(built_draft):
    source = body_blocks(Document(str(built_draft.source)))
    expected = [para_text(source[b.index - 1]) for b in built_draft.analysis.structure.blocks if b.role in BODY_ROLES]
    actual = [para_text(p) for p in output_paragraphs(built_draft.output) if style_of(p) in BODY_STYLES]
    assert actual == expected
    source_cells = [para_text(p) for b in built_draft.analysis.structure.blocks if b.kind == "table"
                    for p in source[b.index - 1].iter(W + "p")]
    out_cells = [para_text(p) for t in xml_of(built_draft.output, "word/document.xml").iter(W + "tbl")
                 if not is_equation_table(t) for p in t.iter(W + "p")]
    assert out_cells == source_cells == ["类别", "样本数", "", "训练", "测试", "划痕", "1200[5]", "300", "污点", "900", "225"]


def test_partial_italic_superscript_and_subscript_survive_and_bold_and_underline_go(built_draft):
    paragraphs = {para_text(p): p for p in output_paragraphs(built_draft.output)}

    def marks(p):
        out = []
        for r in p.findall(W + "r"):
            rpr = r.find(W + "rPr")
            kinds = [c.tag.split("}")[1] + (":" + c.get(W + "val") if c.get(W + "val") else "") for c in rpr] if rpr is not None else []
            out.append(("".join(t.text or "" for t in r.iter(W + "t")), kinds))
        return out

    line = paragraphs["本文的加粗、斜体、下划线文字，以及 x2 与 H2O 都要保留。"]
    assert [m for m in marks(line) if m[1]] == [
        ("斜体", ["i", "iCs"]),
        ("2", ["vertAlign:superscript"]), ("2", ["vertAlign:subscript"]), ("", ["rStyle:FootnoteReference"])]
    abstract = paragraphs["针对工业表面缺陷检测问题，本文提出一种注意力机制改进的检测网络，面积为 m2。"]
    assert [m for m in marks(abstract) if m[1]] == [("机制", ["i", "iCs"]), ("2", ["vertAlign:superscript"])]


def test_every_citation_mark_is_superscript_in_body_tables_captions_and_footnotes_but_not_in_reference_labels(built_draft):
    def runs(p):
        return [("".join(t.text or "" for t in r.iter(W + "t")),
                 r.find(f"{W}rPr/{W}vertAlign") is not None and r.find(f"{W}rPr/{W}vertAlign").get(W + "val") == "superscript")
                for r in p.findall(W + "r")]

    by_text = {para_text(p): p for p in output_paragraphs(built_draft.output)}
    body = by_text["近年来深度学习发展迅速[1]，在工业检测领域应用广泛[2,3]。详见项目主页。"]
    assert runs(body) == [("近年来深度学习发展迅速", False), ("[1]", True), ("，在工业检测领域应用广泛", False),
                          ("[2", True), (",", True), ("3]", True), ("。详见", False), ("。", False)]
    assert runs(by_text["图1-1 整体技术路线[4]"]) == [("图1-1 整体技术路线", False), ("[4]", True)]
    cell = next(p for t in xml_of(built_draft.output, "word/document.xml").iter(W + "tbl") for p in t.iter(W + "p") if para_text(p) == "1200[5]")
    assert runs(cell) == [("1200", False), ("[5]", True)]
    notes = xml_of(built_draft.output, "word/footnotes.xml")
    note = next(p for p in notes.iter(W + "p") if "补充说明" in para_text(p))
    assert runs(note) == [("", False), (" 作者的补充说明", False), ("[6]", True), ("。", False)]
    label = next(p for p in output_paragraphs(built_draft.output) if style_of(p) == "ThesisReference1")
    assert runs(label)[0] == ("[1]", False)  # the label of a reference entry is not a citation


def uses(path: Path, elements, relationships) -> list[tuple]:
    """Every use of a relationship inside ``elements``, in order: (tag, attribute, id, type, target, digest of the target).

    A picture or an embedded object is identified by the sha256 of the bytes it points at, a link by its address, so a use
    that points at the wrong part, or at a copy with other bytes, differs.
    """
    out = []
    with zipfile.ZipFile(path) as z:
        for element in elements:
            for node in element.iter():
                if node.tag in (W + "headerReference", W + "footerReference"):
                    continue  # the new sections have their own
                for key, value in node.attrib.items():
                    if key.startswith("{" + R_NS + "}") or key.endswith("}relid"):
                        kind, target, external = relationships[value]
                        digest = target if external else hashlib.sha256(z.read(posixpath.normpath(posixpath.join("word", target)))).hexdigest()
                        out.append((etree.QName(node).localname, etree.QName(key).localname, value, kind.rsplit("/", 1)[-1], digest))
    return out


def omath_trees(elements) -> list[bytes]:
    return [etree.tostring(m, method="c14n") for element in elements for m in element.iter(M + "oMath")]


def test_every_relationship_use_of_the_kept_blocks_is_the_same_before_and_after(built_draft):
    """Walk the blocks that are kept in the draft and the body of the output and compare use by use: the same
    ids, types and targets, the same bytes behind each picture and object, the same link address, the same formulas."""
    from paiban_gou.analyze.docx_reader import body_blocks

    source_blocks = body_blocks(Document(str(built_draft.source)))
    kept = [source_blocks[b.index - 1] for b in built_draft.analysis.structure.blocks if b.role != "discard"]
    kept = [b for b in kept if b.tag != W + "sdt"]
    body = xml_of(built_draft.output, "word/document.xml").find(W + "body")
    before = uses(built_draft.source, kept, rels_of(built_draft.source))
    after = uses(built_draft.output, [c for c in body if c.tag in (W + "p", W + "tbl")], rels_of(built_draft.output))
    assert before == after and len(before) == 4  # the link, the picture, the OLE object and its preview (the same picture)
    assert {u[3] for u in before} == {"image", "hyperlink", "oleObject"}
    assert [u[2] for u in before].count([u[2] for u in before if u[3] == "image"][0]) == 2  # the shared picture is used twice
    assert omath_trees(kept) == omath_trees(body.iterchildren(W + "p", W + "tbl")) and len(omath_trees(kept)) == 3


def test_a_use_that_is_changed_or_dropped_is_seen_by_the_comparison(built_draft, tmp_path):
    """The comparison would notice if one of the two uses of the shared picture went away."""
    body = xml_of(built_draft.output, "word/document.xml").find(W + "body")
    first = next(iter(body.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}blip")))
    first.getparent().remove(first)
    rels = rels_of(built_draft.output)
    assert len(uses(built_draft.output, [body], rels)) == 3


def test_footnotes_comments_and_embedded_parts_are_kept_with_their_ids_and_bytes(built_draft):
    out_rels = rels_of(built_draft.output)
    assert any(v[0].endswith("/footnotes") for v in out_rels.values()) and any(v[0].endswith("/comments") for v in out_rels.values())
    document = xml_of(built_draft.output, "word/document.xml")
    assert document.find(f".//{W}footnoteReference").get(W + "id") == "1"
    assert [f.get(W + "id") for f in xml_of(built_draft.output, "word/footnotes.xml").findall(W + "footnote")] == ["-1", "0", "1"]
    comment_ids = {c.get(W + "id") for c in xml_of(built_draft.output, "word/comments.xml").findall(W + "comment")}
    assert comment_ids == {"0"}
    for tag in ("commentRangeStart", "commentRangeEnd", "commentReference"):
        assert document.find(f".//{W}{tag}").get(W + "id") == "0"
    assert "请补充依据" in "".join(xml_of(built_draft.output, "word/comments.xml").itertext())
    with zipfile.ZipFile(built_draft.source) as before, zipfile.ZipFile(built_draft.output) as after:
        for name in ("word/embeddings/oleObject1.bin", "word/media/image1.png", "customXml/item1.xml", "word/drawings/vmlDrawing1.vml"):
            assert before.read(name) == after.read(name), name  # byte for byte


def test_parts_that_python_docx_has_no_class_for_survive_the_copy(built_draft):
    with zipfile.ZipFile(built_draft.source) as z:
        before = set(z.namelist())
    with zipfile.ZipFile(built_draft.output) as z:
        after = set(z.namelist())
    kept = {"customXml/item1.xml", "customXml/itemProps1.xml", "word/embeddings/oleObject1.bin", "word/drawings/vmlDrawing1.vml",
            "word/comments.xml", "word/footnotes.xml", "word/numbering.xml", "word/media/image1.png", "docProps/core.xml"}
    assert kept <= before and kept <= after
    # what disappears is exactly what the build removes on purpose: the old headers, footers and style copy
    gone = {n for n in before - after}
    assert gone and all(re.fullmatch(r"word/(header|footer)\d+\.xml|word/stylesWithEffects\.xml", n) for n in gone)
    assert after - before == {n for n in after if re.fullmatch(r"word/(header|footer)\d+\.xml", n)} - before


def test_formulas_are_kept_and_equation_numbers_are_full_width_and_not_renumbered(built_draft):
    document = xml_of(built_draft.output, "word/document.xml")
    assert len(list(document.iter(M + "oMath"))) == 3 and len(list(document.iter(W + "object"))) == 1
    equations = [p for p in output_paragraphs(built_draft.output) if style_of(p) == "ThesisEquation"]
    # the two OMML formulas are in tables (formula cell, number cell); the one made with an equation object keeps the tab layout
    tables = [t for t in document.iter(W + "tbl") if is_equation_table(t)]
    assert [para_text(t.findall(f"{W}tr/{W}tc")[2]) for t in tables] == ["（1-1）", "（1-2）"]
    assert [para_text(p) for p in equations] == ["\t\t（1-3）"]
    assert [len(p.findall(W + "r")) for p in equations] == [4]  # tab, number, tab, the object run


def test_the_table_is_a_three_line_table_with_its_merges_and_a_repeating_header(built_draft):
    tbl = xml_of(built_draft.output, "word/document.xml").find(f".//{W}tbl")
    assert tbl.find(f".//{W}tblStyle") is None and tbl.find(f"{W}tblPr/{W}jc").get(W + "val") == "center"
    assert len(tbl.findall(f".//{W}tblHeader")) == 2 and len(tbl.findall(f".//{W}vMerge")) == 2 and len(tbl.findall(f".//{W}gridSpan")) == 1
    sizes = {b.tag.split("}")[1]: b.get(W + "sz") for b in tbl.find(f"{W}tblPr/{W}tblBorders") if b.get(W + "val") == "single"}
    assert sizes == {"top": "12", "bottom": "12"}
    after = [p for p in output_paragraphs(built_draft.output) if para_text(p) == "表中数据来自自建数据集。"][0]
    assert style_of(after) == "ThesisBodyAfterTable"


def test_references_keywords_and_the_math_variant_of_the_body_style(built_draft):
    paragraphs = output_paragraphs(built_draft.output)
    references = [p for p in paragraphs if style_of(p) == "ThesisReference1"]
    assert [para_text(p)[:6] for p in references] == ["[1]\t张三", "[2]\tLi", "[3]\t王五"]
    keywords = next(p for p in paragraphs if para_text(p).startswith("关键词："))
    assert [(para_text(r), r.find(f"{W}rPr/{W}b") is not None) for r in keywords.findall(W + "r")] == [
        ("关键词：", True), ("深度学习；缺陷检测；注意力机制", False)]
    assert style_of(next(p for p in paragraphs if para_text(p).startswith("这一句带批注"))) == "ThesisBodyMath"
    figure = next(p for p in paragraphs if style_of(p) == "ThesisFigure")
    assert figure.find(f".//{W}drawing") is not None


def test_cover_old_toc_old_headers_and_the_old_declaration_are_gone(built_draft):
    with zipfile.ZipFile(built_draft.output) as z:
        everything = "".join(z.read(n).decode("utf-8", "ignore") for n in z.namelist() if n.endswith((".xml", ".rels")))
        names = z.namelist()
    for gone in ("论文题目", "旧封面页眉", "旧正文页眉", "旧封面页脚", "旧正文页脚", "PAGEREF", "w:anchor=", "旧稿里的声明正文第一段"):
        assert gone not in everything, gone
    # the bookmarks the old contents entries pointed at sit in the headings and stay (nothing links to them any more)
    assert everything.count('w:name="_Toc1"') == 1 and everything.count('w:name="_Toc2"') == 1
    assert "这是一段测试用的声明文字" in everything  # the profile's declaration
    assert len([n for n in names if re.fullmatch(r"word/header\d+\.xml", n)]) == 13
    assert len([n for n in names if re.fullmatch(r"word/footer\d+\.xml", n)]) == 13
    assert not [n for n in names if "stylesWithEffects" in n]


def test_no_direct_formatting_is_left_on_paragraphs_and_runs(built_draft):
    document = xml_of(built_draft.output, "word/document.xml")
    for ppr in document.iter(W + "pPr"):
        if style_of(ppr.getparent()) != "DeclarationLine":  # the declaration page is written from the profile, with its own tab stops
            # keepNext in a table cell: the rows of a table that fits on a page stay together (keep_rows_together)
            keep = {"keepNext"} if style_of(ppr.getparent()) == "TableText" else set()
            assert {c.tag.split("}")[1] for c in ppr} <= {"pStyle", "numPr", "sectPr"} | keep
    allowed = {"rStyle", "i", "iCs", "vanish", "vertAlign", "rFonts"}  # rFonts: only the hint of a numbered heading, see below
    for rpr in document.iter(W + "rPr"):
        if rpr.getparent().tag == W + "r":
            # the bold of the keywords label is written by the program, from the template
            extra = {"b", "bCs"} if style_of(rpr.getparent().getparent()) in ("ThesisKeywords", "ThesisKeywordsEn") else set()
            assert {c.tag.split("}")[1] for c in rpr} <= allowed | extra
    for fonts in document.iter(W + "rFonts"):  # the hint of a heading number is the one font property the program writes
        assert {k.split("}")[1]: v for k, v in fonts.attrib.items()} == {"hint": "eastAsia"}
        assert style_of(fonts.getparent().getparent().getparent()) in ("Heading1", "Heading2", "Heading3")
    for tag in ("color", "sz", "szCs"):
        assert not list(document.iter(W + tag)), tag


def test_styles_come_from_the_profile_without_theme_fonts_and_keep_the_drafts_other_styles(built_draft):
    styles = xml_of(built_draft.output, "word/styles.xml")
    ids = {s.get(W + "styleId") for s in styles.findall(W + "style")}
    assert {"Heading1", "ThesisBody", "TOC1", "Hyperlink", "FootnoteText", "MyBody"} <= ids
    assert not [r for r in styles.iter(W + "rFonts") if any(k.endswith("Theme") for k in r.attrib)]
    heading = styles.xpath('w:style[@w:styleId="Heading1"]', namespaces={"w": W[1:-1]})[0]
    assert heading.find(f"{W}rPr/{W}rFonts").get(W + "eastAsia") == "黑体"
    numbering = xml_of(built_draft.output, "word/numbering.xml")
    assert not [r for r in numbering.iter(W + "rFonts") if any(k.endswith("Theme") for k in r.attrib)]


def test_settings_ask_for_a_field_update_keep_the_note_separators_and_have_no_template(built_draft):
    settings = xml_of(built_draft.output, "word/settings.xml")
    assert settings.find(W + "updateFields").get(W + "val") == "true"
    assert [n.get(W + "id") for n in settings.find(W + "footnotePr")] == ["-1", "0"]
    assert settings.find(W + "attachedTemplate") is None


def test_the_figure_and_table_lists_are_built_from_the_caption_styles(built_draft):
    instructions = [i.text for i in xml_of(built_draft.output, "word/document.xml").iter(W + "instrText")]
    assert any(t.strip() == 'TOC \\h \\z \\t "图题,1"' for t in instructions)
    assert any(t.strip() == 'TOC \\h \\z \\t "表题,1"' for t in instructions)
    assert any(t.strip().startswith("TOC \\o") for t in instructions)


def test_every_wordprocessingml_part_of_the_output_is_schema_valid(built_draft, wml_schema):
    schema = wml_schema
    errors = []
    with zipfile.ZipFile(built_draft.output) as z:
        for name in z.namelist():
            if name.startswith("word/") and name.endswith(".xml") and "theme" not in name:
                root = etree.fromstring(z.read(name))
                for element in root.iter():
                    element.attrib.pop(MC + "Ignorable", None)
                if not schema.validate(root):
                    errors += [f"{name}:{e.line}: {e.message[:160]}" for e in list(schema.error_log)[:2]]
    assert errors == []


# ----- guards on the structure file ----------------------------------------------------------------

def test_a_draft_changed_after_analyze_is_refused(run_draft, tmp_path):
    run = run_draft()
    with zipfile.ZipFile(run.source, "a") as z:
        z.writestr("word/extra.txt", "x")
    with pytest.raises(StructureError, match="重新运行 analyze"):
        build_from_docx(run.structure, load_profile("bigc"), tmp_path / "again.docx")


def edited_structure(run, edit) -> None:
    """Rewrite structure.json from the data analyze wrote (each test starts from the original data)."""
    data = json.loads(run.structure.read_text(encoding="utf-8"))
    edit(data)
    run.structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")


def test_a_structure_with_the_wrong_number_of_blocks_is_refused(run_draft, tmp_path):
    run = run_draft()
    edited_structure(run, lambda data: data["blocks"].pop())
    with pytest.raises(StructureError, match="structure.json 有 55 个块，初稿现在有 56 个，对不上"):
        build_from_docx(run.structure, load_profile("bigc"), tmp_path / "again.docx")


def test_a_paragraph_given_a_table_role_and_a_table_given_a_paragraph_role_are_refused(run_draft, tmp_path):
    def paragraph_as_table(data):
        next(b for b in data["blocks"] if b["role"] == "body")["role"] = "table"

    run = run_draft()
    edited_structure(run, paragraph_as_table)
    with pytest.raises(StructureError, match="是段落，不能是 table"):
        build_from_docx(run.structure, load_profile("bigc"), tmp_path / "again.docx")
    run = run_draft()
    edited_structure(run, lambda data: next(b for b in data["blocks"] if b["kind"] == "table").update(role="body"))
    with pytest.raises(StructureError, match="是表格，不能是 body"):
        build_from_docx(run.structure, load_profile("bigc"), tmp_path / "again.docx")


def test_a_block_whose_kind_does_not_match_the_draft_is_refused(run_draft, tmp_path):
    run = run_draft()
    edited_structure(run, lambda data: data["blocks"][6].update(kind="table", role="table"))
    with pytest.raises(StructureError, match="第 7 个块和初稿对不上"):
        build_from_docx(run.structure, load_profile("bigc"), tmp_path / "again.docx")


def test_blocks_with_a_low_confidence_are_built_as_guessed_and_listed(make_draft, tmp_path):
    """A weak model or a new user cannot be relied on to confirm blocks: the guess is built and listed for checking."""
    from paiban_gou.analyze.docx_analyzer import analyze_docx

    analyze_docx(make_draft(), tmp_path / "s.json")
    result = build_from_docx(tmp_path / "s.json", load_profile("bigc"), tmp_path / "o.docx")
    assert result.problems == [] and (tmp_path / "o.docx").is_file()
    guessed = [w for w in result.warnings if w.kind == "guess"]
    assert len(guessed) == 1 and guessed[0].location == "第 40 个块"
    assert "按「二级标题」排了（置信度 0.5）" in guessed[0].message and "实验设置" in guessed[0].message
    data = json.loads((tmp_path / "s.json").read_text(encoding="utf-8"))
    data["blocks"][39]["confirmed"] = True  # accepting the analyzer's guess is a decision too
    (tmp_path / "s.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    again = build_from_docx(tmp_path / "s.json", load_profile("bigc"), tmp_path / "o2.docx")
    assert again.problems == [] and not [w for w in again.warnings if w.kind == "guess"]


def test_the_output_must_not_be_the_draft_or_the_structure_file(run_draft):
    run = run_draft()
    from paiban_gou.errors import BuildError

    for target in (run.source, run.structure):
        with pytest.raises(BuildError, match="覆盖原文件|覆盖"):
            build_from_docx(run.structure, load_profile("bigc"), target)


def test_unknown_list_names_are_refused(run_draft, tmp_path):
    run = run_draft()
    from paiban_gou.errors import BuildError

    with pytest.raises(BuildError, match="lists"):
        build_from_docx(run.structure, load_profile("bigc"), tmp_path / "x.docx", ["pictures"])


# ----- nothing is lost, nothing is emitted twice ---------------------------------------------------

def body_names(path: Path) -> list[str]:
    return [b.get(W + "name") for b in xml_of(path, "word/document.xml").iter(W + "bookmarkStart")]


def test_markers_between_blocks_are_carried_to_the_next_kept_block(run_draft):
    run = run_draft("body_markers")
    assert run.result.problems == [] and "loose" in body_names(run.output)
    body = xml_of(run.output, "word/document.xml").find(W + "body")
    start = next(i for i, c in enumerate(body) if c.tag == W + "bookmarkStart" and c.get(W + "name") == "loose")
    assert para_text(body[start + 1]) == "现有方法大致分为两类。" and body[start + 2].tag == W + "bookmarkEnd"


def test_a_paragraph_that_only_holds_an_anchor_is_kept_after_it_is_confirmed(run_draft):
    run = run_draft("anchor_paragraph", edits={"实验设置": "heading_3", "": "body"})
    assert [b.confidence for b in run.analysis.structure.blocks if b.text == "" and b.role == "body"] == [0.7]
    assert "anchor_only" in body_names(run.output) and run.result.problems == []


def test_a_body_child_that_is_no_block_stops_analyze_before_anything_is_written(make_draft, tmp_path):
    from paiban_gou.analyze.docx_analyzer import analyze_docx

    with pytest.raises(UnsupportedDocxError, match="正文的第 \\d+ 个子节点是 altChunk"):
        analyze_docx(make_draft("alt_chunk"), tmp_path / "s.json")
    assert not (tmp_path / "s.json").exists()


def test_a_symbol_list_with_a_note_and_a_second_table_keeps_every_block_once(run_draft):
    run = run_draft("symbols_with_note")
    assert run.analysis.structure.options.lists == ["symbols"] and run.result.problems == []
    roles = [(b.role, b.text) for b in run.analysis.structure.blocks if b.index in range(17, 23)]
    assert [r for r, _ in roles if r in ("symbol_table", "table")] == ["symbol_table", "table"]
    paragraphs = [para_text(p) for p in output_paragraphs(run.output)]
    assert paragraphs.count("表中单位均为国际单位。") == 1 and paragraphs.count("主要符号说明") == 1
    cells = [para_text(p) for t in xml_of(run.output, "word/document.xml").iter(W + "tbl") for p in t.iter(W + "p")]
    assert cells[:5] == ["符号", "含义", "单位", "N", "样本数"] and "召回率" in cells and cells.count("个") == 1
    assert len(data_tables(run.output)) == 3 and len(run.result.plans) == 12
    assert [w.kind for w in run.result.warnings] == ["comment", "cover", "table", "table", "equation"]  # the two-row header and the symbol reminder


def test_a_symbol_list_that_is_switched_off_is_left_out_whole_and_says_so(run_draft):
    run = run_draft("symbols_with_note", lists=["figures"])
    assert says([w for w in run.result.warnings if w.kind == "lists"][0].message, "主要符号说明", "第 18 个块", "symbols")
    paragraphs = [para_text(p) for p in output_paragraphs(run.output)]
    assert "表中单位均为国际单位。" not in paragraphs and len(data_tables(run.output)) == 1


def test_a_picture_and_its_caption_inside_the_abstract_stay_between_its_text_and_its_keywords(run_draft):
    run = run_draft("figure_in_abstract")
    styles = [style_of(p) for p in output_paragraphs(run.output)][:9]
    assert styles == ["Normal", "Heading1", "ThesisBody", "ThesisBody", "ThesisFigure", "FigureCaption", "ThesisKeywords", "Heading1", "ThesisBody"]
    assert run.result.problems == []


def test_a_block_that_is_not_emitted_exactly_once_stops_the_build_instead_of_losing_it(run_draft, monkeypatch):
    from paiban_gou.build import from_docx

    monkeypatch.setattr(from_docx._Builder, "simple_title", lambda self, item, key: None)  # the references title would vanish
    with pytest.raises(BuildError, match="内部错误：第 \\[44, 50\\] 个块没有恰好输出一次"):
        run_draft()


def test_no_section_property_of_the_draft_keeps_a_header_or_footer_reference(make_draft):
    from paiban_gou.build.from_docx import _drop_section_references

    doc = Document(str(make_draft()))
    sects = list(doc.element.body.iter(W + "sectPr"))
    assert len(sects) == 2 and all(s.find(W + "headerReference") is not None for s in sects)  # one in a paragraph, one at the end
    _drop_section_references(doc)
    assert not [n for n in doc.element.body.iter(W + "headerReference", W + "footerReference")]


# ----- headings and appendix: text changes keep the anchors -----------------------------------------

def appendix_draft(make_draft, tmp_path, replacement: str):
    from docx_samples import edit_part

    old = '<w:t xml:space="preserve">附录A 网络结构参数</w:t></w:r>'
    return edit_part(make_draft(), tmp_path / "a.docx", "word/document.xml", lambda xml: xml.replace(old, replacement, 1))


def test_an_appendix_title_in_the_heading_paragraph_keeps_its_link_and_bookmark(make_draft, run_source, tmp_path):
    path = appendix_draft(make_draft, tmp_path, '<w:t xml:space="preserve">附录A </w:t></w:r><w:bookmarkStart w:id="31" w:name="app_title"/>'
                          '<w:hyperlink w:anchor="_Toc1"><w:r><w:t>网络结构参数</w:t></w:r></w:hyperlink><w:bookmarkEnd w:id="31"/>')
    run = run_source(path)
    paragraphs = output_paragraphs(run.output)
    label = next(p for p in paragraphs if para_text(p) == "附录A")
    title = next(p for p in paragraphs if style_of(p) == "AppendixTitle")
    assert style_of(label) == "Heading1" and para_text(title) == "网络结构参数"
    assert [c.tag.split("}")[1] for c in title] == ["pPr", "bookmarkStart", "hyperlink", "bookmarkEnd"]
    assert "网络结构参数" in [plan.header_right for plan in run.result.plans] and run.result.problems == []


def test_an_appendix_written_in_two_paragraphs_gets_its_header_from_the_second(make_draft, run_source, tmp_path):
    path = appendix_draft(make_draft, tmp_path, '<w:t xml:space="preserve">附录A</w:t></w:r></w:p><w:p><w:r><w:t>网络结构参数</w:t></w:r>')
    run = run_source(path)
    roles = [b.role for b in run.analysis.structure.blocks if b.text in ("附录A", "网络结构参数")]
    assert roles == ["appendix_heading", "appendix_title"]
    assert [para_text(p) for p in output_paragraphs(run.output) if style_of(p) in ("Heading1", "AppendixTitle")][-3:] == ["附录A", "网络结构参数", "致谢"]
    assert "网络结构参数" in [plan.header_right for plan in run.result.plans] and "附录A" not in [plan.header_right for plan in run.result.plans]


def test_a_citation_in_the_title_of_an_appendix_is_refused_in_both_forms(make_draft, run_source, tmp_path):
    path = appendix_draft(make_draft, tmp_path, '<w:t xml:space="preserve">附录A 网络结构参数[1]</w:t></w:r>')
    with pytest.raises(BuildError, match="各级标题里不能有引用标注"):
        run_source(path)
    path = appendix_draft(make_draft, tmp_path, '<w:t xml:space="preserve">附录A</w:t></w:r></w:p><w:p><w:r><w:t>网络结构参数[1]</w:t></w:r>')
    with pytest.raises(BuildError, match="各级标题里不能有引用标注"):
        run_source(path)


def test_a_third_level_heading_without_a_second_level_one_is_refused(tmp_path):
    from docx_samples import append_xml, para

    from paiban_gou.analyze.docx_analyzer import analyze_docx

    doc = Document()
    append_xml(doc, para("第1章 绪论", style="Heading1", messy=False) + para("1.1.1 小节", style="Heading3", messy=False))
    doc.save(str(tmp_path / "t.docx"))
    analyze_docx(tmp_path / "t.docx", tmp_path / "s.json")
    with pytest.raises(BuildError, match="第 2 个块是三级标题，但它前面没有二级标题（缺少父级标题）"):
        build_from_docx(tmp_path / "s.json", load_profile("bigc"), tmp_path / "o.docx", partial=True)


def test_a_block_with_the_equation_role_that_holds_no_formula_is_refused(run_draft):
    run = run_draft()
    edited_structure(run, lambda data: next(b for b in data["blocks"] if b["text"] == "表中数据来自自建数据集。").update(role="equation"))
    with pytest.raises(BuildError, match="角色是公式（equation），但里面没有公式"):
        build_from_docx(run.structure, load_profile("bigc"), run.output.with_name("again.docx"))


# ----- the output file is replaced only after the checks ----------------------------------------------

@pytest.mark.parametrize("hook", ["verify_package", "selfcheck"])
def test_a_failed_check_leaves_an_existing_output_byte_for_byte_and_no_temporary_file(run_draft, monkeypatch, hook):
    from paiban_gou.build import from_docx

    run = run_draft()
    before = run.output.read_bytes()
    monkeypatch.setattr(from_docx, hook, lambda *args, **kwargs: ["注入的问题"])
    result = build_from_docx(run.structure, load_profile("bigc"), run.output)
    assert "注入的问题" in result.problems and result.written is False
    assert run.output.read_bytes() == before
    assert [p.name for p in run.output.parent.iterdir() if p.name.startswith(".")] == []


def test_a_failed_check_does_not_create_a_new_output_either(run_draft, monkeypatch, tmp_path):
    from paiban_gou.build import from_docx

    run = run_draft()
    monkeypatch.setattr(from_docx, "verify_package", lambda path: ["注入的问题"])
    target = tmp_path / "new" / "o.docx"
    result = build_from_docx(run.structure, load_profile("bigc"), target)
    assert result.written is False and not target.exists() and list(target.parent.iterdir()) == []


def test_a_good_build_replaces_an_older_output_and_leaves_no_temporary_file(run_draft, tmp_path):
    run = run_draft()
    run.output.write_bytes(b"old")
    assert build_from_docx(run.structure, load_profile("bigc"), run.output).written is True
    assert run.output.read_bytes() != b"old" and zipfile.is_zipfile(run.output)
    assert [p.name for p in run.output.parent.iterdir() if p.name.startswith(".")] == []


# ----- a formula that is too wide for the tab layout ---------------------------------------------------

def test_every_numbered_omml_formula_goes_into_the_three_column_table_and_the_wide_one_is_not_special(make_draft, run_source, tmp_path):
    from docx_samples import edit_part

    wide = edit_part(make_draft(), tmp_path / "wide.docx", "word/document.xml", lambda xml: xml.replace("<m:t>E=mc</m:t>", "<m:t>" + "x" * 40 + "</m:t>"))
    run = run_source(wide)
    assert run.result.problems == [] and [w.kind for w in run.result.warnings] == ["comment", "cover", "table", "equation"]
    body = xml_of(run.output, "word/document.xml").find(W + "body")
    tables = [t for t in body.iter(W + "tbl") if t.find(f".//{W}pStyle") is not None and
              t.find(f".//{W}pStyle").get(W + "val") == "ThesisEquationCell"]
    assert len(tables) == 2  # not only the wide one: a number beside the formula in a line would make it inline
    cells = tables[0].findall(f"{W}tr/{W}tc")
    assert [len(list(c.iter(M + "oMath"))) for c in cells] == [0, 1, 0] and para_text(cells[2]) == "（1-1）"
    assert all(len(list(t.iter(M + "oMathPara"))) == 1 for t in tables)  # a display formula alone in its cell
    assert len(list(body.iter(M + "oMath"))) == 3  # none lost
    equations = [para_text(p) for p in output_paragraphs(run.output) if style_of(p) == "ThesisEquation"]
    assert equations == ["\t\t（1-3）"]  # the one made with an equation object cannot be moved: it keeps the paragraph layout


@pytest.mark.parametrize("problem", ["symbols_with_note", "figure_in_abstract", "body_markers", "no_abstract", "no_keywords",
                                     "no_conclusion", "no_references", "no_acknowledgement"])
def test_the_variants_are_schema_valid_too(run_draft, wml_schema, problem):
    schema = wml_schema
    run = run_draft(problem)
    with zipfile.ZipFile(run.output) as z:
        for name in ("word/document.xml", "word/footnotes.xml", "word/styles.xml", "word/settings.xml"):
            root = etree.fromstring(z.read(name))
            for element in root.iter():
                element.attrib.pop(MC + "Ignorable", None)
            assert schema.validate(root), (name, [e.message[:200] for e in list(schema.error_log)[:3]])


def test_markers_before_a_dropped_block_travel_to_the_next_kept_block_and_the_last_ones_are_kept_at_the_end(tmp_path):
    from docx_samples import append_xml, para

    from paiban_gou.analyze.docx_analyzer import analyze_docx
    from paiban_gou.build.from_docx import _collect_items
    from paiban_gou.structure import load_structure

    doc = Document()
    markers = lambda n: f'<w:commentRangeStart w:id="{n}"/><w:bookmarkStart w:id="{n}" w:name="m{n}"/>'  # noqa: E731
    append_xml(doc, markers(1) + para("某大学论文", messy=False) + markers(2) + para("第1章 绪论", style="Heading1", messy=False)
               + para("正文。", messy=False) + '<w:commentRangeEnd w:id="1"/><w:bookmarkEnd w:id="1"/>')
    doc.save(str(tmp_path / "t.docx"))
    analyze_docx(tmp_path / "t.docx", tmp_path / "s.json")
    structure = load_structure(tmp_path / "s.json")
    data = json.loads((tmp_path / "s.json").read_text(encoding="utf-8"))
    assert [b["role"] for b in data["blocks"]] == ["discard", "heading_1", "body"]
    opened = Document(str(tmp_path / "t.docx"))
    blocks = [c for c in opened.element.body if c.tag in (W + "p", W + "tbl")]
    kept, dropped, trailing = _collect_items(structure, blocks, opened)
    names = lambda items: [(etree.QName(m).localname, m.get(W + "id")) for m in items]  # noqa: E731
    assert [i.index for i in kept] == [2, 3] and [i.index for i in dropped] == [1]
    assert names(kept[0].markers) == [("commentRangeStart", "1"), ("bookmarkStart", "1"), ("commentRangeStart", "2"), ("bookmarkStart", "2")]
    assert kept[1].markers == [] and dropped[0].markers == []
    assert names(trailing) == [("commentRangeEnd", "1"), ("bookmarkEnd", "1")]


def test_the_bookmark_of_a_heading_covers_the_whole_new_title_number_included(built_draft):
    paragraphs = {name: next(p for p in output_paragraphs(built_draft.output)
                             if any(b.get(W + "name") == name for b in p.iter(W + "bookmarkStart")))
                  for name in ("_Toc1", "_Toc2", "_Toc3")}
    expected = {"_Toc1": "第1章  绪论", "_Toc2": "1.1  研究背景", "_Toc3": "第2章  方法设计"}
    for name, p in paragraphs.items():
        kids = list(p)
        start = next(i for i, c in enumerate(kids) if c.tag == W + "bookmarkStart" and c.get(W + "name") == name)
        end = next(i for i, c in enumerate(kids) if c.tag == W + "bookmarkEnd" and c.get(W + "id") == kids[start].get(W + "id"))
        assert "".join(para_text(c) for c in kids[start + 1:end]) == expected[name], name


def test_the_dotted_number_warning_of_a_wide_formula_reaches_the_result(make_draft, run_source, tmp_path):
    from docx_samples import edit_part

    wide = edit_part(make_draft(), tmp_path / "wide.docx", "word/document.xml",
                     lambda xml: xml.replace("<m:t>E=mc</m:t>", "<m:t>" + "x" * 40 + "</m:t>").replace("(1-1)", "(1.1)"))
    run = run_source(wide)
    messages = [w.message for w in run.result.warnings if w.kind == "equation" and w.location]
    assert len(messages) == 1 and "(1.1) 用的是点号" in messages[0]
    cells = [para_text(p) for t in xml_of(run.output, "word/document.xml").iter(W + "tbl") for p in t.iter(W + "p")]
    assert "(1.1)" in cells


def test_a_note_in_front_of_the_symbol_table_belongs_to_the_symbol_list(run_draft):
    run = run_draft("symbols_note_first")
    assert run.analysis.structure.options.lists == ["symbols"] and run.result.problems == []
    body = xml_of(run.output, "word/document.xml").find(W + "body")
    flow = [(c.tag.split("}")[1], para_text(c) if c.tag == W + "p" else "") for c in body if c.tag in (W + "p", W + "tbl")]
    at = flow.index(("p", "主要符号说明"))
    assert flow[at + 1] == ("p", "下表按英文字母排列。") and flow[at + 2][0] == "tbl"  # title, note, symbol table
    assert sum(1 for kind, text in flow if text == "下表按英文字母排列。") == 1
    assert len(data_tables(run.output)) == 2  # the symbol table and the table of chapter 1


def test_a_heading_with_a_digit_in_its_words_is_numbered_but_a_sentence_with_a_number_stays_body_text(run_draft):
    run = run_draft("heading_digit_title", edits={"实验设置": "heading_3", "1.5 倍提升": "body"})
    headings = [para_text(p) for p in output_paragraphs(run.output) if style_of(p) in ("Heading1", "Heading2", "Heading3")]
    assert "1.3  3D模型" in headings and "1.5 倍提升" not in headings
    assert "1.5 倍提升" in [para_text(p) for p in output_paragraphs(run.output) if style_of(p) == "ThesisBody"]
    assert run.result.problems == []


def test_headings_toc_and_header_of_the_word_draft_output_keep_the_automatic_spacing(built_draft):
    out = built_draft.output
    for part in ("word/styles.xml", "word/document.xml"):
        root = xml_of(out, part)
        assert not list(root.iter(W + "autoSpaceDE")) and not list(root.iter(W + "autoSpaceDN")), part


# ----- small drafts: hand-typed heading numbers ------------------------------------------------------------

def test_hand_typed_numbers_are_removed_from_a_heading_that_has_a_soft_line_break(run_source, tmp_path):
    result = build_tiny(run_source, tmp_path, H1, broken("1.1 研究", "背景"),
                        broken("第二章 方法", "Methods"), broken("2.1 小节", "Section"))
    headings = [para_text(p) for p in out_paragraphs(result) if p.find(f"{W}pPr/{W}pStyle").get(W + "val").startswith("Heading")]
    assert headings == ["第1章  绪论", "1.1  研究\n背景", "第2章  方法\nMethods", "2.1  小节\nSection"]
    assert not [m for m in messages(result, "heading") if "手打编号" in m]


def test_a_heading_whose_number_cannot_be_removed_is_reported(run_source, tmp_path):
    result = build_tiny(run_source, tmp_path, H1, plain("1.2.3.4 过深的编号", style="Heading2"))
    found = [m for m in messages(result, "heading") if "手打编号" in m]
    assert len(found) == 1 and "第 2 个块" in found[0]


def test_a_heading_that_is_only_a_number_is_reported(run_source, tmp_path):
    result = build_tiny(run_source, tmp_path, H1, plain("第四章"), plain("正文。"))
    found = [m for m in messages(result, "heading") if "只有编号" in m]
    assert len(found) == 1 and "第 2 个块" in found[0] and "第四章" in found[0]


def test_a_second_level_heading_with_a_chinese_numeral_and_a_pause_mark_loses_that_number(run_source, tmp_path):
    from paiban_gou.analyze import docx_patterns as pat

    assert pat.strip_heading_number("一、绪论小标题", 2) == ("一、", "绪论小标题")
    assert pat.strip_heading_number("（一）绪论", 2) == ("（一）", "绪论")
    result = build_tiny(run_source, tmp_path, H1, plain("一、绪论小标题", style="Heading2"), plain("十二、另一节", style="Heading2"))
    headings = [para_text(p) for p in out_paragraphs(result) if p.find(f"{W}pPr/{W}pStyle").get(W + "val") == "Heading2"]
    assert headings == ["1.1  绪论小标题", "1.2  另一节"]
    assert not [m for m in messages(result, "heading") if "手打编号" in m]


# ----- small drafts: captions and cross references made by Word fields -------------------------------------

FIELD_NOTE = "更新域后 Word 会按 SEQ 重新算编号，自动改的文字会被覆盖"


def fld(instr: str, result: str, rpr: str = "") -> str:
    shown = f"<w:rPr>{rpr}</w:rPr>" if rpr else ""
    return (f'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> {instr} </w:instrText></w:r>'
            f'<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r>{shown}<w:t>{result}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>')


@pytest.mark.parametrize("caption", [
    run("表 ", messy=False) + fld("SEQ 表 \\* ARABIC", "1") + run(" 实验统计", messy=False),
    run("图 ", messy=False) + fld("STYLEREF 1 \\s", "2") + run("-", messy=False) + fld("SEQ 图 \\* ARABIC \\s 1", "1") + run(" 结构", messy=False),
])
def test_a_caption_made_by_word_with_a_seq_or_styleref_field_is_a_caption_and_is_reported(run_source, tmp_path, caption):
    blocks = analyzed(tmp_path, H1, plain("正文。"), para([caption], messy=False), plain("别的正文。"))
    assert blocks[3].role in ("table_caption", "figure_caption") and blocks[3].confidence >= 0.8
    result = build_tiny(run_source, tmp_path / "b", H1, plain("正文。"), para([caption], messy=False), plain("别的正文。")) \
        if (tmp_path / "b").mkdir() is None else None
    assert len([m for m in messages(result) if FIELD_NOTE in m]) == 1


def test_a_superscript_cross_reference_result_is_reported(run_source, tmp_path):
    sup = '<w:vertAlign w:val="superscript"/>'
    result = build_tiny(run_source, tmp_path, H1, para([run("见文献", messy=False) + fld("REF _Ref1 \\h", "[3]", sup) + run("。", messy=False)], messy=False))
    found = [m for m in messages(result) if "上标" in m and "更新域" in m]
    assert len(found) == 1 and "第 2 个块" in found[0]
    plain_ref = build_tiny(run_source, tmp_path / "p", H1, para([run("见", messy=False) + fld("REF _Ref1 \\h", "[3]") + run("。", messy=False)], messy=False)) \
        if (tmp_path / "p").mkdir() is None else None
    assert not [m for m in messages(plain_ref) if "上标" in m]


# ----- small drafts: landscape pages -----------------------------------------------------------------------

def section_end(w: int, h: int, orient: str = "") -> str:
    attr = f' w:orient="{orient}"' if orient else ""
    return f'<w:p><w:pPr><w:sectPr><w:pgSz w:w="{w}" w:h="{h}"{attr}/></w:sectPr></w:pPr><w:r><w:t>横向页最后一段。</w:t></w:r></w:p>'


@pytest.mark.parametrize("orient", ["landscape", ""])
def test_a_landscape_section_is_reported_with_its_blocks(run_source, tmp_path, orient):
    result = build_tiny(run_source, tmp_path, H1, section_end(16838, 11906, orient), plain("纵向正文。"))
    found = [str(w) for w in result.result.warnings if "横向" in w.message]
    assert len(found) == 1 and "第 1～2 个块" in found[0] and "纵向" in found[0]


def test_a_portrait_section_break_is_not_reported(run_source, tmp_path):
    result = build_tiny(run_source, tmp_path, H1, section_end(11906, 16838), plain("纵向正文。"))
    assert not [m for m in messages(result) if "横向" in m]


def test_a_landscape_last_section_is_reported(run_source, tmp_path):
    path = make(tmp_path, H1, plain("正文。"))
    doc = Document(str(path))
    section = doc.sections[0]
    from docx.enum.section import WD_ORIENT
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = section.page_height, section.page_width
    doc.save(str(path))
    result = run_source(path, partial=True, edits={})
    found = [str(w) for w in result.result.warnings if "横向" in w.message]
    assert len(found) == 1 and "第 1～2 个块" in found[0]


# ----- small drafts: fixed titles with a number, and text under the references -----------------------------

def test_a_numbered_conclusion_and_numbered_references_are_built_with_the_generated_titles(run_source, tmp_path):
    result = build_tiny(run_source, tmp_path, H1, plain("正文。"), plain("9 结论"), plain("结论正文。"),
                        plain("6 参考文献"), plain("[1] 作者. 题目[J]. 期刊, 2020."))
    titles = [para_text(p) for p in out_paragraphs(result) if p.find(f"{W}pPr/{W}pStyle").get(W + "val") == "Heading1"]
    assert "第2章  结论" in titles and "参考文献" in titles
    assert "第 3 个块" not in " ".join(messages(result, "heading"))  # the hand-typed 9 is a fixed title, not a heading to renumber


def test_a_note_under_the_references_can_be_discarded_and_the_build_goes_on(run_source, tmp_path):
    result = build_tiny(run_source, tmp_path, H1, *REFS, plain(NOTE), edits={NOTE: "discard"})
    texts = [para_text(p) for p in out_paragraphs(result)]
    assert NOTE not in texts and any(t.startswith("[2]") for t in texts)
    assert audit(result.structure, result.output, PROFILE) == []


def test_a_body_block_under_the_references_stays_in_its_place_as_body_text_with_a_warning(run_source, tmp_path):
    """The analyzer gives a note under the list "body" when it is unsure; refusing it stopped a weak model's run."""
    from paiban_gou.layout.styles import text_style_id

    run = build_tiny(run_source, tmp_path, H1, *REFS, plain(NOTE), edits={NOTE: "body"})
    assert run.result.problems == []
    texts = [(para_text(p), p.find(f"{W}pPr/{W}pStyle").get(f"{W}val")) for p in out_paragraphs(run) if para_text(p)]
    at = next(n for n, (text, _) in enumerate(texts) if text == NOTE)
    assert texts[at][1] == text_style_id("body") and texts[at - 1][0].startswith("[2]")
    warned = messages(run, "reference")
    assert any("第 5 个块" in m and "不是文献条目" in m and "按正文段落排在原位置" in m for m in warned)


def test_a_table_under_the_references_is_still_refused(run_source, tmp_path):
    from paiban_gou.errors import BuildError

    with pytest.raises(BuildError) as error:
        build_tiny(run_source, tmp_path, H1, *REFS, plain(NOTE), edits={NOTE: "table_caption"})
    message = str(error.value)
    assert "第 5 个块" in message and "reference_item" in message and "discard" in message and "body" in message


def test_references_numbered_by_word_get_one_hint_that_names_them(run_source, tmp_path):
    auto = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
    entries = [plain(f"作者{n}. 题目{n}[J]. 期刊, 2020.", extra_ppr=auto) for n in (1, 2, 3)]
    result = build_tiny(run_source, tmp_path, H1, plain("参考文献", style="Heading1"), *entries)
    found = [str(w) for w in result.result.warnings if w.kind == "reference" and "自动编号" in w.message]
    assert len(found) == 1 and "第 3～5 个块" in found[0] and "[1]" in found[0] and "[3]" in found[0]
    texts = [para_text(p) for p in out_paragraphs(result)]
    assert "[2]\t作者2. 题目2[J]. 期刊, 2020." in texts
    hand = build_tiny(run_source, tmp_path / "h", H1, *REFS) if (tmp_path / "h").mkdir() is None else None
    assert not [w for w in hand.result.warnings if "自动编号" in w.message]


# ----- small drafts: an empty draft ------------------------------------------------------------------------

def test_a_draft_without_any_content_is_refused_with_partial_too(run_source, tmp_path):
    from paiban_gou.errors import BuildError

    path = tmp_path / "empty.docx"
    Document().save(str(path))
    with pytest.raises(BuildError, match="初稿里没有任何正文内容"):
        run_source(path, partial=True, edits={})


# ----- small drafts: the group column of a table is merged, with a warning, and the audit still agrees -----

def _grouped_table() -> str:
    def row(*cells):
        body = "".join(f'<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p>'
                       f'{run(c, messy=False) if c else ""}</w:p></w:tc>' for c in cells)
        return f"<w:tr>{body}</w:tr>"

    return ('<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/>'
            '<w:gridCol w:w="2000"/></w:tblGrid>' + row("维度", "项目", "数量") + row("类别甲", "项一", "3") + row("", "项二", "4")
            + row("", "项三", "5") + row("类别乙", "项四", "6") + row("", "项五", "7") + "</w:tbl>")


def test_a_grouped_table_is_merged_with_a_warning_and_the_audit_agrees(run_source, tmp_path):
    from paiban_gou.build.docx_audit import audit
    from paiban_gou.profile import load_profile

    caption = para([rpr_run("", "表1 示例表")], messy=False)
    result = build_tiny(run_source, tmp_path, H1, plain("正文"), caption, _grouped_table(), edits={})
    table = Document(str(result.output)).element.body.find(W + "tbl")
    marks = [row.find(f"{W}tc/{W}tcPr/{W}vMerge") for row in table.findall(W + "tr")]
    assert [None if m is None else m.get(W + "val", "continue") for m in marks] == [None, "restart", "continue", "continue", "restart", "continue"]
    found = [m for m in messages(result) if "已和上方分组标签合并" in m]
    assert len(found) == 1 and says(found[0], "表 1-1", "第一列", "3 个空单元格", "合并")
    assert audit(result.structure, result.output, load_profile("bigc")) == []
