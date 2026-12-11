"""Each problem draft carries one known problem and must report exactly that one, nothing else.

``diagnostics(result)`` is the *whole* list of warnings as ``(kind, location, message)``, in order; the tests
compare it with the full expected list, so a warning that appears twice, moves or is added fails. The kind and the
location are compared exactly, the message by the facts it names (wording.same_findings).
"""
import json
import zipfile

import pytest
from docx import Document
from lxml import etree

from paiban_gou.analyze import docx_analyzer
from paiban_gou.analyze.docx_preflight import RevisionError, UnsupportedDocxError
from paiban_gou.analyze.docx_reader import W, para_text
from paiban_gou.build.from_docx import build_from_docx
from paiban_gou.errors import BuildError
from paiban_gou.profile import load_profile
from wording import same_findings, says

COMMENT = ("comment", "", ("1 条批注", "保留"))


#: the sample draft's cover: blocks 1-5, up to its 摘要 title
COVER = ("cover", "第 1～5 个块", ("封面", "没有排进", "封面模板"))


def table_header(n: int) -> tuple:
    return ("table", f"第 {n} 个块", ("表头按 2 行", "0 行", "核对"))


def formula_object(n: int) -> tuple:
    return ("equation", "", (f"第 {n} 个块", "公式对象", "核对"))


def diagnostics(result) -> list[tuple]:
    return [(w.kind, w.location, w.message) for w in result.warnings]


def paragraphs(path, style):
    root = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
    return [para_text(p) for p in root.iter(W + "p")
            if p.find(f"{W}pPr/{W}pStyle") is not None and p.find(f"{W}pPr/{W}pStyle").get(W + "val") == style]


def test_the_compliant_draft_reports_exactly_these_three_things(built_draft):
    assert same_findings(diagnostics(built_draft.result), [COMMENT, COVER, table_header(32), formula_object(36)])
    assert built_draft.result.problems == [] and built_draft.result.written


def test_a_citation_in_a_heading_is_an_error_that_names_the_heading_and_writes_nothing(run_draft, tmp_path):
    with pytest.raises(BuildError) as exc:
        run_draft("heading_citation")
    assert says(str(exc.value), "标题", "引用标注", "第 19 个块：1.1 研究背景[1]")
    assert not (tmp_path / "out.docx").exists()


def test_tracked_changes_stop_analyze_and_also_build(run_draft, make_draft, tmp_path, monkeypatch):
    with pytest.raises(RevisionError, match="插入 1 处，删除 1 处"):
        run_draft("revisions")
    # a structure.json made by hand (or an older analyze) must not get past build either
    monkeypatch.setattr(docx_analyzer, "preflight", lambda doc: [])
    source = make_draft("revisions", name="r.docx")
    structure = tmp_path / "r.json"
    docx_analyzer.analyze_docx(source, structure)
    monkeypatch.undo()
    with pytest.raises(RevisionError):
        build_from_docx(structure, load_profile("bigc"), tmp_path / "r_out.docx")


def test_duplicate_figure_numbers_are_numbered_again_and_the_shared_label_is_warned(run_draft):
    run = run_draft("duplicate_figure")
    assert same_findings(diagnostics(run.result), [
        COMMENT, COVER,
        ("renumber", "第 30、32 个块", ("「图1-1」", "两个以上的题注", "第 30、32 个块", "核对")),
        table_header(34), formula_object(38)])
    assert run.result.problems == []
    assert paragraphs(run.output, "FigureCaption") == ["图1-1 整体技术路线[4]", "图1-2 第二张图"]
    assert paragraphs(run.output, "TableCaption") == ["表1-1 实验统计"]


def test_a_content_control_is_refused_in_preflight_with_its_position(run_draft):
    with pytest.raises(UnsupportedDocxError) as exc:
        run_draft("unsupported_sdt")
    assert str(exc.value).startswith("第 20 个块是内容控件（w:sdt）")


def test_a_missing_abstract_gets_a_placeholder_unless_the_draft_is_partial(run_draft):
    run = run_draft("no_abstract")
    assert same_findings(diagnostics(run.result), [
        COMMENT, COVER,
        ("placeholder", "", ("缺少摘要", "红字占位", "补写")),
        ("placeholder", "", ("缺少ABSTRACT", "红字占位", "补写")),
        table_header(25), formula_object(29)])
    assert run.result.problems == [] and len(run.result.plans) == 11
    run = run_draft("no_abstract", partial=True)
    assert same_findings(diagnostics(run.result), [
        COMMENT, COVER,
        ("part", "", ("缺少摘要", "abstract、keywords", "跳过")),
        ("part", "", ("缺少ABSTRACT", "abstract_en、keywords_en", "跳过")),
        table_header(25), formula_object(29)])
    assert run.result.problems == [] and len(run.result.plans) == 9 and len(Document(str(run.output)).sections) == 9


def test_a_second_level_heading_in_an_appendix_is_an_error(run_draft):
    with pytest.raises(BuildError) as exc:
        run_draft("heading_in_appendix")
    assert says(str(exc.value), "第 50 个块", "二、三级标题", "附录、致谢")


def test_a_text_box_is_reported_and_its_text_and_format_are_left_alone(run_draft):
    run = run_draft("textbox")
    assert same_findings(diagnostics(run.result), [
        COMMENT, ("textbox", "第 20 个块", ("文本框", "没有套用格式", "检查")), COVER, table_header(33), formula_object(37)])
    document = zipfile.ZipFile(run.output).read("word/document.xml").decode()
    assert "文本框里的字" in document and '<w:sz w:val="40"/>' in document  # direct size kept inside the box


def test_a_text_box_is_not_a_picture_and_a_citation_in_it_is_not_touched(tmp_path, make_draft, run_source):
    path = make_draft("textbox")
    from docx_samples import edit_part

    edited = edit_part(path, tmp_path / "t.docx", "word/document.xml",
                       lambda xml: xml.replace("文本框里的字", "框里的[1]"))
    run = run_source(edited)
    root = etree.fromstring(zipfile.ZipFile(run.output).read("word/document.xml"))
    boxes = [t for t in root.iter(W + "t") if "框里的[1]" in (t.text or "")]
    assert boxes and all(t.getparent().find(f"{W}rPr/{W}vertAlign") is None for t in boxes)  # no superscript inside the box
    assert [b.role for b in run.analysis.structure.blocks if b.index == 20] == ["body"]  # not a figure


def test_a_picture_wider_than_the_text_block_is_reported_and_not_resized(run_draft):
    run = run_draft("wide_picture")
    assert same_findings(diagnostics(run.result), [
        COMMENT, COVER, ("picture", "第 31 个块", ("200 mm", "版心 150 mm", "没有改动", "缩小")), table_header(34), formula_object(38)])
    assert f'cx="{200 * 36000}"' in zipfile.ZipFile(run.output).read("word/document.xml").decode()


def test_a_gap_in_the_reference_numbers_is_reported_and_the_numbers_are_kept(run_draft):
    run = run_draft("reference_gap")
    assert same_findings(diagnostics(run.result), [
        COMMENT, COVER, table_header(32),
        ("reference", "第 47 个块", ("[4]", "[3]", "保留", "核对")), formula_object(36)])
    assert [t[:3] for t in paragraphs(run.output, "ThesisReference1")] == ["[1]", "[2]", "[4]"]


def test_a_chapter_number_that_differs_from_the_order_is_renumbered_with_a_warning(run_draft):
    run = run_draft("chapter_number_mismatch")
    assert same_findings(diagnostics(run.result), [
        COMMENT, COVER, table_header(32),
        ("heading", "第 37 个块", ("「第三章」", "「第2章」")),
        formula_object(36)])
    assert "第2章  方法设计" in paragraphs(run.output, "Heading1")


def test_a_comment_on_a_discarded_block_is_reported(make_draft, run_source):
    path = make_draft()
    doc = Document(str(path))
    doc.add_comment(doc.paragraphs[0].runs, text="封面上的批注", author="导师", initials="DS")  # a comment on the cover
    doc.save(str(path))
    result = run_source(path).result
    assert same_findings(diagnostics(result), [
        ("comment", "", ("2 条批注", "保留")),
        COVER,
        ("discard", "第 1 个块", ("丢弃", "批注")), table_header(32), formula_object(36)])
    assert result.problems == []


def test_partial_keeps_an_abstract_whose_keywords_were_thrown_away(make_draft, tmp_path):
    from paiban_gou.analyze.docx_analyzer import analyze_docx

    structure = tmp_path / "s.json"
    analyze_docx(make_draft(), structure)
    data = json.loads(structure.read_text(encoding="utf-8"))
    for block in data["blocks"]:
        if block["text"].startswith("关键词："):
            block["role"] = "discard"
        if block["text"] == "实验设置":
            block["role"], block["confirmed"] = "heading_3", True
    structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    default = build_from_docx(structure, load_profile("bigc"), tmp_path / "d.docx")
    assert same_findings(diagnostics(default), [
        COMMENT, COVER, ("placeholder", "", ("缺少摘要的关键词", "占位", "补写")), table_header(32), formula_object(36)])
    result = build_from_docx(structure, load_profile("bigc"), tmp_path / "o.docx", partial=True)
    assert same_findings(diagnostics(result), [
        COMMENT, COVER, ("part", "", ("缺少摘要的关键词", "keywords")), table_header(32), formula_object(36)])
    assert any("本文提出一种" in t for t in [para_text(p) for p in Document(str(tmp_path / "o.docx")).element.body.iter(W + "p")])


def test_a_draft_without_references_gets_a_placeholder_by_default_and_a_skip_warning_with_partial(run_draft):
    default = run_draft("no_references")
    assert same_findings(diagnostics(default.result), [
        COMMENT, COVER, ("placeholder", "", ("缺少参考文献", "红字占位", "补写")), table_header(32), formula_object(36)])
    assert len(default.result.plans) == 11
    run = run_draft("no_references", partial=True)
    assert same_findings(diagnostics(run.result), [
        COMMENT, COVER, ("part", "", ("缺少参考文献", "references_heading", "跳过")), table_header(32), formula_object(36)])
    assert run.result.problems == [] and len(run.result.plans) == 10  # the references section is not written
    assert "参考文献" not in [para_text(p) for p in Document(str(run.output)).element.body.iter(W + "p")]


def test_every_part_of_a_thesis_has_an_existence_check(tmp_path):
    """Each missing part is named; the default mode lists all of them in one error, partial gives one warning each."""
    from docx_samples import append_xml, para

    from paiban_gou.analyze.docx_analyzer import analyze_docx

    doc = Document()
    append_xml(doc, para("正文，没有标题。", messy=False))
    doc.save(str(tmp_path / "t.docx"))
    analysis = analyze_docx(tmp_path / "t.docx", tmp_path / "s.json")
    assert [n for n in analysis.notices if n.startswith("没有识别到")] == [
        f"没有识别到{x}。" for x in ("摘要", "关键词", "ABSTRACT", "KEYWORDS", "正文章节", "结论", "参考文献", "致谢")]
    # nothing in the draft is a heading, so the body is "in front of any heading": the draft cannot be built at all
    with pytest.raises(BuildError, match="前面没有标题"):
        build_from_docx(tmp_path / "s.json", load_profile("bigc"), tmp_path / "o.docx", partial=True)


def test_a_draft_that_starts_with_the_abstract_or_with_blank_lines_gets_no_cover_warning():
    from paiban_gou.build.from_docx import _cover_warnings
    from paiban_gou.structure import Block, Options, Structure

    def structure(*blocks):
        return Structure(source="x.docx", sha256="0", options=Options(lists=[]), blocks=[
            Block(id=n, kind="paragraph", index=n, role=role, text=text, confidence=1.0)
            for n, (role, text) in enumerate(blocks, start=1)])

    assert _cover_warnings(structure(("discard", "摘 要"), ("abstract", "本文……"))) == []
    assert _cover_warnings(structure(("discard", ""), ("discard", "目录"), ("discard", "第1章 绪论 1"))) == []
    assert _cover_warnings(structure(("heading_1", "第1章 绪论"))) == []
    [warning] = _cover_warnings(structure(("discard", "某某大学"), ("discard", ""), ("discard", "摘要")))
    assert warning.location == "第 1～2 个块"
