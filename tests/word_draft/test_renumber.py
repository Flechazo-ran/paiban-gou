"""Figures, tables and formulas are numbered again per chapter ("图5-1", "表A-1", "（2-1）"), and the references in the text follow;
the audit and the report of the renumbering."""
import zipfile

import pytest
from docx import Document
from docx_samples import _small_table, add_footnotes_part, append_xml, edit_part, footnote_ref, omath, para, run, tab
from tiny_drafts import H1, TABLE, build_tiny, messages, out_paragraphs, plain

from paiban_gou.analyze.docx_reader import W, para_text
from paiban_gou.build.docx_audit import audit
from paiban_gou.profile import load_profile
from wording import says

PROFILE = load_profile("bigc")
CAPTION_STYLES = ("TableCaption", "FigureCaption")


def chapter(n: int, *blocks: str) -> list[str]:
    return [para(f"第{n}章 章节{n}", style="Heading1", messy=False), *blocks]


def filler(upto: int) -> list[str]:
    """Chapters 1 .. upto, one sentence each."""
    return [xml for n in range(1, upto + 1) for xml in chapter(n, plain(f"第{n}章的内容。"))]


def picture(png) -> str:
    scratch = Document()
    scratch.add_paragraph().add_run().add_picture(str(png))
    from lxml import etree
    return etree.tostring(scratch.element.body.find(W + "p"), encoding="unicode")


def text_of(node) -> str:
    """The text of the w:t nodes below ``node`` (``itertext`` of a python-docx run lists the text twice)."""
    return "".join(t.text or "" for t in node.iter(W + "t"))


def fld(instr: str, result: str) -> str:
    return (f'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> {instr} </w:instrText></w:r>'
            f'<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>{result}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>')


def make(tmp_path, blocks, footnotes=None):
    doc = Document()
    for xml in blocks:
        append_xml(doc, xml)
    if footnotes:
        add_footnotes_part(doc, footnotes)
    path = tmp_path / "t.docx"
    doc.save(str(path))
    return path


def build(run_source, tmp_path, blocks, footnotes=None, edits=None):
    return run_source(make(tmp_path, blocks, footnotes), partial=True, edits={} if edits is None else edits)


def captions(result) -> list[str]:
    out = []
    for p in Document(str(result.output)).element.body.iterfind(W + "p"):
        style = p.find(f"{W}pPr/{W}pStyle")
        if style is not None and style.get(W + "val") in CAPTION_STYLES:
            out.append(para_text(p))
    return out


def body_texts(result) -> list[str]:
    out = []
    for p in Document(str(result.output)).element.body.iterfind(W + "p"):
        style = p.find(f"{W}pPr/{W}pStyle")
        if style is not None and style.get(W + "val") in ("ThesisBody", "ThesisBodyAfterTable", "ThesisBodyMath", "ThesisAppendixBody"):
            out.append(para_text(p))
    return out


def warnings(result, kind="renumber") -> list[str]:
    return [w.message for w in result.result.warnings if w.kind == kind]


def draft(png, body5: str = "", body6: str = "") -> list[str]:
    """Five chapters; chapter 5 has tables 1, 2 and figure 1, chapter 6 table 3 and figure 2, appendix A table 4."""
    return [
        *filler(4),
        *chapter(5, plain(body5 or "占位。"), plain("表1 实验统计") + TABLE, plain("表2 参数设置") + TABLE,
                 picture(png), plain("图1 网络结构")),
        *chapter(6, plain(body6 or "占位。"), plain("表3 对比实验") + TABLE, picture(png), plain("图2 实验结果")),
        plain("附录A 附加数据"), plain("表4 附录数据") + TABLE,
    ]


# ----- the new numbers ------------------------------------------------------------------------------

def test_captions_are_numbered_per_chapter_and_per_appendix(run_source, tmp_path, png):
    result = build(run_source, tmp_path, draft(png))
    assert captions(result) == ["表5-1 实验统计", "表5-2 参数设置", "图5-1 网络结构", "表6-1 对比实验", "图6-1 实验结果", "表A-1 附录数据"]
    summary = result.result.renumber.summary()
    assert says(summary, "重新编号", "4 个表题", "2 个图题", "0 个公式", "改了正文引用 0 处", "未改 0 处")


@pytest.mark.parametrize("old", ["表1实验统计", "表 1 实验统计", "表1  实验统计", "表1.1 实验统计", "表2-3 实验统计", "表2.3 实验统计", "表 2－3 实验统计"])
def test_every_way_of_writing_the_old_number_is_replaced_and_one_space_follows(run_source, tmp_path, old):
    blocks = [*filler(4), *chapter(5, plain(old) + TABLE)]
    result = build(run_source, tmp_path, blocks, edits=None)
    assert captions(result) == ["表5-1 实验统计"]


def test_a_caption_with_the_new_number_already_is_not_touched(run_source, tmp_path):
    blocks = [*filler(4), *chapter(5, plain("表5-1 实验统计") + TABLE, plain("见表5-1。"))]
    result = build(run_source, tmp_path, blocks)
    assert captions(result) == ["表5-1 实验统计"] and result.result.renumber.events == []
    assert says(result.result.renumber.summary(), "0 个表题", "0 个图题", "0 个公式", "改了正文引用 0 处", "未改 0 处")


def test_the_caption_number_is_replaced_inside_its_own_run_and_the_bookmark_stays_while_the_bold_is_cleared(run_source, tmp_path):
    caption = para(['<w:bookmarkStart w:id="7" w:name="_Ref7"/>', run("表", b=True, messy=False), run("1", b=True, messy=False),
                    '<w:bookmarkEnd w:id="7"/>', run(" 实验统计", messy=False)], messy=False)
    result = build(run_source, tmp_path, [*filler(4), *chapter(5, caption + TABLE)])
    p = next(p for p in Document(str(result.output)).element.body.iterfind(W + "p") if para_text(p).startswith("表5-1"))
    assert para_text(p) == "表5-1 实验统计"
    runs = [r for r in p.iter(W + "r") if r.find(W + "t") is not None]
    assert runs[0].find(f"{W}rPr/{W}b") is None and runs[1].find(f"{W}rPr/{W}b") is None  # a caption is not bold (spec 3.2)
    names = [c.tag for c in p if c.tag in (W + "bookmarkStart", W + "bookmarkEnd")]
    assert names == [W + "bookmarkStart", W + "bookmarkEnd"]
    start = p.find(W + "bookmarkStart")
    inside = []
    for sib in start.itersiblings():
        if sib.tag == W + "bookmarkEnd":
            break
        inside.append(text_of(sib))
    assert "".join(inside) == "表5-1"


# ----- the references in the text -------------------------------------------------------------------

def test_references_in_every_written_form_follow_the_new_numbers(run_source, tmp_path, png):
    body5 = "由表1和表2可知，图1显示了结果；表1、表3也相关，图2(a)是局部。"
    body6 = "对比如下：表1～表3与表1至表3各列出一次，表 1 和表4同。"
    result = build(run_source, tmp_path, draft(png, body5, body6))
    texts = body_texts(result)
    assert "由表5-1和表5-2可知，图5-1显示了结果；表5-1、表6-1也相关，图6-1(a)是局部。" in texts
    assert "对比如下：表5-1～表6-1与表5-1至表6-1各列出一次，表5-1 和表A-1同。" in texts
    report = result.result.renumber
    assert (report.refs_changed, report.refs_left) == (12, 0)
    first = next(e for e in report.events if e.kind == "引用")
    assert (first.old, first.new) == ("表1", "表5-1") and "由" in first.context


def test_a_chain_of_replacements_does_not_happen(run_source, tmp_path):
    """Old table 5 becomes 6-1 and old table 1 becomes 5-1; the text "表1" must not become "表5-1" and then "表6-1"."""
    blocks = [*filler(4), *chapter(5, plain("表1 甲") + TABLE, plain("见表1、表5和表5-1。")), *chapter(6, plain("表5 乙") + TABLE)]
    result = build(run_source, tmp_path, blocks)
    assert captions(result) == ["表5-1 甲", "表6-1 乙"]
    assert "见表5-1、表6-1和表5-1。" in body_texts(result)


def test_references_in_an_italic_run_keep_their_format_and_references_split_by_a_bookmark_keep_their_anchor(run_source, tmp_path, png):
    bold = para([run("见", messy=False), run("表1", i=True, messy=False), run("所示。", messy=False)], messy=False)
    split = para([run("再见表", messy=False), '<w:bookmarkStart w:id="9" w:name="anchor"/>', run("2", messy=False),
                  '<w:bookmarkEnd w:id="9"/>', run("所示。", messy=False)], messy=False)
    blocks = draft(png)
    blocks.insert(blocks.index(next(b for b in blocks if "占位" in b and "第" not in b)), bold + split)
    result = build(run_source, tmp_path, blocks)
    ps = {para_text(p): p for p in Document(str(result.output)).element.body.iterfind(W + "p")}
    p = ps["见表5-1所示。"]
    bold_run = next(r for r in p.iter(W + "r") if text_of(r) == "表5-1")
    assert bold_run.find(f"{W}rPr/{W}i") is not None
    q = ps["再见表5-2所示。"]
    start = q.find(W + "bookmarkStart")
    assert start.get(W + "name") == "anchor" and text_of(start.getnext()) == "5-2"


def test_the_formula_references_are_replaced_with_full_width_brackets(run_source, tmp_path):
    eq = lambda number: para([tab() + omath() + tab() + run(number)], ppr="")  # noqa: E731
    blocks = [*filler(1), *chapter(2, plain("前文。"), eq("(1)"), eq("（2）"), plain("由式(1)、式（2）、公式(1)、公式（2）和式1可得。"))]
    result = build(run_source, tmp_path, blocks)
    assert "由式（2-1）、式（2-2）、公式（2-1）、公式（2-2）和式（2-1）可得。" in body_texts(result)
    # a numbered formula is in a table: the number is in the last cell
    numbers = [para_text(t.findall(f"{W}tr/{W}tc")[2]) for t in Document(str(result.output)).element.body.iterfind(W + "tbl")
               if t.find(f".//{{http://schemas.openxmlformats.org/officeDocument/2006/math}}oMath") is not None]
    assert [n.strip() for n in numbers] == ["（2-1）", "（2-2）"]
    assert result.result.renumber.summary().startswith("重新编号：0 个表题、0 个图题、2 个公式")


def test_references_in_list_items_table_cells_and_footnotes_follow_too(run_source, tmp_path):
    cell_table = _small_table(["说明", "出处"], ["见表1", "如表1"])
    blocks = [*filler(4), *chapter(5, plain("表1 甲") + TABLE, plain("(1) 如表1所示；") + cell_table,
                                    para([run("带脚注。", messy=False), footnote_ref(1)], messy=False))]
    result = build(run_source, tmp_path, blocks, footnotes={1: "详见表1。"})
    texts = [para_text(p) for p in Document(str(result.output)).element.body.iter(W + "p")]
    assert "见表5-1" in texts and "如表5-1" in texts and "(1) 如表5-1所示；" in texts
    with zipfile.ZipFile(result.output) as z:
        assert "详见表5-1。" in z.read("word/footnotes.xml").decode("utf-8")
    assert {e.where for e in result.result.renumber.events if e.kind == "引用"} >= {"脚注 1"}


def test_headings_and_reference_entries_are_not_changed(run_source, tmp_path):
    blocks = [*filler(4), *chapter(5, plain("5.1 表1的设计", style="Heading2"), plain("表1 甲") + TABLE, plain("见表1。")),
              plain("参考文献", style="Heading1"), plain("[1] 张三. 表1 的研究[J]. 学报, 2020, 1(1): 1-2.")]
    result = build(run_source, tmp_path, blocks)
    out = [para_text(p) for p in Document(str(result.output)).element.body.iterfind(W + "p")]
    assert "5.1  表1的设计" in out
    assert any("张三. 表1 的研究" in t for t in out)
    assert "见表5-1。" in body_texts(result)


# ----- what must not be changed, and the warnings --------------------------------------------------

def test_a_label_written_twice_is_not_changed_in_the_text_and_is_warned_with_the_places(run_source, tmp_path):
    blocks = [*filler(4), *chapter(5, plain("表1 甲") + TABLE, plain("见表1和表2。")), *chapter(6, plain("表1 乙") + TABLE, plain("表2 丙") + TABLE)]
    result = build(run_source, tmp_path, blocks)
    assert captions(result) == ["表5-1 甲", "表6-1 乙", "表6-2 丙"]
    assert "见表1和表6-2。" in body_texts(result)
    found = [m for m in warnings(result) if "表1" in m and "两个以上" in m]
    assert len(found) == 1 and "第 10、14 个块" in found[0] and "引用" in found[0] and "第 12 个块" in found[0]
    assert (result.result.renumber.refs_changed, result.result.renumber.refs_left) == (1, 1)


def test_a_hyphenated_reference_that_may_be_a_range_is_left_and_warned(run_source, tmp_path):
    blocks = [*filler(4), *chapter(5, plain("表1 甲") + TABLE, plain("正文见表1-3的结果。")), *chapter(6, plain("表3 乙") + TABLE)]
    result = build(run_source, tmp_path, blocks)
    assert "正文见表1-3的结果。" in body_texts(result)
    assert any("表1-3" in m and "表1到表3" in m for m in warnings(result))
    assert result.result.renumber.refs_left == 1


def test_a_reference_with_a_label_that_does_not_exist_is_left_alone_silently(run_source, tmp_path):
    result = build(run_source, tmp_path, [*filler(4), *chapter(5, plain("表1 甲") + TABLE, plain("见表9和图3。"))])
    assert "见表9和图3。" in body_texts(result) and warnings(result) == []


def test_a_cross_reference_field_is_not_changed_and_is_warned(run_source, tmp_path):
    field = para([run("如", messy=False), fld("REF _Ref1 \\h", "表1"), run("所示。", messy=False)], messy=False)
    result = build(run_source, tmp_path, [*filler(4), *chapter(5, plain("表1 甲") + TABLE, field)])
    assert "如表1所示。" in body_texts(result)
    assert says(" ".join(warnings(result)), "交叉引用域", "核对")
    assert (result.result.renumber.refs_changed, result.result.renumber.refs_left) == (0, 1)


def test_a_caption_made_by_a_seq_field_is_not_renumbered_and_is_warned(run_source, tmp_path):
    caption = para([run("表 ", messy=False), fld("SEQ 表 \\* ARABIC", "1"), run(" 实验统计", messy=False)], messy=False)
    ref = para([run("见", messy=False), fld("REF _Ref2 \\h", "表 1"), run("。", messy=False)], messy=False)
    result = build(run_source, tmp_path, [*filler(4), *chapter(5, caption + TABLE, ref)])
    assert captions(result) == ["表 1 实验统计"]
    notes = warnings(result, "caption")
    assert any("SEQ" in m and "重新算编号" in m for m in notes)
    assert not any("编号格式与学校要求" in m for m in notes)
    assert any("SEQ" in m and "引用由 Word 交叉引用域生成" in m for m in warnings(result))


def test_the_old_warning_about_the_number_format_is_gone(run_source, tmp_path):
    result = build(run_source, tmp_path, [*filler(4), *chapter(5, plain("表1.1 实验统计") + TABLE)])
    assert not [w for w in result.result.warnings if "编号格式与学校要求" in w.message]


def test_a_second_number_without_the_word_is_reported_and_not_guessed(run_source, tmp_path):
    result = build(run_source, tmp_path, [*filler(4), *chapter(5, plain("表1 甲") + TABLE, plain("表2 乙") + TABLE, plain("见表1和2。"))])
    assert "见表5-1和2。" in body_texts(result)
    assert any("「表1」后面接着省略" in m for m in warnings(result))


def test_words_that_only_look_like_a_reference_are_left_alone(run_source, tmp_path):
    text = "见附表1和附图1，采用模式1与方式1，另见A表1。"
    result = build(run_source, tmp_path, [*filler(4), *chapter(5, plain("表1 甲") + TABLE, plain("图1 乙"), plain(text))])
    assert text in body_texts(result)


def test_the_text_nodes_of_a_field_result_are_found_again_after_their_proxies_were_freed():
    """lxml frees a proxy as soon as nothing refers to it; ``id()`` of a freed proxy is reused by the next one."""
    import gc

    from lxml import etree

    from paiban_gou.build.docx_renumber import _field_names
    from paiban_gou.build.docx_text import segments

    xml = para([run("如", messy=False), fld("REF _Ref1 \\h", "表1"), run("所示。", messy=False)], messy=False)
    p = etree.fromstring(xml.replace("<w:p>", f'<w:p xmlns:w="{W[1:-1]}">', 1))
    fields = _field_names(p)
    gc.collect()
    churn = [etree.SubElement(p, "junk") for _ in range(2000)]  # take over the addresses that were freed
    nodes = [t for seg in segments(p) for t in seg]
    in_ref = [t for t in nodes if t.text == "表1"]
    assert in_ref and all(fields.get(t) == {"REF"} for t in in_ref)
    assert all(fields.get(t) is None for t in nodes if t.text != "表1")
    del churn


def test_a_placeholder_note_is_not_taken_for_a_reference(run_source, tmp_path, png):
    text = "图1占位：总体框架流程图——见《图表绘制要求》"
    bracket = "（表1占位：对比数据，见图1）如图1所示。"
    result = build(run_source, tmp_path, [*filler(4), *chapter(5, plain("表1 甲") + TABLE, picture(png), plain("图1 乙"), plain(text), plain(bracket))])
    assert text in body_texts(result)  # the 图1 inside the note keeps its number
    assert "（表1占位：对比数据，见图1）如图5-1所示。" in body_texts(result)  # the reference after it follows


@pytest.mark.parametrize("word", ["不等式", "等式", "算式", "向量式", "本式", "上式", "下式"])
def test_words_that_end_in_shi_are_not_formula_references(run_source, tmp_path, word):
    eq = lambda number: para([tab() + omath() + tab() + run(number)], ppr="")  # noqa: E731
    blocks = [*filler(1), *chapter(2, plain("前文。"), eq("(1)"), eq("（2）"), plain(f"{word}（1）成立，由式（1）得。"))]
    result = build(run_source, tmp_path, blocks)
    assert f"{word}（1）成立，由式（2-1）得。" in body_texts(result)


# ----- captions numbered in any form -----------------------------------------------------------------------

@pytest.mark.parametrize("text", ["表1 实验统计", "表1-1 实验统计", "表 1-1 实验统计", "表1.1 实验统计", "表A-1 实验统计"])
def test_a_caption_number_in_any_form_becomes_the_number_of_the_school_without_the_old_warning(run_source, tmp_path, text):
    result = build_tiny(run_source, tmp_path, H1, plain(text), TABLE)
    assert not [m for m in messages(result) if "编号格式与学校要求" in m]
    assert "表1-1 实验统计" in [para_text(p) for p in out_paragraphs(result)]


# ----- the audit of the renumbering ------------------------------------------------------------------------

def test_the_audit_still_says_the_text_is_the_same_after_renumbering(run_source, tmp_path, png):
    result = build(run_source, tmp_path, draft(png, "由表1和表2可知，图1显示了结果。", "表1至表3同。"))
    assert audit(result.structure, result.output, PROFILE) == []


def test_the_audit_reports_a_reference_that_was_broken_and_a_caption_that_was_broken(run_source, tmp_path, png):
    result = build(run_source, tmp_path, draft(png, "由表1和表2可知，图1显示了结果。"))
    bad_ref = edit_part(result.output, tmp_path / "ref.docx", "word/document.xml", lambda x: x.replace("由表5-1和表5-2", "由表5-1和表5-3"))
    problems = audit(result.structure, bad_ref, PROFILE)
    assert len(problems) == 1 and "由表5-1和表5-3" in problems[0] and "由表5-1和表5-2" in problems[0]
    bad_caption = edit_part(result.output, tmp_path / "cap.docx", "word/document.xml", lambda x: x.replace("表6-1 对比实验", "表6-2 对比实验"))
    assert any("表6-2" in p for p in audit(result.structure, bad_caption, PROFILE))
    untouched = edit_part(result.output, tmp_path / "old.docx", "word/document.xml", lambda x: x.replace("由表5-1和表5-2", "由表1和表2"))
    assert audit(result.structure, untouched, PROFILE)  # an old number that was not replaced is a difference


# ----- the report of the renumbering -----------------------------------------------------------------------

def test_the_report_lists_every_change_with_its_block_and_old_and_new_label(run_source, tmp_path, png):
    result = build(run_source, tmp_path, draft(png, "由表1可知。"))
    lines = result.result.renumber.lines()
    assert any(l.startswith("[renumber] 第 11 个块: 表1 → 表5-1（表题）") for l in lines)
    ref = next(l for l in lines if "（引用）" in l)
    assert ref.startswith("[renumber] 第 10 个块: 表1 → 表5-1（引用）") and "由【表1】可知。" in ref
    assert len([l for l in lines if "（表题）" in l]) == 4 and len([l for l in lines if "（图题）" in l]) == 2


def test_the_command_prints_the_summary_and_writes_the_list_next_to_the_output(run_source, tmp_path, png, capsys):
    from paiban_gou.cli import main

    result = build(run_source, tmp_path, draft(png, "由表1可知。"))
    out = tmp_path / "cli_out.docx"
    code = main(["build", str(result.structure), "--school", "bigc", "-o", str(out), "--partial"])
    printed = capsys.readouterr()
    assert code == 0
    listing = tmp_path / "cli_out过程" / "cli_out.renumber.txt"
    assert says(printed.out, "4 个表题", "2 个图题", "0 个公式", "改了正文引用 1 处", "未改 0 处")
    assert str(listing) in printed.out
    assert "表1 → 表5-1" in listing.read_text(encoding="utf-8")
