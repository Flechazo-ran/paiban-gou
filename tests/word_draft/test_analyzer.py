import os

import pytest
from docx import Document
from docx_samples import _SDT, append_xml, omath, para, run, tab
from tiny_drafts import H1, NOTE, REFS, TABLE, analyzed, plain

from paiban_gou.analyze.docx_analyzer import analyze_docx
from paiban_gou.analyze.docx_preflight import RevisionError, UnsupportedDocxError
from paiban_gou.analyze.docx_reader import W
from paiban_gou.errors import BuildError
from paiban_gou.structure import load_structure, sha256_of


def roles_of(structure):
    return {b.text: b.role for b in structure.blocks}


def tiny(tmp_path, *blocks_xml: str, name="t.docx"):
    """Analyze a small draft; the blocks are XML strings. Returns the Structure."""
    doc = Document()
    for xml in blocks_xml:
        append_xml(doc, xml)
    path = tmp_path / name
    doc.save(str(path))
    return analyze_docx(path, tmp_path / "s.json").structure


# ----- the compliant sample ----------------------------------------------------------------------

def test_roles_of_the_compliant_draft(analyzed_draft):
    roles = roles_of(analyzed_draft.analysis.structure)
    expected = {
        "摘 要": "discard", "关键词：深度学习；缺陷检测；注意力机制": "keywords",
        "ABSTRACT": "discard", "Keywords: deep learning; defect detection": "keywords_en",
        "第1章 绪论": "heading_1", "1.1 研究背景": "heading_2", "研究内容": "heading_2",
        "1.2.1 研究现状": "heading_3", "第二章 方法设计": "heading_1", "2.1 网络结构": "heading_2",
        "结论": "conclusion", "参考文献": "references_heading", "附录A 网络结构参数": "appendix_heading",
        "致 谢": "acknowledgement", "图1-1 整体技术路线[4]": "figure_caption", "表1-1 实验统计": "table_caption",
        "表中数据来自自建数据集。": "body", "表A-1 给出了各层的参数设置。": "body",
        "(1) 提出改进的检测网络；": "list_item", "自动编号的列表项。": "list_item",
    }
    for text, role in expected.items():
        assert roles[text] == role, text
    assert [b.role for b in analyzed_draft.analysis.structure.blocks if b.kind == "table"] == ["table"]
    assert [b.text[:6] for b in analyzed_draft.analysis.structure.blocks if b.role == "reference_item"] == [
        "[1] 张三", "[2] Li", "[3] 王五"]


def test_cover_toc_and_declaration_are_discarded_and_nothing_else_before_the_abstract(analyzed_draft):
    blocks = analyzed_draft.analysis.structure.blocks
    first_abstract = next(i for i, b in enumerate(blocks) if b.role == "abstract")
    assert all(b.role == "discard" for b in blocks[: first_abstract])  # the cover and its section break
    chapter_1 = next(i for i, b in enumerate(blocks) if b.text == "第1章 绪论")
    toc_title = next(i for i, b in enumerate(blocks) if b.text == "目 录")
    assert all(b.role == "discard" for b in blocks[toc_title:chapter_1])  # title, field entries, page break
    declaration = next(i for i, b in enumerate(blocks) if b.text == "独创性声明")
    assert all(b.role == "discard" for b in blocks[declaration:])
    assert blocks[declaration - 1].role == "body"  # the acknowledgement text, right before it


def test_equations_pictures_and_tables(analyzed_draft):
    blocks = analyzed_draft.analysis.structure.blocks
    assert [b.text for b in blocks if b.role == "equation"] == ["[公式] (1-1)", "[公式] （1-2）", "[公式] (1-3)"]
    assert [b.text for b in blocks if b.role == "figure"] == ["[图]"]
    assert all(b.kind == "paragraph" for b in blocks if b.role != "table")


def test_only_the_font_heading_needs_review_and_it_is_listed(analyzed_draft, tmp_path):
    structure = analyze_docx(analyzed_draft.source, tmp_path / "again.json").structure
    assert [(b.text, b.role) for b in structure.needs_review()] == [("实验设置", "heading_2")]
    assert [b.confidence for b in structure.blocks if b.text == "实验设置"] == [0.5]


def test_structure_file_records_source_hash_relative_path_and_one_based_positions(analyzed_draft, tmp_path):
    structure = analyze_docx(analyzed_draft.source, tmp_path / "sub" / "s.json").structure
    loaded = load_structure(tmp_path / "sub" / "s.json")
    assert loaded == structure
    assert structure.sha256 == sha256_of(analyzed_draft.source)
    assert structure.source == os.path.relpath(analyzed_draft.source, tmp_path / "sub").replace(os.sep, "/")
    assert [b.index for b in structure.blocks] == list(range(1, len(structure.blocks) + 1))
    assert [b.id for b in structure.blocks] == [b.index for b in structure.blocks]
    assert structure.options.lists == []


def test_notices_announce_comments(analyzed_draft):
    assert analyzed_draft.analysis.notices[0] == "初稿里有 1 条批注，批注会保留在副本里。"


def test_notices_announce_the_dropped_cover(analyzed_draft):
    assert analyzed_draft.analysis.notices[1:] == [
        "初稿开头第 1～5 个块（从「北京印刷学院」开始）当作封面、题名页，没有排进论文。给了学校模板（--template）时"
        "封面用模板的，否则请用学校的封面模板另做，交稿时放在最前面。"]


# ----- rules, one at a time ----------------------------------------------------------------------

def test_without_an_abstract_title_the_first_chapter_ends_the_cover_with_low_confidence(tmp_path):
    s = tiny(tmp_path, plain("某大学硕士论文"), plain("第1章 绪论", style="Heading1"), plain("正文内容。"))
    assert [(b.role, b.confidence) for b in s.blocks[:2]] == [("discard", 0.6), ("heading_1", 0.97)]


def test_a_draft_that_starts_with_the_abstract_has_no_cover(tmp_path):
    s = tiny(tmp_path, plain("摘要"), plain("本文研究缺陷检测。"), plain("关键词：缺陷；检测"))
    assert [b.role for b in s.blocks] == ["discard", "abstract", "keywords"]


def test_a_hand_made_toc_is_found_by_its_title_tabs_and_dot_leaders(tmp_path):
    s = tiny(
        tmp_path,
        plain("目录"),
        plain("第1章 绪论\t1"),
        plain("1.1 背景.........2"),
        plain("第1章 绪论", style="Heading1"),
        plain("正文。"),
    )
    assert [b.role for b in s.blocks] == ["discard", "discard", "discard", "heading_1", "body"]


def test_a_toc_field_marks_every_paragraph_inside_it(tmp_path):
    begin = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC \\o "1-3" </w:instrText></w:r>'
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"),
             f"<w:p>{begin}<w:r><w:t>没有样式也不像目录的一行</w:t></w:r></w:p>",
             '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>', plain("正文。"))
    assert [b.role for b in s.blocks] == ["heading_1", "discard", "discard", "body"]


def test_an_unfinished_toc_field_is_reported_and_discards_nothing(tmp_path):
    begin = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC </w:instrText></w:r>'
    doc = Document()
    append_xml(doc, plain("第1章 绪论", style="Heading1") + f'<w:p>{begin}<w:r><w:t>残留的一行</w:t></w:r></w:p>' + plain("正文。"))
    doc.save(str(tmp_path / "t.docx"))
    analysis = analyze_docx(tmp_path / "t.docx", tmp_path / "s.json")
    assert [b.role for b in analysis.structure.blocks] == ["heading_1", "body", "body"]
    assert any("目录域没有结束" in n for n in analysis.notices)


def test_symbol_table_follows_its_heading_and_turns_the_symbols_list_on(tmp_path):
    table = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>符号</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    s = tiny(tmp_path, plain("摘要"), plain("摘要内容。"), plain("关键词：甲；乙"), plain("主要符号说明"), table,
             plain("第1章 绪论", style="Heading1"), table)
    assert [(b.kind, b.role) for b in s.blocks[3:]] == [("paragraph", "heading_1"), ("table", "symbol_table"),
                                                         ("paragraph", "heading_1"), ("table", "table")]
    assert s.options.lists == ["symbols"]


def test_when_the_style_and_the_number_disagree_the_style_wins_with_a_low_confidence(tmp_path):
    s = tiny(tmp_path, plain("1.1 背景", style="Heading1"), plain("1.1 背景"))
    assert [(b.role, b.confidence) for b in s.blocks] == [("heading_1", 0.7), ("heading_2", 0.9)]


def test_sentences_that_look_like_numbering_or_captions_stay_body_text(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("3.5 倍的提升，效果显著。"),
             plain("图1-1 表明方法有效。以下说明原因，共有一百多字。" * 4), plain("图1-1所示为系统框图。"))
    assert [b.role for b in s.blocks] == ["heading_1", "body", "body", "body"]


def test_a_caption_pattern_is_only_trusted_next_to_its_picture_or_table(tmp_path):
    picture = '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="100" cy="100"/></wp:inline></w:drawing></w:r></w:p>'
    table = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>甲</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), picture, plain("图1-1 整体流程"), plain("表1-1 统计"), table,
             plain("图1-2 给出了结果"), plain("表1-2 说明了数据"))
    assert [(b.role, b.confidence) for b in s.blocks[1:]] == [
        ("figure", 0.9), ("figure_caption", 0.9), ("table_caption", 0.9), ("table", 0.95),
        ("figure_caption", 0.7), ("table_caption", 0.7)]  # the last two have no figure or table beside them


def test_a_caption_without_a_space_after_the_number_needs_review(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("图1-1整体流程"))
    assert [(b.role, b.confidence) for b in s.blocks[1:]] == [("figure_caption", 0.7)]


def test_a_number_that_does_not_continue_the_numbering_is_a_weak_heading(tmp_path):
    """Without a heading style "1.5 倍提升" and "3.5 倍的提升" are sentences, not sections 1.5 and 3.5."""
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("1.1 研究背景"), plain("1.5 倍提升"), plain("3.5 倍的提升"),
             plain("1.2 研究内容"), plain("1.2.1 研究现状"), plain("1.2.3 跳号的小节"))
    assert [(b.text, b.role, b.confidence) for b in s.blocks[1:]] == [
        ("1.1 研究背景", "heading_2", 0.9), ("1.5 倍提升", "heading_2", 0.6), ("3.5 倍的提升", "heading_2", 0.6),
        ("1.2 研究内容", "heading_2", 0.9), ("1.2.1 研究现状", "heading_3", 0.9), ("1.2.3 跳号的小节", "heading_3", 0.6)]
    assert [b.index for b in s.needs_review()] == [3, 4, 7]


def test_a_cover_search_stops_at_the_first_chapter_so_a_chapter_is_never_swallowed(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("本文的结果。"), plain("目录"), plain("第2章 方法", style="Heading1"),
             plain("方法的内容。"))
    assert [(b.role, b.confidence) for b in s.blocks] == [("heading_1", 0.97), ("body", 0.9), ("discard", 0.95), ("heading_1", 0.97), ("body", 0.9)]


def test_a_signature_table_on_the_old_declaration_page_is_discarded_with_the_page(tmp_path):
    table = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>作者签名</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("正文。"), plain("独创性声明"), plain("本人声明。"), table,
             plain("学位论文授权使用声明"), table, plain("致谢"), plain("感谢。"))
    assert [(b.kind, b.role) for b in s.blocks] == [
        ("paragraph", "heading_1"), ("paragraph", "body"), ("paragraph", "discard"), ("paragraph", "discard"), ("table", "discard"),
        ("paragraph", "discard"), ("table", "discard"), ("paragraph", "acknowledgement"), ("paragraph", "body")]


def test_an_appendix_title_longer_than_twelve_characters_is_still_an_appendix(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("附录A 网络结构参数及其详细取值的说明"), plain("附录中给出了更多的数据。"))
    assert [(b.role, b.confidence) for b in s.blocks[1:]] == [("appendix_heading", 0.95), ("body", 0.9)]


def test_a_fixed_title_beats_the_style_but_a_style_beats_a_number(tmp_path):
    """The design lets a fixed title name override the style (a Heading 1 "参考文献" is the references heading)."""
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("结论", style="Heading1"), plain("参考文献", style="Heading1"),
             plain("致谢", style="Heading1"), plain("其他标题", style="Heading1"))
    assert [b.role for b in s.blocks[1:]] == ["conclusion", "references_heading", "acknowledgement", "heading_1"]


def test_a_paragraph_that_only_holds_an_anchor_is_not_thrown_away(tmp_path):
    marker = '<w:p><w:bookmarkStart w:id="1" w:name="a"/><w:bookmarkEnd w:id="1"/></w:p>'
    field_end = '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), marker, field_end, "<w:p/>")
    assert [(b.role, b.confidence) for b in s.blocks[1:]] == [("body", 0.7), ("body", 0.7), ("discard", 0.95)]


def test_a_heading_without_its_parent_is_noticed():
    from paiban_gou.analyze.docx_analyzer import headings_without_parent

    roles = [(1, "heading_1"), (2, "heading_3"), (3, "heading_2"), (4, "heading_3"), (5, "conclusion"), (6, "heading_3")]
    assert headings_without_parent(roles) == [2, 6]


def test_the_notices_name_a_third_level_heading_without_a_second_level_one(tmp_path):
    doc = Document()
    append_xml(doc, plain("第1章 绪论", style="Heading1") + plain("1.1.1 小节", style="Heading3"))
    doc.save(str(tmp_path / "t.docx"))
    notices = analyze_docx(tmp_path / "t.docx", tmp_path / "s.json").notices
    assert any("第 2 个块是三级标题" in n and "缺少父级标题" in n for n in notices)


def test_references_with_and_without_hand_typed_numbers(tmp_path):
    numbered = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
    s = tiny(tmp_path, plain("参考文献"), plain("[1] 张三. 论文[J]. 期刊, 2020."), plain("王五. 自动编号的条目[J]. 期刊, 2021.", extra_ppr=numbered),
             plain("续行内容比较长的一行文字没有编号"))
    assert [(b.role, b.confidence) for b in s.blocks] == [("references_heading", 0.95), ("reference_item", 0.95),
                                                           ("reference_item", 0.85), ("reference_item", 0.7)]


def test_keywords_need_a_colon_outside_the_abstract_and_english_keywords_are_found(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("关键词的选取很重要，应当准确。"),
             plain("关键词：深度学习"), plain("Keywords: deep learning"))
    assert [b.role for b in s.blocks[1:]] == ["body", "keywords", "keywords_en"]


def test_appendix_declaration_and_acknowledgement_titles(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("附录 B：补充数据"), plain("内容。"), plain("致谢"), plain("感谢。"),
             plain("学位论文版权使用授权书"), plain("授权内容。"))
    assert [b.role for b in s.blocks] == ["heading_1", "appendix_heading", "body", "acknowledgement", "body", "discard", "discard"]


def test_a_one_line_formula_with_or_without_a_number_is_an_equation_and_inline_math_is_body(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"),
             para([tab() + omath() + tab() + run("(3-1)")], ppr=""), para([tab() + omath()], ppr=""),
             para([run("其中变量") + omath() + run("为输入。")], messy=False))
    assert [(b.role, b.confidence) for b in s.blocks[1:]] == [("equation", 0.95), ("equation", 0.9), ("body", 0.9)]


def test_an_embedded_object_that_is_not_an_equation_is_a_figure(tmp_path):
    visio = '<w:r><w:object><o:OLEObject ProgID="Visio.Drawing.15"/></w:object></w:r>'
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), para([visio], ppr=""))
    assert [(b.role, b.text) for b in s.blocks[1:]] == [("figure", "[对象]")]


def test_a_one_row_table_with_a_formula_and_a_number_is_an_equation(tmp_path):
    cell = lambda inner: f"<w:tc><w:p>{inner}</w:p></w:tc>"  # noqa: E731
    table = f'<w:tbl><w:tblPr/><w:tblGrid/><w:tr>{cell("")}{cell(omath())}{cell(run("(2-1)"))}</w:tr></w:tbl>'
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), table)
    assert (s.blocks[1].kind, s.blocks[1].role) == ("table", "equation")


def test_a_body_level_toc_content_control_is_discarded_but_another_one_is_refused(tmp_path):
    toc = _SDT.replace("<w:alias", '<w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj><w:alias')
    s = tiny(tmp_path, toc, plain("第1章 绪论", style="Heading1"))
    assert [b.role for b in s.blocks] == ["discard", "heading_1"]
    with pytest.raises(UnsupportedDocxError, match="内容控件"):
        tiny(tmp_path, _SDT, name="u.docx")


def test_a_paragraph_with_a_comment_anchor_but_no_text_is_not_thrown_away(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), '<w:p><w:commentRangeStart w:id="0"/><w:commentRangeEnd w:id="0"/></w:p>', "<w:p/>")
    assert [(b.role, b.confidence) for b in s.blocks[1:]] == [("body", 0.7), ("discard", 0.95)]


def test_tracked_changes_stop_analyze_before_any_file_is_written(make_draft, tmp_path):
    with pytest.raises(RevisionError):
        analyze_docx(make_draft("revisions"), tmp_path / "s.json")
    assert not (tmp_path / "s.json").exists()


def test_analyze_refuses_to_write_over_the_draft(make_draft):
    draft = make_draft()
    with pytest.raises(BuildError, match="覆盖原文件"):
        analyze_docx(draft, draft)


def test_problem_drafts_are_analyzed_with_notices(make_draft, tmp_path):
    analysis = analyze_docx(make_draft("heading_citation"), tmp_path / "s.json")
    assert any("标题" in n and "引用" in n for n in analysis.notices)
    analysis = analyze_docx(make_draft("no_abstract", name="n.docx"), tmp_path / "s2.json")
    assert [n for n in analysis.notices if n.startswith("没有识别到")] == [
        "没有识别到摘要。", "没有识别到关键词。", "没有识别到ABSTRACT。", "没有识别到KEYWORDS。"]
    analysis = analyze_docx(make_draft("textbox", name="t.docx"), tmp_path / "s3.json")
    assert any("文本框" in n for n in analysis.notices)


def test_the_short_line_under_a_stand_alone_appendix_label_is_the_appendix_title(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("附录A"), plain("网络结构参数"), plain("各层的参数见下表。"),
             plain("附录B 补充数据"), plain("这一行是正文。"))
    assert [(b.role, b.confidence) for b in s.blocks[1:]] == [
        ("appendix_heading", 0.95), ("appendix_title", 0.85), ("body", 0.9), ("appendix_heading", 0.95), ("body", 0.9)]
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("附录A"), plain("第2章 不是附录标题", style="Heading1"), name="b.docx")
    assert [b.role for b in s.blocks[1:]] == ["appendix_heading", "heading_1"]


def test_font_size_and_bold_only_ever_give_a_low_confidence_heading(tmp_path):
    sized = lambda size, text: f'<w:p><w:r><w:rPr><w:sz w:val="{size}"/></w:rPr><w:t>{text}</w:t></w:r></w:p>'  # noqa: E731
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), sized(36, "引言部分"), sized(30, "研究思路"),
             para([run("需要注意", b=True, messy=False)], messy=False), sized(36, "字很大但是一整句话。"),
             sized(36, "这一行字很大，而且很长很长很长很长很长很长很长很长很长很长很长很长很长很长，所以不会是标题"))
    assert [(b.role, b.confidence) for b in s.blocks[1:]] == [
        ("heading_1", 0.5), ("heading_2", 0.5), ("heading_3", 0.4), ("body", 0.9), ("body", 0.9)]
    assert [b.text for b in s.needs_review()] == ["引言部分", "研究思路", "需要注意"]


def test_a_heading_whose_words_begin_with_a_digit_is_a_heading_but_a_sentence_like_it_is_not_trusted(tmp_path):
    """"1.3 3D模型" continues the numbering; "1.5 倍提升" does not, although both have a digit-led title or number."""
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("1.1 研究背景"), plain("1.2 研究内容"), plain("1.3 3D模型"),
             plain("1.5 倍提升"), plain("1.4 4G 网络"), plain("2.5 倍的速度"))
    assert [(b.text, b.role, b.confidence) for b in s.blocks[1:]] == [
        ("1.1 研究背景", "heading_2", 0.9), ("1.2 研究内容", "heading_2", 0.9), ("1.3 3D模型", "heading_2", 0.9),
        ("1.5 倍提升", "heading_2", 0.6), ("1.4 4G 网络", "heading_2", 0.9), ("2.5 倍的速度", "heading_2", 0.6)]


def test_the_symbol_table_may_come_after_a_note_and_a_second_table_is_an_ordinary_table(tmp_path):
    table = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>符号</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    s = tiny(tmp_path, plain("摘要"), plain("摘要内容。"), plain("关键词：甲；乙"), plain("主要符号说明"), plain("下表按字母排列。"), table, table,
             plain("第1章 绪论", style="Heading1"), table)
    assert [(b.kind, b.role) for b in s.blocks[3:]] == [
        ("paragraph", "heading_1"), ("paragraph", "body"), ("table", "symbol_table"), ("table", "table"),
        ("paragraph", "heading_1"), ("table", "table")]
    assert s.options.lists == ["symbols"]


# ----- captions without a hyphen, next to their figure or table --------------------------------------------

def picture(tmp_path, png) -> str:
    """The XML of a paragraph with a picture (taken from a scratch document)."""
    scratch = Document()
    scratch.add_paragraph().add_run().add_picture(str(png))
    from lxml import etree
    return etree.tostring(scratch.element.body.find(W + "p"), encoding="unicode")


def test_a_table_caption_without_a_hyphen_next_to_its_table_is_a_caption_with_confidence_085(tmp_path):
    """The real draft: a bold "表1 实验统计" right above the table was a heading_3 with confidence 0.4."""
    blocks = analyzed(tmp_path, H1, para([run("表1 实验统计", b=True, messy=False)], messy=False), TABLE)
    assert (blocks[2].role, blocks[2].confidence) == ("table_caption", 0.85)


def test_a_figure_caption_without_a_hyphen_next_to_its_figure_is_a_caption(tmp_path, png):
    blocks = analyzed(tmp_path, H1, picture(tmp_path, png), plain("图 1 网络结构"))
    assert (blocks[3].role, blocks[3].confidence) == ("figure_caption", 0.85)


def test_a_caption_without_a_hyphen_that_is_not_next_to_a_figure_or_table_is_left_to_a_person(tmp_path):
    blocks = analyzed(tmp_path, H1, plain("正文。"), para([run("表1 实验统计", b=True, messy=False)], messy=False), plain("别的正文。"))
    assert blocks[3].role == "heading_3" and blocks[3].confidence < 0.8


def test_a_sentence_that_starts_like_a_loose_caption_next_to_a_table_is_not_a_caption(tmp_path):
    blocks = analyzed(tmp_path, H1, plain("表1 给出了各类缺陷的数量，可以看出划痕最多。"), TABLE)
    assert blocks[2].role == "body"


# ----- bold that is switched off ---------------------------------------------------------------------------

def test_a_bold_off_run_is_not_bold_for_the_font_hint(tmp_path):
    """``<w:b w:val="0"/>`` is "not bold": a short line with it is no heading_3."""
    off = '<w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>实验设置</w:t></w:r>'
    on = '<w:r><w:rPr><w:b w:val="1"/></w:rPr><w:t>实验设置</w:t></w:r>'
    assert analyzed(tmp_path, H1, para([off], messy=False))[2].role == "body"
    assert analyzed(tmp_path / "x", H1, para([on], messy=False))[2].role == "heading_3" if (tmp_path / "x").mkdir() is None else None


# ----- fixed titles that carry a chapter number ------------------------------------------------------------

@pytest.mark.parametrize("title, role", [("9 结论", "conclusion"), ("第五章 结论", "conclusion"), ("第五章  结  论", "conclusion"),
                                         ("5、结论", "conclusion"), ("6 参考文献", "references_heading"),
                                         ("7 致谢", "acknowledgement"), ("结论", "conclusion")])
def test_a_fixed_title_with_a_number_is_the_fixed_role_with_confidence_09(tmp_path, title, role):
    blocks = analyzed(tmp_path, H1, plain("正文。"), plain(title))
    assert blocks[3].role == role
    assert blocks[3].confidence == (0.95 if title == "结论" else 0.9)


# ----- text under the references that is no entry ----------------------------------------------------------

def test_a_note_under_the_references_is_body_with_confidence_05_not_a_reference_item(tmp_path):
    blocks = analyzed(tmp_path, H1, *REFS, plain(NOTE), plain("说明：以上文献按出现顺序排列。"), plain("注：[2] 为专著。"))
    assert [blocks[n].role for n in (3, 4)] == ["reference_item"] * 2
    for n in (5, 6, 7):
        assert (blocks[n].role, blocks[n].confidence) == ("body", 0.5), n


def test_a_reference_without_a_label_but_with_a_type_mark_or_a_list_number_is_still_an_entry(tmp_path):
    blocks = analyzed(tmp_path, H1, *REFS, plain("Smith J. Deep learning: a survey[J]. Nature, 2020."), plain("作者三. 题目：副标题[EB/OL]. 2021."))
    assert [blocks[n].role for n in (5, 6)] == ["reference_item"] * 2
