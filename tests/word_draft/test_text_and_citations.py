import pytest
from docx.oxml import parse_xml
from docx_samples import NS

from thesis_format.analyze.docx_reader import W, para_text
from thesis_format.build.docx_citations import has_citation, superscript_citations
from thesis_format.build.docx_text import (
    delete_range, insert_text_at_start, replace_text, segment_text, segments, set_bold, style_range,
)


def paragraph(*runs: str):
    return parse_xml(f"<w:wrapper {NS}><w:p><w:pPr><w:pStyle w:val='X'/></w:pPr>{''.join(runs)}</w:p></w:wrapper>")[0]


def r(text: str, rpr: str = "") -> str:
    return f'<w:r>{f"<w:rPr>{rpr}</w:rPr>" if rpr else ""}<w:t>{text}</w:t></w:r>'


def marks(p) -> list[tuple[str, str]]:
    """(text, "sup" | "") per run."""
    out = []
    for run in p.iter(W + "r"):
        sup = run.find(f"{W}rPr/{W}vertAlign") is not None
        out.append(("".join(t.text for t in run.iter(W + "t")), "sup" if sup else ""))
    return out


def shape(p) -> list[str]:
    """The non-text children of every run, in order: to see that nothing was lost, copied or moved."""
    return [c.tag.split("}")[1] for run in p.iter(W + "r") for c in run if c.tag not in (W + "rPr", W + "t")]


# ----- text editing ----------------------------------------------------------------------------

def test_delete_range_across_runs_keeps_the_rest_and_drops_emptied_runs():
    p = paragraph(r("第"), r("1章"), r("  绪论"))
    delete_range(p, 0, 5)
    assert para_text(p) == "绪论" and len(list(p.iter(W + "r"))) == 1


def test_delete_range_counts_a_tab_as_one_character_and_leaves_objects_alone():
    p = paragraph('<w:r><w:t>1.1</w:t></w:r><w:r><w:tab/></w:r><w:r><w:drawing/></w:r>', r("背景"))
    delete_range(p, 0, 4)
    assert para_text(p) == "背景" and p.find(f".//{W}drawing") is not None


def test_insert_text_goes_right_after_the_paragraph_properties():
    p = paragraph(r("正文"))
    insert_text_at_start(p, "第1章  ")
    assert para_text(p) == "第1章  正文" and p[0].tag == W + "pPr"


def test_replace_text_changes_the_words_inside_their_range_so_anchors_keep_their_places():
    p = paragraph('<w:bookmarkStart w:id="1" w:name="b"/>', '<w:commentRangeStart w:id="0"/>', r("致  谢"),
                  '<w:commentRangeEnd w:id="0"/>', '<w:bookmarkEnd w:id="1"/>')
    replace_text(p, "致谢")
    assert para_text(p) == "致谢"
    assert [c.tag.split("}")[1] for c in p] == ["pPr", "bookmarkStart", "commentRangeStart", "r", "commentRangeEnd", "bookmarkEnd"]


def test_replace_text_keeps_a_hyperlink_and_empties_the_other_pieces():
    p = paragraph('<w:hyperlink r:id="rId9"><w:r><w:t>参考</w:t></w:r></w:hyperlink>', r("文献"), '<w:r><w:tab/></w:r>')
    replace_text(p, "参考文献")
    assert para_text(p) == "参考文献" and p.find(W + "hyperlink") is not None and len(list(p.iter(W + "r"))) == 1


def test_replace_text_in_a_paragraph_without_text_writes_a_run():
    p = paragraph('<w:bookmarkStart w:id="1" w:name="b"/>')
    replace_text(p, "致谢")
    assert para_text(p) == "致谢" and p.find(W + "bookmarkStart") is not None


# ----- segments and bold -------------------------------------------------------------------------

def test_a_bookmark_does_not_end_a_segment_but_a_tab_a_break_a_field_and_a_picture_do():
    p = paragraph(r("[1"), '<w:bookmarkStart w:id="1" w:name="b"/>', r("]"), '<w:r><w:tab/></w:r>', r("甲"),
                  '<w:r><w:br/></w:r>', r("乙"), '<w:r><w:fldChar w:fldCharType="begin"/></w:r>', r("丙"),
                  '<w:r><w:drawing/></w:r>', r("丁"))
    assert [segment_text(s) for s in segments(p)] == ["[1]", "甲", "乙", "丙", "丁"]


def test_style_range_splits_runs_at_the_edges():
    p = paragraph(r("关键词：深度学习"))
    assert style_range(p, 0, 0, 4, set_bold) == 1
    assert [(t, bool(run.find(f"{W}rPr/{W}b") is not None)) for run in p.iter(W + "r")
            for t in ["".join(x.text for x in run.iter(W + "t"))]] == [("关键词：", True), ("深度学习", False)]


def test_set_bold_switches_an_explicit_not_bold_on():
    for off in ('<w:b w:val="0"/>', '<w:b w:val="false"/>', '<w:b w:val="off"/><w:bCs w:val="0"/>'):
        p = paragraph(r("关键词：", off))
        assert style_range(p, 0, 0, 4, set_bold) == 1
        run = p.find(f".//{W}r")
        assert run.find(f"{W}rPr/{W}b").get(W + "val") is None  # a plain <w:b/> is on
        assert [c.tag.split("}")[1] for c in run.find(W + "rPr")] == ["b", "bCs"]


# ----- citation marks --------------------------------------------------------------------------

def test_a_mark_in_one_run_is_split_out_and_made_superscript():
    p = paragraph(r("方法[1]，效果"))
    assert superscript_citations(p) == 1
    assert marks(p) == [("方法", ""), ("[1]", "sup"), ("，效果", "")]


def test_a_mark_spread_over_runs_is_joined_before_matching():
    p = paragraph(r("提出", "<w:b/>"), r("[2"), r(","), r("3]"), r("。"))
    assert superscript_citations(p) == 3
    assert marks(p) == [("提出", ""), ("[2", "sup"), (",", "sup"), ("3]", "sup"), ("。", "")]
    assert p.find(f".//{W}b") is not None  # the neighbour keeps its bold


def test_the_run_properties_of_a_split_run_are_kept_and_the_superscript_goes_last():
    p = paragraph(r("已有[12]提出", "<w:b/><w:i/><w:lang w:val='en-US'/>"))
    superscript_citations(p)
    mark_run = [x for x in p.iter(W + "r") if x.find(f"{W}rPr/{W}vertAlign") is not None][0]
    assert [c.tag.split("}")[1] for c in mark_run.find(W + "rPr")] == ["b", "i", "vertAlign", "lang"]


@pytest.mark.parametrize("text, marked", [
    ("见文献[1,3-5]。", ["[1,3-5]"]),
    ("见[1，3–5]", ["[1，3–5]"]),
    ("引用[1]15-19页", ["[1]15-19"]),
    ("共[1][2]两处", ["[1][2]"]),
    ("数组a[0]和范围[3-1]不是引用", []),
])
def test_matching_follows_the_citation_rules_of_the_markdown_path(text, marked):
    p = paragraph(r(text))
    superscript_citations(p)
    assert [t for t, flag in marks(p) if flag] == marked
    assert para_text(p) == text


def test_a_mark_that_is_already_superscript_is_left_alone_and_not_split():
    p = paragraph(r("见[1]处", "<w:vertAlign w:val='superscript'/>"))
    assert superscript_citations(p) == 0
    assert marks(p) == [("见[1]处", "sup")]  # one run, not three
    q = paragraph(r("[1]", "<w:vertAlign w:val='superscript'/>"))
    assert superscript_citations(q) == 0 and marks(q) == [("[1]", "sup")]


def test_a_tab_a_break_or_a_field_between_the_parts_means_it_is_not_one_mark():
    for barrier in ('<w:r><w:tab/></w:r>', '<w:r><w:br/></w:r>', '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'):
        p = paragraph(r("[1"), barrier, r("]"))
        assert superscript_citations(p) == 0, barrier


def test_a_mark_split_over_two_text_nodes_with_a_bookmark_between_is_found():
    p = paragraph(r("见[1"), '<w:bookmarkStart w:id="1" w:name="b"/>', '<w:bookmarkEnd w:id="1"/>', r("]处"))
    assert superscript_citations(p) == 2
    assert marks(p) == [("见", ""), ("[1", "sup"), ("]", "sup"), ("处", "")]
    assert [c.tag.split("}")[1] for c in p] == ["pPr", "r", "r", "bookmarkStart", "bookmarkEnd", "r", "r"]


@pytest.mark.parametrize("other", ["<w:tab/>", "<w:br/>", "<w:fldChar w:fldCharType='end'/>", "<w:drawing/>",
                                   "<w:footnoteReference w:id='1'/>", "<w:commentReference w:id='0'/>"])
def test_other_children_of_the_same_run_keep_their_order_and_number(other):
    """One run holds text, a non-text child and more text; the mark sits in the first text node."""
    p = paragraph(f"<w:r><w:rPr><w:b/></w:rPr><w:t>见[1]处</w:t>{other}<w:t>后[2]面</w:t></w:r>")
    before = shape(p)
    assert before == [other.strip("<>/ ").split()[0].replace("w:", "")]
    assert superscript_citations(p) == 2
    assert shape(p) == before  # the child was neither lost, copied nor moved
    assert [t for t, flag in marks(p) if flag] == ["[1]", "[2]"]
    assert para_text(p).replace("\t", "").replace("\n", "") == "见[1]处后[2]面"
    # every piece keeps the bold of the run it came from
    assert all(run.find(f"{W}rPr/{W}b") is not None for run in p.iter(W + "r"))


def test_the_non_text_child_goes_with_the_piece_it_followed():
    p = paragraph("<w:r><w:t>见[1]处</w:t><w:tab/><w:t>后</w:t></w:r>")
    superscript_citations(p)
    assert [(t, [c.tag.split("}")[1] for c in run if c.tag != W + "rPr"]) for run in p.iter(W + "r")
            for t in ["".join(x.text for x in run.iter(W + "t"))]] == [("见", ["t"]), ("[1]", ["t"]), ("处后", ["t", "tab", "t"])]


def test_has_citation():
    assert has_citation("研究背景[1]") and not has_citation("研究背景")
