import pytest

from thesis_format.analyze.markdown_analyzer import MdBlock
from thesis_format.build.numbering import number_blocks, split_appendix
from thesis_format.errors import MarkdownError
from thesis_format.profile import load_profile


def blk(index, role, text="", **kw):
    return MdBlock(index, "paragraph", role, text, **kw)


@pytest.fixture(scope="module")
def profile():
    return load_profile("bigc")


def test_headings_figures_tables_equations_and_references(profile):
    blocks = [
        blk(10, "heading_1", "引言"), blk(11, "heading_2", "背景"), blk(12, "heading_3", "细节"),
        blk(13, "heading_2", "目的"), blk(14, "figure", "图", ident="a"),
        blk(15, "table_caption", "表", ident="t"), blk(16, "equation", ident="e1"),
        blk(20, "heading_1", "方法"), blk(21, "figure", "图", ident="b"), blk(22, "equation", ident="e2"),
        blk(30, "conclusion", "结论"), blk(31, "heading_2", "小结"),
        blk(40, "appendix_heading", "附录A 数据"), blk(41, "figure", "图"), blk(42, "table_caption", "表", ident="u"),
        blk(50, "appendix_heading", "附录B"),
    ]
    num = number_blocks(blocks, profile)
    assert [num.labels[i] for i in (10, 11, 12, 13, 20, 30, 31)] == [
        "第1章", "1.1", "1.1.1", "1.2", "第2章", "第3章", "3.1",
    ]
    assert (num.labels[14], num.labels[15], num.labels[21]) == ("图1-1", "表1-1", "图2-1")
    assert (num.labels[16], num.labels[22]) == ("（1-1）", "（2-1）")
    assert num.refs == {
        "fig:a": "图1-1", "tbl:t": "表1-1", "eq:e1": "式（1-1）", "fig:b": "图2-1", "eq:e2": "式（2-1）",
        "tbl:u": "表A-1",
    }
    assert (num.labels[40], num.labels[41], num.labels[50]) == ("附录A", "图A-1", "附录B")


def test_single_equation_is_not_numbered(profile):
    blocks = [blk(1, "heading_1", "引言"), blk(2, "equation", ident="e")]
    num = number_blocks(blocks, profile)
    assert 2 not in num.labels and num.refs == {} and not num.equations_numbered


def test_symbol_heading_does_not_count_as_a_chapter(profile):
    blocks = [
        blk(1, "heading_1", "主要符号说明"), MdBlock(3, "table", "symbol_table", "t"),
        blk(5, "heading_1", "引言"),
    ]
    num = number_blocks(blocks, profile)
    assert 1 not in num.labels and num.labels[5] == "第1章"


def test_appendix_letters_must_be_in_order(profile):
    with pytest.raises(MarkdownError, match="应为附录B"):
        number_blocks([blk(1, "appendix_heading", "附录A"), blk(9, "appendix_heading", "附录C")], profile)


def test_split_appendix():
    assert split_appendix("附录A 数据表") == ("A", "数据表")
    assert split_appendix("附录B") == ("B", "")
