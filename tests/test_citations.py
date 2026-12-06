import pytest

from thesis_format.layout.citations import split_citations


@pytest.mark.parametrize(
    "text,expected",
    [
        ("解离作用[1]。", [("解离作用", False), ("[1]", True), ("。", False)]),
        ("作用[1,3-5]在", [("作用", False), ("[1,3-5]", True), ("在", False)]),
        ("作用[1，3–5]在", [("作用", False), ("[1，3–5]", True), ("在", False)]),
        ("过程[1]15-19。", [("过程", False), ("[1]15-19", True), ("。", False)]),
        ("没有引用", [("没有引用", False)]),
        ("数组 a[i] 和 [a,b]", [("数组 a[i] 和 [a,b]", False)]),
        ("[1][2]", [("[1][2]", True)]),  # neighbouring marks share one run
        ("见[1～3]。", [("见", False), ("[1～3]", True), ("。", False)]),
        ("数组 a[0] 和 b[01]", [("数组 a[0] 和 b[01]", False)]),
        ("[10]与[1,20]", [("[10]", True), ("与", False), ("[1,20]", True)]),
    ],
)
def test_split_citations(text, expected):
    assert split_citations(text) == expected



@pytest.mark.parametrize(
    "text,expected",
    [
        # every citation mark is a superscript, also right after the word 文献
        ("文献[12]提出", [("文献", False), ("[12]", True), ("提出", False)]),
        ("由文献[3,5]可知", [("由文献", False), ("[3,5]", True), ("可知", False)]),
        ("参考文献 [3-5] 中", [("参考文献 ", False), ("[3-5]", True), (" 中", False)]),
        ("文献[1]15-19提出", [("文献", False), ("[1]15-19", True), ("提出", False)]),
        ("某某等提出[12]。", [("某某等提出", False), ("[12]", True), ("。", False)]),
        ("文献综述[2]", [("文献综述", False), ("[2]", True)]),
        ("[5]在文献开头", [("[5]", True), ("在文献开头", False)]),
    ],
)
def test_every_citation_is_a_superscript_even_after_the_word_wenxian(text, expected):
    assert split_citations(text) == expected
