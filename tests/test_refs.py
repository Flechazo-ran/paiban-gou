"""The shared rule for what is a reference to a figure, table or formula (build and check use it)."""
import pytest

from thesis_format.refs import REF_RE, mask_placeholders, placeholders, ref_parts


def found(text: str) -> list[str]:
    return [m.group(0) for m in REF_RE.finditer(mask_placeholders(text))]


@pytest.mark.parametrize("text, ref", [
    ("如公式（2-1）所示", "公式（2-1）"),
    ("见公式(3)", "公式(3)"),
    ("式（2-1）成立", "式（2-1）"),
    ("由式（2-1）得", "式（2-1）"),
    ("见式(3)", "式(3)"),
    ("如式2-1所示", "式2-1"),
    ("代入式（4）", "式（4）"),
    ("据式（4）", "式（4）"),
    ("按式（4）", "式（4）"),
    ("将式（4）展开", "式（4）"),
    ("把式（4）展开", "式（4）"),
    ("式（1）和式（2）", "式（1）"),
    ("式（1）与式（2）", "式（2）"),
    ("式（1）及式（2）", "式（2）"),
    ("式（1）或式（2）", "式（2）"),
    ("，式（5）", "式（5）"),
    ("结果：式（5）", "式（5）"),
    ("（式（5））", "式（5）"),
    ("的 式（5）", "式（5）"),
])
def test_formula_references(text, ref):
    assert ref in found(text)


@pytest.mark.parametrize("word", ["不等式", "等式", "算式", "向量式", "本式", "上式", "下式", "模式", "方式", "形式"])
def test_words_ending_in_shi_are_not_references(word):
    assert found(f"根据{word}（3）可知") == []
    assert found(f"{word}（3）成立") == []


def test_gongshi_itself_is_a_reference_wherever_it_stands():
    assert found("不等公式（3）") == ["公式（3）"]


def test_figures_and_tables_keep_working():
    assert found("如图3-1所示，见表A-2，图 1 和图1-2") == ["图3-1", "表A-2", "图 1", "图1-2"]
    assert found("见附表1和附图1，A表1") == []


def test_ref_parts():
    m = REF_RE.search("由式（2-1）得")
    assert ref_parts(m) == ("式", "2-1", True)
    assert ref_parts(REF_RE.search("见表 3-1"))[:1] == ("表",)


@pytest.mark.parametrize("text, masked_refs", [
    ("图1占位：总体框架流程图——见《图表绘制要求》", []),
    ("（图1占位：总体框架流程图，见表2-1）后面见图3-1", ["图3-1"]),
    ("(表2占位:数据见图1)", []),
    ("前文如图1-1所示。图2占位：流程图，见图1-1", ["图1-1"]),
    ("图 A-1 占位：附录图", []),
])
def test_placeholder_notes_are_not_references(text, masked_refs):
    assert found(text) == masked_refs
    assert len(mask_placeholders(text)) == len(text)


def test_placeholders_lists_the_notes():
    assert placeholders("（图1占位：甲）（表2占位：乙）") == [("图", "图1"), ("表", "表2")]
    assert placeholders("如图1所示") == []
