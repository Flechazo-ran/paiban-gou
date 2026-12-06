"""Structure tests for LaTeX to OMML conversion, driven by cases.yaml."""

from pathlib import Path

import pytest
import yaml
from lxml import etree

from thesis_format.math.latex_to_omml import UnsupportedMath, latex_to_omml
from thesis_format.math.omml import M_NS, W_NS

CASES = yaml.safe_load((Path(__file__).parent / "cases.yaml").read_text(encoding="utf-8"))
NS = {"m": M_NS, "w": W_NS}
OK_CASES = [c for c in CASES if c["expect"] == "ok"]
UNSUPPORTED_CASES = [c for c in CASES if c["expect"] == "unsupported"]


def _dump(root):
    return etree.tostring(root, pretty_print=True, encoding="unicode")


@pytest.mark.parametrize("case", OK_CASES, ids=lambda c: c["id"])
def test_converts_and_matches_structure(case):
    root = latex_to_omml(case["latex"])
    assert root.tag == f"{{{M_NS}}}oMath"
    assert case["checks"], "a case without checks would pass without proving anything"
    for xpath in case["checks"]:
        assert root.xpath(xpath, namespaces=NS), f"check failed: {xpath}\n{_dump(root)}"


@pytest.mark.parametrize("case", UNSUPPORTED_CASES, ids=lambda c: c["id"])
def test_unsupported_raises_with_node_and_latex(case):
    with pytest.raises(UnsupportedMath) as info:
        latex_to_omml(case["latex"])
    assert case["node"] in info.value.node
    assert info.value.latex == case["latex"]


def test_case_ids_are_unique():
    ids = [c["id"] for c in CASES]
    assert len(ids) == len(set(ids))


def test_unknown_environment_is_refused():
    with pytest.raises(UnsupportedMath) as info:
        latex_to_omml(r"\begin{tikzpicture} a \end{tikzpicture}")
    assert "tikzpicture" in info.value.node


def test_bare_ampersand_is_refused():
    with pytest.raises(UnsupportedMath):
        latex_to_omml(r"a & b")


def test_math_runs_use_cambria_math_and_text_runs_follow_body_font():
    root = latex_to_omml(r"x\text{abc}")
    fonts = root.xpath("/m:oMath/m:r[not(m:rPr/m:nor)]/w:rPr/w:rFonts/@w:ascii", namespaces=NS)
    assert fonts == ["Cambria Math"]
    assert root.xpath("/m:oMath/m:r[m:rPr/m:nor]", namespaces=NS)
    assert not root.xpath("/m:oMath/m:r[m:rPr/m:nor]/w:rPr", namespaces=NS)


def test_inline_style_puts_limits_at_the_side():
    root = latex_to_omml(r"\sum_{i=1}^{n} x_i", display=False)
    limits = root.xpath("/m:oMath/m:nary/m:naryPr/m:limLoc/@m:val", namespaces=NS)
    assert limits == ["subSup"]


def test_inline_style_keeps_limit_function_below_the_name():
    root = latex_to_omml(r"\lim_{x\to 0} f", display=False)
    check = "boolean(/m:oMath/m:func/m:fName/m:limLow[string(m:e)='lim' and string(m:lim)='x→0'])"
    assert root.xpath(check, namespaces=NS)


@pytest.mark.parametrize(
    "command",
    [
        r"\subset", r"\subseteq", r"\supset", r"\cup", r"\cap", r"\sim", r"\simeq",
        r"\implies", r"\Rightarrow", r"\Leftrightarrow", r"\iff", r"\leftarrow",
        r"\rightarrow", r"\mapsto", r"\to", r"\in", r"\notin", r"\ni", r"\neq",
        r"\leq", r"\geq", r"\ll", r"\gg", r"\approx", r"\equiv", r"\propto",
        r"\perp", r"\mid", r"\parallel", r"\pm", r"\mp", r"\vdash", r"\models",
        "<", ">", "=",
    ],
)
def test_nary_body_stops_at_relations_arrows_and_set_operators(command):
    root = latex_to_omml(rf"\sum_i a_i {command} b")
    assert root.xpath("string(/m:oMath/m:nary/m:e)", namespaces=NS) == "ai"
    assert root.xpath("string(/m:oMath/m:nary/following-sibling::*[last()])", namespaces=NS) == "b"
    assert root.xpath("count(/m:oMath/*)", namespaces=NS) == 3


@pytest.mark.parametrize(
    "command",
    [r"\cdot", r"\times", r"\div", r"\circ", r"\ast", r"\oplus", r"\otimes", r"\wedge",
     r"\vee", r"\cdots", r"\ldots", r"\setminus", r"\infty", r"\nabla"],
)
def test_nary_body_keeps_products_and_dots(command):
    root = latex_to_omml(rf"\sum_i a_i {command} b")
    assert root.xpath("count(/m:oMath/*)", namespaces=NS) == 1
