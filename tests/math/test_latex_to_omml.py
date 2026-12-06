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
