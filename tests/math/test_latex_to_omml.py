"""Structure tests for LaTeX to OMML conversion, driven by cases.yaml, and the real converter through the command line."""

import zipfile
from pathlib import Path

import pytest
import yaml
from lxml import etree

from paiban_gou.cli import main
from paiban_gou.math.latex_to_omml import UnsupportedMath, latex_to_omml
from paiban_gou.math.omml import M_NS, W_NS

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


# ----- the real converter through the command line ---------------------------------------------------------

# Nothing is faked here: the formulas below go through ``latex2mathml`` and the real mapping.
# (Fault injection with a fake converter lives in the other tests.)
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"

FRONT = """---
abstract: 摘要内容。
keywords: 甲；乙
abstract_en: Abstract text.
keywords_en: a; b
---
"""

BODY = r"""# 引言

先看行内求和 $\sum_{i=1}^{n} x_i$ 的结果，再看不支持的 $\binom{n}{k}$ 写法。

$$ \frac{a}{b} $$ {#eq:frac}

$$ \sum_{i=1}^{n} x_i $$ {#eq:sum}

$$ \binom{n}{k} $$ {#eq:bad}

$$ \sqrt[3{x} $$ {#eq:broken}

结束。
"""


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    work = tmp_path_factory.mktemp("real_math")
    (work / "t.md").write_text(FRONT + "\n" + BODY, encoding="utf-8")
    return work


def run_cli(work, capsys):
    assert main(["analyze", str(work / "t.md"), "-o", str(work / "s.json")]) == 0
    code = main(["build", str(work / "s.json"), "--school", "bigc", "-o", str(work / "o.docx")])
    out = capsys.readouterr()
    with zipfile.ZipFile(work / "o.docx") as z:
        root = etree.fromstring(z.read("word/document.xml"))
    return code, out, root


def text(element):
    return "".join(element.xpath(".//m:t/text() | .//w:t/text()", namespaces=NS))


def line_of(work, needle):
    return next(i for i, line in enumerate((work / "t.md").read_text(encoding="utf-8").split("\n"), 1) if needle in line)


def test_real_formulas_through_the_cli(built, capsys):
    code, out, root = run_cli(built, capsys)
    assert code == 0, out.err
    paragraphs = root.findall(f".//{{{W}}}p")

    # inline sum: limits beside the symbol, i=1 below, n above, x_i as the operand
    inline = next(p for p in paragraphs if p.xpath("w:r/w:t[contains(., '先看行内求和')]", namespaces=NS))
    nary = inline.xpath("m:oMath/m:nary", namespaces=NS)
    assert len(nary) == 1
    assert nary[0].xpath("string(m:naryPr/m:limLoc/@m:val)", namespaces=NS) == "subSup"
    assert text(nary[0].find(f"{{{M}}}sub")) == "i=1"
    assert text(nary[0].find(f"{{{M}}}sup")) == "n"
    assert text(nary[0].find(f"{{{M}}}e")) == "xi"
    assert inline.xpath("string(w:pPr/w:pStyle/@w:val)", namespaces=NS) == "ThesisBodyMath"

    # inline unsupported command: red source text, between the surrounding text, in order
    runs = [c for c in inline if c.tag in (f"{{{W}}}r", f"{{{M}}}oMath")]
    kinds = [("math" if r.tag.endswith("oMath") else text(r)) for r in runs]
    assert kinds == ["先看行内求和 ", "math", " 的结果，再看不支持的 ", r"$\binom{n}{k}$", " 写法。"]
    assert runs[3].xpath("string(w:rPr/w:color/@w:val)", namespaces=NS) == "FF0000"

    equations = [p for p in paragraphs if p.xpath("string(w:pPr/w:pStyle/@w:val)", namespaces=NS) == "ThesisEquation"]
    assert len(equations) == 2
    binom, broken = equations

    # numbered display formulas are in a three-column table (empty | formula as a display formula | number), so that
    # Word and WPS keep the display style (a formula beside a number on one line is laid out inline)
    tables = [t for t in root.findall(f".//{{{W}}}tbl") if t.xpath(".//w:pStyle[@w:val='ThesisEquationNumber']", namespaces=NS)]
    assert len(tables) == 2
    frac, summation = tables
    cells = [c.findall(f"{{{W}}}p") for c in frac.find(f"{{{W}}}tr").findall(f"{{{W}}}tc")]
    assert [len(c) for c in cells] == [1, 1, 1] and text(cells[2][0]) == "（1-1）"
    assert [c.tag.split("}")[1] for c in cells[1][0] if not c.tag.endswith("pPr")] == ["oMathPara"]
    f = frac.xpath(".//m:oMathPara/m:oMath/m:f", namespaces=NS)[0]
    assert (text(f.find(f"{{{M}}}num")), text(f.find(f"{{{M}}}den"))) == ("a", "b")

    # display sum: limits above and below
    assert summation.xpath("string(.//m:oMathPara/m:oMath/m:nary/m:naryPr/m:limLoc/@m:val)", namespaces=NS) == "undOvr"

    # display unsupported command and a malformed one: red source in the formula slot, number kept
    for paragraph, source, number in ((binom, r"$$\binom{n}{k}$$", "（1-3）"), (broken, r"$$\sqrt[3{x}$$", "（1-4）")):
        parts = [c for c in paragraph if not c.tag.endswith("pPr")]
        assert [("tab" if p.find(f"{{{W}}}tab") is not None else text(p)) for p in parts] == ["tab", source, "tab", number]
        assert parts[1].xpath("string(w:rPr/w:color/@w:val)", namespaces=NS) == "FF0000"
    assert all(p.getparent().tag == f"{{{W}}}body" for p in (binom, broken))  # failed formulas are not moved into the table


def test_warnings_name_the_lines(built, capsys):
    code, out, _ = run_cli(built, capsys)
    assert code == 0
    warned = [line for line in out.err.splitlines() if line.startswith("警告 [math]")]
    assert len(warned) == 3
    assert f"t.md:{line_of(built, '先看行内求和')}" in warned[0] and r"\binom{n}{k}" in warned[0]
    assert f"t.md:{line_of(built, '{#eq:bad}')}" in warned[1]
    assert f"t.md:{line_of(built, '{#eq:broken}')}" in warned[2]
    assert "自检通过" in out.out
