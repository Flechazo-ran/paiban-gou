"""P1's real latex_to_omml, through the command line, unpacked and inspected.

Nothing is faked here: the formulas below go through ``latex2mathml`` and P1's
mapping. (Fault injection with a fake converter lives in the other tests.)
"""
import zipfile

import pytest
from lxml import etree

from thesis_format.cli import main

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS = {"w": W, "m": M}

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

    # display fraction: numerator a over denominator b, between the two tabs, then the number
    equations = [p for p in paragraphs if p.xpath("string(w:pPr/w:pStyle/@w:val)", namespaces=NS) == "ThesisEquation"]
    assert len(equations) == 4
    frac, summation, binom, broken = equations
    f = frac.xpath("m:oMath/m:f", namespaces=NS)[0]
    assert (text(f.find(f"{{{M}}}num")), text(f.find(f"{{{M}}}den"))) == ("a", "b")
    assert [c.tag.split("}")[1] for c in frac if not c.tag.endswith("pPr")] == ["r", "oMath", "r", "r"]
    assert text(frac.findall(f"{{{W}}}r")[-1]) == "（1-1）"

    # display sum: limits above and below
    assert summation.xpath("string(m:oMath/m:nary/m:naryPr/m:limLoc/@m:val)", namespaces=NS) == "undOvr"

    # display unsupported command and a malformed one: red source in the formula slot, number kept
    for paragraph, source, number in ((binom, r"$$\binom{n}{k}$$", "（1-3）"), (broken, r"$$\sqrt[3{x}$$", "（1-4）")):
        parts = [c for c in paragraph if not c.tag.endswith("pPr")]
        assert [("tab" if p.find(f"{{{W}}}tab") is not None else text(p)) for p in parts] == ["tab", source, "tab", number]
        assert parts[1].xpath("string(w:rPr/w:color/@w:val)", namespaces=NS) == "FF0000"
    assert not root.findall(f".//{{{W}}}tbl")  # failed formulas are not moved into the wide-formula table


def test_warnings_name_the_lines(built, capsys):
    code, out, _ = run_cli(built, capsys)
    assert code == 0
    warned = [line for line in out.err.splitlines() if line.startswith("警告 [math]")]
    assert len(warned) == 3
    assert f"t.md:{line_of(built, '先看行内求和')}" in warned[0] and r"\binom{n}{k}" in warned[0]
    assert f"t.md:{line_of(built, '{#eq:bad}')}" in warned[1]
    assert f"t.md:{line_of(built, '{#eq:broken}')}" in warned[2]
    assert "自检通过" in out.out
