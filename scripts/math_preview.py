"""Write every formula in tests/math/cases.yaml into one docx for a visual check.

Open the result in WPS (and Word if available) and compare each rendered
formula with the LaTeX source printed above it.

Usage: uv run python scripts/math_preview.py [-o math_preview.docx]
"""

from __future__ import annotations

import argparse
from pathlib import Path

import yaml
from docx import Document
from docx.oxml.ns import qn as wqn
from docx.shared import Mm, Pt, RGBColor
from lxml import etree

from thesis_format.math.latex_to_omml import UnsupportedMath, latex_to_omml
from thesis_format.math.omml import NSMAP, qn

CASES_FILE = Path(__file__).resolve().parents[1] / "tests" / "math" / "cases.yaml"
RED = RGBColor(0xC0, 0x00, 0x00)


def add_note(document, text, color=None, size=10, bold=False, font=None):
    paragraph = document.add_paragraph()
    run = paragraph.add_run(text)
    run.font.size = Pt(size)
    run.bold = bold or None
    if color is not None:
        run.font.color.rgb = color
    if font is not None:
        run.font.name = font
    return paragraph


def add_formula(document, omath):
    """Put an m:oMath into its own paragraph as a centred display equation."""
    paragraph = document.add_paragraph()
    display = etree.Element(qn("oMathPara"), nsmap=NSMAP)
    display.append(omath)
    paragraph._p.append(display)


def build_preview(cases, path):
    document = Document()
    section = document.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    normal = document.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.element.rPr.rFonts.set(wqn("w:eastAsia"), "宋体")

    document.add_heading("LaTeX 转 Word 公式：渲染预览", level=1)
    add_note(document, "每组三行：编号和说明，LaTeX 原文，渲染出来的公式。红字表示没有渲染出公式。")

    stats = {"ok": 0, "unsupported": 0, "unexpected": 0}
    for index, case in enumerate(cases, start=1):
        add_note(document, f"{index}. {case['id']}：{case['note']}", size=11, bold=True)
        add_note(document, case["latex"], color=RGBColor(0x55, 0x55, 0x55), size=9, font="Consolas")
        expected_ok = case["expect"] == "ok"
        try:
            omath = latex_to_omml(case["latex"])
        except UnsupportedMath as exc:
            if expected_ok:
                stats["unexpected"] += 1
                add_note(document, f"转换失败（不应该失败）：{exc}", color=RED)
            else:
                stats["unsupported"] += 1
                add_note(document, f"预期不支持，已报错：{exc.node}", color=RED)
            continue
        add_formula(document, omath)
        if expected_ok:
            stats["ok"] += 1
        else:
            stats["unexpected"] += 1
            add_note(document, "预期不支持，但转换成功了", color=RED)

    document.save(str(path))
    return stats


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("-o", "--output", default="math_preview.docx", type=Path)
    args = parser.parse_args(argv)
    cases = yaml.safe_load(CASES_FILE.read_text(encoding="utf-8"))
    stats = build_preview(cases, args.output)
    print(
        f"wrote {args.output}: {stats['ok']} formulas, "
        f"{stats['unsupported']} expected-unsupported, {stats['unexpected']} unexpected"
    )
    return 1 if stats["unexpected"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
