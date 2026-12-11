"""Layout assertions on the LibreOffice rendering (a regression baseline, not a stand-in for Word or WPS).

Written without having seen LibreOffice's output: every threshold and every way of reading the PDF below is
"to be confirmed on the first CI run". Open the uploaded PDFs next to a failing assertion before changing it.
"""
import re

import pytest

from pdf_helpers import MM, equation_rows, footer_number, formula_clipping, header_right, horizontal_rules, ink_pixels, pages_with, title_tops

pytestmark = pytest.mark.render

LEFT = "北京印刷学院硕士学位论文"
TITLE_TOLERANCE_PT = 2.5


def squeeze(texts):
    """Drop consecutive repeats: a part that spans several pages shows its header text once."""
    out = []
    for t in texts:
        if not out or out[-1] != t:
            out.append(t)
    return out


def check_page_numbers(doc):
    assert footer_number(doc[0]) is None  # page 1 is the blank cover page: no page number
    numbers = [footer_number(page) for page in list(doc)[1:]]
    assert None not in numbers, f"pages without a readable page number: {[n + 2 for n, v in enumerate(numbers) if v is None]}"
    kinds = [kind for kind, _ in numbers]
    front = kinds.index("arabic")
    assert set(kinds[:front]) == {"roman"} and set(kinds[front:]) == {"arabic"}, kinds
    assert [v for _, v in numbers[:front]] == list(range(1, front + 1))  # I, II, III ...
    assert [v for _, v in numbers[front:]] == list(range(1, len(numbers) - front + 1))  # 1, 2, 3 ...
    return front + 1  # the index of the first Arabic page in the whole document


def check_headers(doc, plans):
    assert header_right(doc[0], LEFT) is None  # page 1 is the blank cover page: no header
    rights = [header_right(page, LEFT) for page in list(doc)[1:]]
    assert None not in rights, f"pages without the school header: {[n + 2 for n, v in enumerate(rights) if v is None]}"
    assert squeeze(rights) == squeeze([plan.header_right.replace(" ", "") for plan in plans[1:]])


def check_chapter_titles(doc, minimum):
    tops = title_tops(doc)
    assert len(tops) >= minimum, tops
    assert len({page for page, _ in tops}) == len(tops)  # every chapter starts its own page
    heights = [y for _, y in tops]
    assert max(heights) - min(heights) <= TITLE_TOLERANCE_PT, tops


def test_markdown_page_numbers(markdown_pdf):
    front = check_page_numbers(markdown_pdf)
    assert front >= 6  # abstract, abstract in English, contents, two lists, symbols
    assert title_tops(markdown_pdf)[0][0] == front  # chapter 1 is the first page with an Arabic number


def test_markdown_headers_follow_the_sections(markdown_pdf, markdown_plans):
    check_headers(markdown_pdf, markdown_plans)


def test_markdown_chapter_titles_start_at_the_same_height(markdown_pdf):
    check_chapter_titles(markdown_pdf, 4)


def test_markdown_contents_and_lists_are_filled(markdown_pdf):
    contents = [p for p in markdown_pdf if header_right(p, LEFT) == "目录"]
    text = "".join("".join(p.get_text("text").split()) for p in contents)
    assert "请右键更新域以生成目录" not in text
    assert "第1章" in text and "引言" in text and re.search(r"\d", text)
    figures = "".join("".join(p.get_text("text").split()) for p in markdown_pdf if header_right(p, LEFT) == "图清单")
    assert "请右键更新域以生成清单" not in figures and "图1-1" in figures


def test_markdown_three_line_table_rules(markdown_pdf):
    body = [n for n in pages_with(markdown_pdf, "表3-1数据集") if header_right(markdown_pdf[n], LEFT) == "实验与分析"]
    assert body, "the caption of 表3-1 was not found on a page of the chapter"
    page = markdown_pdf[body[0]]
    caption_y = page.search_for("表3-1")[0].y0
    below = [thickness for y, thickness in horizontal_rules(page) if y > caption_y]
    assert len(below) >= 3
    assert below[:3] == pytest.approx([1.5, 0.5, 1.5], abs=0.2)  # top, header and bottom rule


def test_markdown_both_declarations_are_on_the_last_page(markdown_pdf):
    last = "".join(markdown_pdf[-1].get_text("text").split())
    assert "独创性声明" in last and "学位论文授权使用声明" in last and "导师签名" in last
    assert pages_with(markdown_pdf, "导师签名") == [markdown_pdf.page_count - 1]


def test_markdown_fonts_are_the_mapped_open_fonts(markdown_pdf):
    names = {font[3] for page in markdown_pdf for font in page.get_fonts()}
    for expected in ("NotoSerifCJK", "NotoSansCJK", "LiberationSerif"):
        assert any(expected in name for name in names), (expected, sorted(names))


MIN_FORMULA_INK_PIXELS = 30  # a blank area has 0 dark pixels at 100 dpi; a formula has hundreds


def check_formulas_are_drawn(doc, labels):
    """Every display equation has its number as text and something drawn where the formula stands.

    LibreOffice turns the formulas into Math objects, which the PDF holds as vector paths or glyphs that do not
    come out as text, so the check looks at the pixels. Without the Math module the formula area is empty.
    """
    rows = equation_rows(doc)
    found = [label for _, label, _ in rows]
    assert found == labels, found
    blank = [(page + 1, label) for page, label, area in rows if ink_pixels(doc[page], area) < MIN_FORMULA_INK_PIXELS]
    assert not blank, f"the formula area is empty (page, number): {blank}"


def test_markdown_formulas_are_drawn(markdown_pdf):
    check_formulas_are_drawn(markdown_pdf, ["（2-1）", "（2-2）", "（2-3）"])
    text = "".join(p.get_text("text") for p in markdown_pdf)
    print("formula characters found as text:", [c for c in "∑μσα" if c in text])  # extra information, not asserted


def formula_column_edges(docx_path, profile) -> dict[str, float]:
    """Number -> right edge (mm from the page's left edge) of the formula column, for each formula set in a table."""
    from docx import Document
    from docx.oxml.ns import qn
    from paiban_gou.layout.xmlutil import text_of

    left = profile.page.margin_left.mm() + profile.page.gutter.mm()
    edges = {}
    for table in Document(str(docx_path)).element.body.findall(qn("w:tbl")):
        cells = table.findall(".//" + qn("w:tc"))
        if not table.xpath(".//w:pStyle[@w:val='ThesisEquationNumber']"):
            continue
        widths = [int(g.get(qn("w:w"))) * 25.4 / 1440 for g in table.find(qn("w:tblGrid"))]
        edges[text_of(cells[2]).strip()] = left + widths[0] + widths[1]
    return edges


def test_markdown_formulas_are_not_cut_off(markdown_pdf, markdown_docx):
    from paiban_gou.profile import load_profile

    edges = formula_column_edges(markdown_docx, load_profile("bigc"))
    assert list(edges) == ["（2-1）", "（2-2）", "（2-3）"], edges  # every numbered formula is set in a table
    problems = formula_clipping(markdown_pdf, edges)
    assert not problems, problems


def test_word_numbered_formulas_are_drawn_in_their_tables(word_pdf):
    """The two OMML formulas of the draft are display formulas in a table (the third one is an equation object)."""
    rows = [row for row in equation_rows(word_pdf) if row[1] in ("（1-1）", "（1-2）")]
    assert [label for _, label, _ in rows] == ["（1-1）", "（1-2）"], rows
    least = {"（1-1）": MIN_FORMULA_INK_PIXELS, "（1-2）": 1}  # the second formula of the sample draft is the single letter x
    blank = [(page + 1, label) for page, label, area in rows if ink_pixels(word_pdf[page], area) < least[label]]
    assert not blank, f"the formula area is empty (page, number): {blank}"


def test_word_page_numbers(word_pdf):
    check_page_numbers(word_pdf)


def test_word_headers_follow_the_sections(word_pdf, word_build):
    check_headers(word_pdf, word_build.plans)


def test_word_chapter_titles_start_at_the_same_height(word_pdf):
    check_chapter_titles(word_pdf, 2)
