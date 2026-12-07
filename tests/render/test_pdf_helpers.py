import pymupdf
import pytest

from pdf_helpers import footer_number, header_right, horizontal_rules, pages_with, roman_to_int, title_tops


def new_pdf() -> pymupdf.Document:
    return pymupdf.open()


def text(page, xy, string, size=10.5):
    page.insert_text(xy, string, fontname="china-s", fontsize=size)


def test_roman_numbers():
    assert [roman_to_int(s) for s in ("I", "IV", "IX", "XIV", "XL")] == [1, 4, 9, 14, 40]
    assert roman_to_int("") is None and roman_to_int("ABC") is None
    for wrong in ("IIII", "IC", "VX", "IIV", "XXXX", "VV"):  # only the strict forms are page numbers
        assert roman_to_int(wrong) is None, wrong


def test_footer_number_reads_roman_arabic_and_nothing():
    doc = new_pdf()
    for label in ("III", "12", None):
        page = doc.new_page(width=595, height=842)
        text(page, (70, 300), "正文里的 5 和 IV 不算页码")
        if label:
            page.insert_text((290, 800), label, fontsize=9)
    assert [footer_number(p) for p in doc] == [("roman", 3), ("arabic", 12), None]


def test_header_right_is_what_follows_the_fixed_left_text():
    doc = new_pdf()
    page = doc.new_page(width=595, height=842)
    text(page, (70, 55), "北京印刷学院硕士学位论文")
    text(page, (420, 55), "实验与分析")
    text(page, (70, 200), "正文")
    assert header_right(page, "北京印刷学院硕士学位论文") == "实验与分析"
    assert header_right(page, "别的学校") is None


def test_title_tops_only_counts_large_chapter_lines():
    doc = new_pdf()
    for top in (120, 121):
        page = doc.new_page(width=595, height=842)
        text(page, (70, top), "第1章  引言", size=16)
        text(page, (70, 300), "第1章  引言 ........ 3", size=12)  # a contents entry is small
    tops = title_tops(doc)
    assert [n for n, _ in tops] == [0, 1]
    assert tops[1][1] - tops[0][1] == pytest.approx(1.0, abs=0.01)


def test_horizontal_rules_see_strokes_and_thin_filled_rectangles():
    doc = new_pdf()
    page = doc.new_page(width=595, height=842)
    shape = page.new_shape()
    shape.draw_line((100, 300), (400, 300))
    shape.finish(width=1.5, color=(0, 0, 0))
    shape.draw_line((100, 320), (400, 320))
    shape.finish(width=0.75, color=(0, 0, 0))
    shape.draw_rect(pymupdf.Rect(100, 340, 400, 341.5))
    shape.finish(width=0, fill=(0, 0, 0), color=None)
    shape.draw_line((100, 360), (130, 360))  # too short to be a table rule
    shape.finish(width=1.0, color=(0, 0, 0))
    shape.commit()
    rules = horizontal_rules(page)
    assert [round(t, 2) for _, t in rules] == [1.5, 0.75, 1.5]
    assert [y for y, _ in rules] == pytest.approx([300, 320, 340.75], abs=0.1)


def test_pages_with():
    doc = new_pdf()
    for words in ("目录", "第1章  引言", "第1章  引言 结论"):
        text(doc.new_page(width=595, height=842), (70, 100), words)
    assert pages_with(doc, "引言") == [1, 2] and pages_with(doc, "没有") == []
