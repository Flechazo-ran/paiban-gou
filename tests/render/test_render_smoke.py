"""The first tests to turn green on CI: the documents convert, and the PDF holds the text. Nothing about layout."""
import pymupdf
import pytest

from lo_convert import OUT, convert_plain, convert_updated

pytestmark = pytest.mark.render


def text_of(pdf) -> str:
    with pymupdf.open(pdf) as doc:
        return "".join("".join(page.get_text("text").split()) for page in doc)


def test_smoke_plain_conversion_of_the_markdown_sample(soffice, markdown_docx):
    pdf = convert_plain(soffice, markdown_docx, OUT / "smoke-markdown.pdf")
    with pymupdf.open(pdf) as doc:
        assert doc.page_count >= 14  # 14 sections, each starts a page
    assert "摘要" in text_of(pdf) and "第1章引言" in text_of(pdf)


def test_smoke_plain_conversion_of_the_word_draft(soffice, word_build):
    pdf = convert_plain(soffice, word_build.path, OUT / "smoke-word.pdf")
    with pymupdf.open(pdf) as doc:
        assert doc.page_count >= 9
    assert "第1章" in text_of(pdf)


def test_smoke_the_uno_script_fills_the_contents(soffice, markdown_docx):
    pdf = convert_updated(markdown_docx, OUT / "smoke-uno.pdf")
    text = text_of(pdf)
    assert "请右键更新域以生成目录" not in text, "the contents field was not updated"
    assert "第1章引言" in text
