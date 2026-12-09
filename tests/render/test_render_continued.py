"""续表 end to end: a long table is built, LibreOffice lays it out and exports a PDF, continue-tables reads that PDF
and cuts the table, and a PDF of the result shows the continuation line at the top of the next page.

LibreOffice is not WPS, so where the page ends differs from what a student sees; what is tested is that the cut
follows the PDF it was given, and that the result breaks where the cut is."""
import pymupdf
import pytest

from lo_convert import OUT, convert_plain

pytestmark = pytest.mark.render


def page_texts(pdf):
    with pymupdf.open(pdf) as doc:
        return ["".join(page.get_text("text").split()) for page in doc]


def test_a_long_table_is_cut_into_its_continuation_where_the_page_ends(soffice, tmp_path):
    from paiban_gou.analyze.markdown_analyzer import analyze_markdown
    from paiban_gou.build.continued import continue_tables
    from paiban_gou.build.from_markdown import build_from_markdown
    from paiban_gou.profile import load_profile

    rows = "\n".join(f"| 第{n}项 | 值{n:02d} |" for n in range(1, 61))
    (tmp_path / "t.md").write_text(
        "---\nabstract: 摘要。\nkeywords: 甲；乙\nabstract_en: Abstract.\nkeywords_en: a; b\n---\n\n"
        "# 引言\n\n正文，见表1.1。\n\nTable: 很长的表\n| 项目 | 数值 |\n|---|---|\n" + rows + "\n\n表后的正文。\n",
        encoding="utf-8")
    profile = load_profile("wust")
    analyze_markdown(tmp_path / "t.md", tmp_path / "s.json")
    built = tmp_path / "论文_排版.docx"
    assert build_from_markdown(tmp_path / "s.json", profile, built, lists=[]).problems == []
    first_pdf = convert_plain(soffice, built, OUT / "continued-before.pdf")

    out = tmp_path / "论文_排版_续表.docx"
    result = continue_tables(built, first_pdf, profile, out)
    assert [s.label for s in result.splits] == ["表1.1"], result
    split = result.splits[0]
    after = page_texts(convert_plain(soffice, out, OUT / "continued-after.pdf"))
    line = next(n for n, text in enumerate(after) if "（续表1.1）" in text)
    assert line + 1 == split.page  # the rest starts on the page where the table broke
    last_before = f"第{split.rows_before}项"
    assert last_before in after[line - 1] and f"第{split.rows_before + 1}项" in after[line]
    assert after[line].index("（续表1.1）") < after[line].index("项目数值")  # the line, then the header again
