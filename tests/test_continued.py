"""续表 (paiban-gou continue-tables): the tables that break in the PDF are cut where the page ends.

The PDF is faked here: ``fake_pages`` lays the built document out as text, one page per section, and breaks the
tables it is told to break after a number of body rows (the header shows again on the next page, as WPS repeats it).
The real reading of a PDF is tested with a small PDF written by hand, and end to end with LibreOffice in the render tests.
"""
import json
import re
from pathlib import Path

import pytest
from docx import Document

import paiban_gou.build.continued as continued
from paiban_gou.analyze.markdown_analyzer import analyze_markdown
from paiban_gou.build.continued import continue_tables, pdf_pages
from paiban_gou.build.from_markdown import build_from_markdown
from paiban_gou.check.report import ERROR, MANUAL, WARNING
from paiban_gou.check.runner import run_check
from paiban_gou.cli import main
from paiban_gou.errors import BuildError
from paiban_gou.profile import load_profile
from wording import says

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def table_md(caption: str, rows: int, merged: bool = False) -> str:
    lines = [f"Table: {caption}", "| 项目 | 数值 |", "|---|---|"]
    for n in range(1, rows + 1):
        first = ("甲组" if n == 1 else "") if merged else f"第{n}项"
        lines.append(f"| {first} | 值{n:02d} |")
    return "\n".join(lines)


def write_thesis(folder: Path, chapter_one: list[str], chapter_two: list[str]) -> Path:
    text = ["---", "abstract: 摘要。", "keywords: 甲；乙", "abstract_en: Abstract.", "keywords_en: a; b", "---", "",
            "# 引言", "", "正文第一段。", ""]
    for block in chapter_one:
        text += [block, "", "表后的正文。", ""]
    text += ["# 方法", "", "第二章正文。", ""]
    for block in chapter_two:
        text += [block, "", "表后的正文。", ""]
    path = folder / "thesis.md"
    path.write_text("\n".join(text), encoding="utf-8")
    return path


def build(folder: Path, school: str, chapter_one: list[str], chapter_two: list[str] = ()) -> Path:
    source = write_thesis(folder, chapter_one, list(chapter_two))
    analyze_markdown(source, folder / "structure.json")
    out = folder / "论文_排版.docx"
    result = build_from_markdown(folder / "structure.json", load_profile(school), out, lists=[])
    assert result.problems == []
    return out


def _text(node) -> str:
    return re.sub(r"\s+", "", "".join(t.text or "" for t in node.iter(W + "t")))


def fake_pages(docx: Path, breaks: dict[str, int], header_alone: tuple[str, ...] = ()) -> list[str]:
    """The text of each page: a section starts a page; the table whose caption starts with a key of ``breaks`` goes on
    to the next page after that many body rows (with its header again); for ``header_alone`` the caption and the
    header are at the foot of a page and the body rows on the next."""
    pages, page = [], []
    caption = ""
    for child in Document(str(docx)).element.body:
        if child.tag == W + "p":
            text = _text(child)
            if text:
                page.append(text)
                caption = text
            if child.find(f"{W}pPr/{W}sectPr") is not None:
                pages.append("".join(page))
                page = []
        elif child.tag == W + "tbl":
            rows = child.findall(W + "tr")
            header = [_text(r) for r in rows if r.find(f"{W}trPr/{W}tblHeader") is not None]
            body = [_text(r) for r in rows[len(header):]]
            key = next((k for k in breaks if caption.startswith(k)), None)
            alone = any(caption.startswith(k) for k in header_alone)
            if key is None and not alone:
                page += header + body
                continue
            cut = 0 if alone else breaks[key]
            page += header + body[:cut]
            pages.append("".join(page))
            page = header + body[cut:]
    pages.append("".join(page))
    return pages


@pytest.fixture()
def fake_pdf(monkeypatch):
    """``fake_pdf(pages)``: what pdf_pages returns from now on."""
    def use(pages):
        monkeypatch.setattr(continued, "pdf_pages", lambda path: pages)
    return use


def tables_of(docx: Path):
    return Document(str(docx)).element.body.findall(W + "tbl")


def paragraphs(docx: Path) -> list[str]:
    return [_text(p) for p in Document(str(docx)).element.body.iter(W + "p") if _text(p)]


def bottom(row):
    edge = row.find(f"{W}tc/{W}tcPr/{W}tcBorders/{W}bottom")
    return edge.get(W + "val"), edge.get(W + "sz")


def test_a_table_that_breaks_is_cut_where_the_page_ends(tmp_path, fake_pdf):
    docx = build(tmp_path, "wust", [table_md("很长的表", 30)])
    fake_pdf(fake_pages(docx, {"表1.1": 18}))
    out = tmp_path / "out.docx"
    result = continue_tables(docx, tmp_path / "x.pdf", load_profile("wust"), out)
    assert [(s.label, s.rows_before, s.rows_after) for s in result.splits] == [("表1.1", 18, 12)]
    assert result.deferred == [] and result.output == out
    upper, rest = [t for t in tables_of(out) if t.find(f".//{W}tblHeader") is not None]
    up, down = upper.findall(W + "tr"), rest.findall(W + "tr")
    assert len(up) == 1 + 18 and len(down) == 1 + 12
    assert bottom(up[-1]) == ("single", "4")  # the upper part closes with the bottom rule (wust: 0.5 pt)
    assert _text(down[0]) == _text(up[0]) and down[0].find(f"{W}trPr/{W}tblHeader") is not None
    assert _text(down[1]).startswith("第19项") and bottom(down[-1]) == ("single", "4")
    line = upper.getnext()
    assert _text(line) == "（续表1.1）" and line.getnext() is rest
    assert line.find(f"{W}pPr/{W}pageBreakBefore") is not None
    styles = {s.get(W + "styleId"): s.find(W + "name").get(W + "val") for s in Document(str(out)).styles.element.findall(W + "style")}
    assert styles[line.find(f"{W}pPr/{W}pStyle").get(W + "val")] == "续表标题"
    assert docx.read_bytes() != out.read_bytes() and paragraphs(docx).count("（续表1.1）") == 0  # the input is untouched


def test_the_cut_tables_check_like_the_whole_one(tmp_path, fake_pdf):
    docx = build(tmp_path, "wust", [table_md("很长的表", 30)])
    fake_pdf(fake_pages(docx, {"表1.1": 18}))
    out = tmp_path / "out.docx"
    continue_tables(docx, tmp_path / "x.pdf", load_profile("wust"), out)
    before, after = (run_check(p, load_profile("wust")) for p in (docx, out))
    assert after.codes(ERROR) == before.codes(ERROR)
    assert sorted(after.codes(WARNING)) == sorted(before.codes(WARNING))  # no new warning either
    assert "manual.continued_table" in before.codes(MANUAL)
    assert "manual.continued_table" not in after.codes(MANUAL)  # the break was made


def test_bigc_writes_the_label_then_xubiao_in_the_caption_style(tmp_path, fake_pdf):
    docx = build(tmp_path, "bigc", [table_md("很长的表", 30)])
    fake_pdf(fake_pages(docx, {"表1-1": 10}))
    out = tmp_path / "out.docx"
    continue_tables(docx, tmp_path / "x.pdf", load_profile("bigc"), out)
    line = next(p for p in Document(str(out)).element.body.iter(W + "p") if "（续表）" in _text(p))
    assert _text(line) == "表1-1（续表）很长的表"  # 规范 4.7.5 example: 表1-1（续表）XXXXX
    assert line.find(f"{W}pPr/{W}pStyle").get(W + "val") == "TableCaption"
    report = run_check(out, load_profile("bigc"))
    assert not [c for c in report.codes(ERROR) if c.startswith("numbering.")]  # not a second 表1-1


def test_only_the_first_break_of_a_section_is_made_the_others_wait(tmp_path, fake_pdf):
    """A cut adds a line on the next page, so the later breaks of the same chapter move; other chapters do not."""
    docx = build(tmp_path, "wust", [table_md("第一张", 30), table_md("第二张", 30)], [table_md("第二章的表", 30)])
    fake_pdf(fake_pages(docx, {"表1.1": 20, "表1.2": 5, "表2.1": 25}))
    result = continue_tables(docx, tmp_path / "x.pdf", load_profile("wust"), tmp_path / "out.docx")
    assert [s.label for s in result.splits] == ["表1.1", "表2.1"]
    assert result.deferred == ["表1.2"]


def test_the_next_round_cuts_the_table_that_waited_and_knows_the_parts_already_cut(tmp_path, fake_pdf):
    docx = build(tmp_path, "wust", [table_md("第一张", 30), table_md("第二张", 30)])
    fake_pdf(fake_pages(docx, {"表1.1": 20, "表1.2": 5}))
    first = tmp_path / "论文_排版_续表.docx"
    continue_tables(docx, tmp_path / "x.pdf", load_profile("wust"), first)
    # the new PDF: the rest of 表1.1 fits on its page, 表1.2 now breaks after 3 rows
    fake_pdf(fake_pages(first, {"表1.2": 3}))
    second = tmp_path / "round2.docx"
    result = continue_tables(first, tmp_path / "x.pdf", load_profile("wust"), second)
    assert [(s.label, s.rows_before) for s in result.splits] == [("表1.2", 3)] and result.deferred == []
    assert paragraphs(second).count("（续表1.1）") == 1 and paragraphs(second).count("（续表1.2）") == 1


def test_the_rest_of_a_cut_table_that_breaks_again_is_cut_again_with_the_same_label(tmp_path, fake_pdf):
    docx = build(tmp_path, "wust", [table_md("三页长的表", 60)])
    fake_pdf(fake_pages(docx, {"表1.1": 25}))
    first = tmp_path / "first.docx"
    continue_tables(docx, tmp_path / "x.pdf", load_profile("wust"), first)
    fake_pdf(fake_pages(first, {"（续表1.1）": 26}))
    result = continue_tables(first, tmp_path / "x.pdf", load_profile("wust"), tmp_path / "second.docx")
    assert [(s.label, s.rows_before, s.rows_after) for s in result.splits] == [("表1.1", 26, 9)]
    assert paragraphs(tmp_path / "second.docx").count("（续表1.1）") == 2


def test_a_header_alone_at_the_foot_of_a_page_moves_the_whole_table(tmp_path, fake_pdf):
    docx = build(tmp_path, "wust", [table_md("很长的表", 30)])
    fake_pdf(fake_pages(docx, {}, header_alone=("表1.1",)))
    out = tmp_path / "out.docx"
    result = continue_tables(docx, tmp_path / "x.pdf", load_profile("wust"), out)
    assert result.moved == ["表1.1"] and result.splits == []
    caption = next(p for p in Document(str(out)).element.body.iter(W + "p") if _text(p).startswith("表1.1"))
    assert caption.find(f"{W}pPr/{W}pageBreakBefore") is not None and len(tables_of(out)) == len(tables_of(docx))


def merge_first_column(docx: Path) -> None:
    """The first body cell starts a vertical merge that the cells under it continue (a group label)."""
    from docx.oxml import parse_xml

    doc = Document(str(docx))
    rows = next(t for t in doc.element.body.iter(W + "tbl") if t.find(f".//{W}tblHeader") is not None).findall(W + "tr")
    for n, row in enumerate(rows[1:]):
        tcpr = row.find(f"{W}tc/{W}tcPr")
        mark = '<w:vMerge xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"' + (' w:val="restart"/>' if n == 0 else "/>")
        tcpr.find(W + "tcW").addnext(parse_xml(mark))
    doc.save(str(docx))


def test_a_merged_group_label_is_written_again_on_the_rest(tmp_path, fake_pdf):
    docx = build(tmp_path, "wust", [table_md("分组的表", 30, merged=True)])
    merge_first_column(docx)
    fake_pdf(fake_pages(docx, {"表1.1": 12}))
    out = tmp_path / "out.docx"
    continue_tables(docx, tmp_path / "x.pdf", load_profile("wust"), out)
    rest = [t for t in tables_of(out) if t.find(f".//{W}tblHeader") is not None][1]
    first_body = rest.findall(W + "tr")[1].find(W + "tc")
    assert first_body.find(f"{W}tcPr/{W}vMerge").get(W + "val") == "restart" and _text(first_body) == "甲组"


def test_nothing_is_written_when_no_table_breaks(tmp_path, fake_pdf):
    docx = build(tmp_path, "wust", [table_md("很长的表", 30)])
    fake_pdf(fake_pages(docx, {}))
    result = continue_tables(docx, tmp_path / "x.pdf", load_profile("wust"), tmp_path / "out.docx")
    assert result.output is None and not (tmp_path / "out.docx").exists()


def test_a_pdf_of_another_file_is_refused(tmp_path, fake_pdf):
    docx = build(tmp_path, "wust", [table_md("很长的表", 30)])
    fake_pdf(["另一篇论文的第一页", "第二页"])
    with pytest.raises(BuildError, match="一张表也没找到"):
        continue_tables(docx, tmp_path / "x.pdf", load_profile("wust"), tmp_path / "out.docx")


def test_a_file_saved_by_wps_with_other_style_ids_still_works(tmp_path, fake_pdf):
    """WPS renames the style ids (TableText becomes 31) and keeps the names."""
    docx = build(tmp_path, "wust", [table_md("很长的表", 30)])
    doc = Document(str(docx))
    renamed = {}
    for n, style in enumerate(doc.styles.element.findall(W + "style")):
        renamed[style.get(W + "styleId")] = str(n + 1)
        style.set(W + "styleId", str(n + 1))
    for ref in doc.element.body.iter(W + "pStyle"):
        ref.set(W + "val", renamed.get(ref.get(W + "val"), ref.get(W + "val")))
    saved = tmp_path / "wps.docx"
    doc.save(str(saved))
    fake_pdf(fake_pages(saved, {"表1.1": 18}))
    out = tmp_path / "out.docx"
    result = continue_tables(saved, tmp_path / "x.pdf", load_profile("wust"), out)
    assert [s.label for s in result.splits] == ["表1.1"]
    line = next(p for p in Document(str(out)).element.body.iter(W + "p") if _text(p) == "（续表1.1）")
    assert line.find(f"{W}pPr/{W}pStyle").get(W + "val") == renamed["ThesisTableContinued"]  # found by its name


def test_a_profile_without_the_continued_format_refuses(tmp_path):
    profile = load_profile("wust")
    profile.numbering.table_continued = None
    with pytest.raises(BuildError, match="numbering.table_continued"):
        continue_tables(tmp_path / "x.docx", tmp_path / "x.pdf", profile, tmp_path / "out.docx")


# -- reading a real PDF ---------------------------------------------------------------------------------------------

def tiny_pdf(path: Path, pages: list[str]) -> Path:
    """A PDF with one line of ASCII text on each page (Helvetica), written by hand."""
    objects = ["<< /Type /Catalog /Pages 2 0 R >>", None, "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"]
    kids = []
    for text in pages:
        stream = f"BT /F1 12 Tf 72 720 Td ({text}) Tj ET"
        objects.append(f"<< /Length {len(stream)} >>\nstream\n{stream}\nendstream")
        content = len(objects)
        objects.append(f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents {content} 0 R "
                       "/Resources << /Font << /F1 3 0 R >> >> >>")
        kids.append(f"{len(objects)} 0 R")
    objects[1] = f"<< /Type /Pages /Kids [{' '.join(kids)}] /Count {len(kids)} >>"
    out, offsets = "%PDF-1.4\n", []
    for n, body in enumerate(objects, 1):
        offsets.append(len(out.encode("latin-1")))
        out += f"{n} 0 obj\n{body}\nendobj\n"
    xref = len(out.encode("latin-1"))
    out += f"xref\n0 {len(objects) + 1}\n0000000000 65535 f \n" + "".join(f"{o:010d} 00000 n \n" for o in offsets)
    out += f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n"
    path.write_bytes(out.encode("latin-1"))
    return path


def test_the_pages_of_a_pdf_are_read_without_blanks(tmp_path):
    assert pdf_pages(tiny_pdf(tmp_path / "t.pdf", ["row 01  a", "row 02 b"])) == ["row01a", "row02b"]


def test_a_broken_pdf_gives_a_chinese_message(tmp_path):
    (tmp_path / "broken.pdf").write_bytes(b"not a pdf")
    with pytest.raises(BuildError, match="读不了 PDF broken.pdf"):
        pdf_pages(tmp_path / "broken.pdf")


# -- the command ----------------------------------------------------------------------------------------------------

def test_the_command_cuts_the_tables_in_the_file_itself_and_keeps_the_rest_in_the_work_folder(tmp_path, fake_pdf, capsys):
    docx = build(tmp_path, "wust", [table_md("很长的表", 30)])
    before = docx.read_bytes()
    fake_pdf(fake_pages(docx, {"表1.1": 18}))
    (tmp_path / "论文_排版.pdf").write_bytes(b"%PDF")  # read through the fake
    assert main(["continue-tables", str(docx), "--school", "武科大学硕"]) == 0
    out = capsys.readouterr().out
    assert says(out, "表1.1", "前 18 行", "后 12 行", "续表", "都拆好了")
    assert paragraphs(docx).count("（续表1.1）") == 1  # the thesis itself, no second copy
    work = tmp_path / "论文_排版过程"
    assert (work / "论文_排版.bak.docx").read_bytes() == before
    assert (work / "论文_排版.check.md").is_file() and (work / "论文_排版.续表前.pdf").is_file()
    assert sorted(p.name for p in tmp_path.glob("论文_排版*")) == ["论文_排版.docx", "论文_排版过程"]


def test_the_command_says_when_another_pdf_is_needed_and_the_next_round_is_the_same_command(tmp_path, fake_pdf, capsys):
    docx = build(tmp_path, "wust", [table_md("第一张", 30), table_md("第二张", 30)])
    fake_pdf(fake_pages(docx, {"表1.1": 20, "表1.2": 5}))
    (tmp_path / "论文_排版.pdf").write_bytes(b"%PDF")
    assert main(["continue-tables", str(docx), "--school", "wust"]) == 5
    assert "还有 1 张表（表1.2）" in capsys.readouterr().out
    fake_pdf(fake_pages(docx, {"表1.2": 3}))
    (tmp_path / "论文_排版.pdf").write_bytes(b"%PDF")
    assert main(["continue-tables", str(docx), "--school", "wust"]) == 0
    assert "已拆开 表1.2" in capsys.readouterr().out
    assert paragraphs(docx).count("（续表1.1）") == 1 and paragraphs(docx).count("（续表1.2）") == 1
    work = tmp_path / "论文_排版过程"
    assert (work / "论文_排版.bak.2.docx").is_file() and (work / "论文_排版.续表前.2.pdf").is_file()


def test_the_command_without_a_pdf_says_how_to_make_one(tmp_path, capsys):
    docx = build(tmp_path, "wust", [table_md("很长的表", 30)])
    assert main(["continue-tables", str(docx), "--school", "wust"]) == 1
    err = capsys.readouterr().err
    assert "找不到 PDF" in err and "输出为 PDF" in err


def test_the_command_with_nothing_to_cut_writes_nothing(tmp_path, fake_pdf, capsys):
    docx = build(tmp_path, "wust", [table_md("很长的表", 30)])
    fake_pdf(fake_pages(docx, {}))
    (tmp_path / "论文_排版.pdf").write_bytes(b"%PDF")
    assert main(["continue-tables", str(docx), "--school", "wust"]) == 0
    assert "没有跨页的表" in capsys.readouterr().out
    assert not list(tmp_path.glob("**/*.bak*")) and (tmp_path / "论文_排版.pdf").is_file()  # it is the one to hand in


def test_the_cursor_bookmark_of_wps_does_not_keep_a_blank_paragraph():
    """WPS saves the cursor as a bookmark (_GoBack) in whatever paragraph it was: that alone is not content."""
    from docx.oxml import parse_xml

    from paiban_gou.analyze.docx_reader import has_anchor

    ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    cursor = parse_xml(f'<w:p {ns}><w:bookmarkStart w:id="46" w:name="_GoBack"/><w:bookmarkEnd w:id="46"/></w:p>')
    toc = parse_xml(f'<w:p {ns}><w:bookmarkStart w:id="3" w:name="_Toc1"/><w:bookmarkEnd w:id="3"/></w:p>')
    assert not has_anchor(cursor) and has_anchor(toc)


@pytest.mark.parametrize("text", ["（续表4.1）", "续表 4-1", "表1-1（续表）", "表A.2 (续)"])
def test_a_continuation_line_is_not_a_caption(text):
    from paiban_gou.analyze.docx_patterns import CONTINUED_RE

    assert CONTINUED_RE.match(re.sub(r"\s+", "", text))
    assert not CONTINUED_RE.match("表4.1消融实验结果")


def test_one_row_left_at_the_foot_of_a_page_moves_the_whole_table(tmp_path, fake_pdf):
    """A header with one row under it at the foot of a page looks lost: the whole table starts the next page."""
    docx = build(tmp_path, "wust", [table_md("很长的表", 30)])
    fake_pdf(fake_pages(docx, {"表1.1": 1}))
    result = continue_tables(docx, tmp_path / "x.pdf", load_profile("wust"), tmp_path / "out.docx")
    assert result.moved == ["表1.1"] and result.splits == []


def test_one_row_alone_on_the_next_page_is_cut_one_row_earlier(tmp_path, fake_pdf):
    docx = build(tmp_path, "wust", [table_md("很长的表", 30)])
    fake_pdf(fake_pages(docx, {"表1.1": 29}))
    result = continue_tables(docx, tmp_path / "x.pdf", load_profile("wust"), tmp_path / "out.docx")
    assert [(s.rows_before, s.rows_after) for s in result.splits] == [(28, 2)]
