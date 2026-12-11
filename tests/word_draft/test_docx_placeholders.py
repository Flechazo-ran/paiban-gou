"""Default (complete) mode: the parts a thesis needs and the draft lacks get their title, section, header and a red
placeholder, with a warning. ``--partial`` only warns and skips. Appendix and the lists are never filled in."""
import json

import pytest
from docx import Document
from paiban_gou.analyze.docx_reader import W, para_text
from paiban_gou.build.docx_audit import audit
from paiban_gou.build.docx_package import verify_package
from paiban_gou.build.from_docx import build_from_docx
from paiban_gou.cli import main
from paiban_gou.errors import BuildError
from paiban_gou.placeholders import PLACEHOLDER_COLOR, PLACEHOLDERS
from paiban_gou.profile import load_profile
from wording import says

PROFILE = load_profile("bigc")


def body_paragraphs(path):
    return list(Document(str(path)).element.body.iterfind(W + "p"))


def style_of(p) -> str:
    style = p.find(f"{W}pPr/{W}pStyle")
    return style.get(W + "val") if style is not None else ""


def run_colors(p) -> list[tuple[str, str | None, bool]]:
    """``(text, colour, bold)`` of each run with text."""
    out = []
    for r in p.iter(W + "r"):
        text = "".join(t.text or "" for t in r.iter(W + "t"))
        if text:
            color = r.find(f"{W}rPr/{W}color")
            out.append((text, color.get(W + "val") if color is not None else None, r.find(f"{W}rPr/{W}b") is not None))
    return out


def after(path, title: str) -> list:
    """The paragraphs after the title paragraph (Heading1) ``title`` up to the next Heading1."""
    ps = body_paragraphs(path)
    start = next(i for i, p in enumerate(ps) if style_of(p) == "Heading1" and para_text(p).strip() == title)
    out = []
    for p in ps[start + 1:]:
        if style_of(p) in ("Heading1", "DeclarationTitle", "TOCHeading"):
            break
        out.append(p)
    return out


def headers(path) -> list[str]:
    texts = [s.header.paragraphs[0].text for s in Document(str(path)).sections]
    return [t.split("\t")[1] for t in texts if "\t" in t]  # the blank cover page has a header without a right part


LISTS = ["figures", "tables"]  # the lists of the ``built_draft`` fixture, the complete draft the sections are compared with


@pytest.fixture()
def complete(built_draft):
    return built_draft


def placeholder_warnings(run) -> list[str]:
    return [w.message for w in run.result.warnings if w.kind == "placeholder"]


def test_the_constants_are_the_agreed_texts():
    assert PLACEHOLDER_COLOR == "C00000"
    assert PLACEHOLDERS == {
        "abstract": "【此处缺少中文摘要，请补写】", "keywords": "【请补写 3～5 个关键词】",
        "abstract_en": "【此处缺少英文摘要（ABSTRACT），请补写】", "keywords_en": "【请补写英文关键词】",
        "conclusion": "【此处缺少结论，请补写】", "references": "【此处缺少参考文献，请补写】",
        "acknowledgement": "【此处缺少致谢，请补写】"}


def test_a_complete_draft_gets_no_placeholder(complete):
    assert complete.result.placeholders == [] and placeholder_warnings(complete) == []
    assert not any(text in para_text(p) for p in body_paragraphs(complete.output) for text in PLACEHOLDERS.values())


def test_a_draft_without_abstracts_gets_both_titles_placeholders_sections_and_headers(run_draft, complete):
    run = run_draft("no_abstract", lists=LISTS)
    assert run.result.placeholders == ["摘要", "ABSTRACT"]
    zh_warning, en_warning = placeholder_warnings(run)
    assert says(zh_warning, "缺少摘要", "红字占位", "补写") and says(en_warning, "缺少ABSTRACT", "红字占位", "补写")
    assert run.result.problems == []
    assert len(run.result.plans) == len(complete.result.plans)
    assert headers(run.output) == headers(complete.output)

    zh = after(run.output, "摘要")
    assert [(style_of(p), para_text(p)) for p in zh] == [
        ("ThesisBody", PLACEHOLDERS["abstract"]), ("ThesisKeywords", "关键词：" + PLACEHOLDERS["keywords"])]
    assert run_colors(zh[0]) == [(PLACEHOLDERS["abstract"], PLACEHOLDER_COLOR, False)]
    assert run_colors(zh[1]) == [("关键词：", None, True), (PLACEHOLDERS["keywords"], PLACEHOLDER_COLOR, False)]
    en = after(run.output, "ABSTRACT")
    assert [(style_of(p), para_text(p)) for p in en] == [
        ("ThesisBody", PLACEHOLDERS["abstract_en"]), ("ThesisKeywords", "KEYWORDS：" + PLACEHOLDERS["keywords_en"])]
    assert run_colors(en[1]) == [("KEYWORDS：", None, True), (PLACEHOLDERS["keywords_en"], PLACEHOLDER_COLOR, False)]


def test_only_missing_keywords_get_a_placeholder_line_after_the_abstract_text(run_draft):
    run = run_draft("no_keywords", lists=LISTS)
    assert run.result.placeholders == ["摘要的关键词"]
    warning, = placeholder_warnings(run)
    assert says(warning, "缺少摘要的关键词", "占位", "补写")
    zh = after(run.output, "摘要")
    assert para_text(zh[0]).startswith("针对工业表面缺陷检测问题")
    assert [style_of(p) for p in zh] == ["ThesisBody", "ThesisBody", "ThesisKeywords"]
    assert run_colors(zh[-1]) == [("关键词：", None, True), (PLACEHOLDERS["keywords"], PLACEHOLDER_COLOR, False)]
    assert not any(PLACEHOLDERS["abstract"] in para_text(p) for p in body_paragraphs(run.output))
    assert run.result.problems == []


def test_a_missing_conclusion_becomes_the_last_chapter_with_its_number_and_header(run_draft, complete):
    run = run_draft("no_conclusion", lists=LISTS)
    assert run.result.placeholders == ["结论"]
    warning, = placeholder_warnings(run)
    assert says(warning, "缺少结论", "红字占位", "补写")
    texts = [para_text(p) for p in body_paragraphs(run.output) if style_of(p) == "Heading1"]
    assert "第3章  结论" in texts
    assert texts.index("第3章  结论") == texts.index("第2章  方法设计") + 1
    body = after(run.output, "第3章  结论")
    assert [(style_of(p), run_colors(p)) for p in body] == [("ThesisBody", [(PLACEHOLDERS["conclusion"], PLACEHOLDER_COLOR, False)])]
    assert headers(run.output) == headers(complete.output)
    assert run.result.problems == []


def test_missing_references_and_acknowledgement_get_title_and_placeholder(run_draft, complete):
    for problem, title, key, style in (("no_references", "参考文献", "references", "ThesisReference1"),
                                       ("no_acknowledgement", "致谢", "acknowledgement", "ThesisBody")):
        run = run_draft(problem, lists=LISTS)
        assert run.result.placeholders == [title]
        body = after(run.output, title)
        assert [(style_of(p), run_colors(p)) for p in body] == [(style, [(PLACEHOLDERS[key], PLACEHOLDER_COLOR, False)])], problem
        assert headers(run.output) == headers(complete.output), problem
        assert run.result.problems == [], problem


def test_the_placeholder_parts_keep_the_order_of_the_profile(run_draft):
    run = run_draft("no_references", lists=LISTS)
    titles = [para_text(p) for p in body_paragraphs(run.output) if style_of(p) == "Heading1"]
    assert titles.index("参考文献") == titles.index("第3章  结论") + 1 and titles.index("附录A") == titles.index("参考文献") + 1


def test_partial_only_warns_and_adds_nothing(run_draft, complete):
    run = run_draft("no_abstract", lists=LISTS, partial=True)
    assert run.result.placeholders == []
    assert placeholder_warnings(run) == []
    assert [w.kind for w in run.result.warnings].count("part") == 2
    assert not any(text in para_text(p) for p in body_paragraphs(run.output) for text in PLACEHOLDERS.values())
    assert len(run.result.plans) == len(complete.result.plans) - 2  # no titles, no sections
    run = run_draft("no_references", lists=LISTS, partial=True)
    assert "参考文献" not in [para_text(p) for p in body_paragraphs(run.output)] and run.result.placeholders == []


def test_appendix_lists_and_symbols_are_never_filled_in(run_draft):
    run = run_draft(None, lists=[])
    titles = [para_text(p) for p in body_paragraphs(run.output)]
    assert not any(t in ("图清单", "表清单", "主要符号说明") for t in titles)


def test_several_missing_parts_are_all_filled_in_and_all_checks_pass(make_draft, tmp_path):
    from docx_samples import edit_part  # noqa: F401
    from paiban_gou.analyze.docx_analyzer import analyze_docx

    structure = tmp_path / "s.json"
    analyze_docx(make_draft("no_abstract"), structure)
    data = json.loads(structure.read_text(encoding="utf-8"))
    for block in data["blocks"]:
        if block["role"] in ("acknowledgement", "references_heading", "reference_item"):
            block["role"] = "discard"
        if block["text"] == "实验设置":
            block["role"], block["confirmed"] = "heading_3", True
    structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    output = tmp_path / "o.docx"
    result = build_from_docx(structure, PROFILE, output)
    assert result.problems == [] and result.placeholders == ["摘要", "ABSTRACT", "参考文献", "致谢"]
    assert verify_package(output) == []
    assert audit(structure, output, PROFILE) == []


def test_the_audit_does_not_count_placeholders_as_extra_text_but_still_sees_other_extras(run_draft, tmp_path):
    from docx_samples import edit_part

    run = run_draft("no_abstract", lists=LISTS)
    assert audit(run.structure, run.output, PROFILE) == []
    extra = edit_part(run.output, tmp_path / "x.docx", "word/document.xml",
                      lambda xml: xml.replace(PLACEHOLDERS["abstract"], PLACEHOLDERS["abstract"] + "多出来的字"))
    assert audit(run.structure, extra, PROFILE)


def test_a_draft_without_any_body_chapter_is_still_refused_in_the_default_mode(run_source, tmp_path):
    from tiny_drafts import H1, make, plain  # noqa: F401
    from docx_samples import para

    path = make(tmp_path, para("致谢", style="Heading1", messy=False), plain("感谢导师。"))
    with pytest.raises(BuildError, match="初稿里没有任何正文内容"):
        run_source(path, edits={})
    assert run_source(path, partial=True, edits={}).result.problems == []


def test_the_cli_prints_one_summary_line(make_draft, tmp_path, capsys):
    draft = make_draft("no_abstract")
    main(["analyze", str(draft), "-o", str(tmp_path / "s.json")])
    data = json.loads((tmp_path / "s.json").read_text(encoding="utf-8"))
    for block in data["blocks"]:
        if block["text"] == "实验设置":
            block["role"], block["confirmed"] = "heading_3", True
    (tmp_path / "s.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    capsys.readouterr()
    assert main(["build", str(tmp_path / "s.json"), "--school", "bigc", "-o", str(tmp_path / "out.docx")]) == 0
    captured = capsys.readouterr()
    assert "补了占位：摘要、ABSTRACT，请补写后重新排版" in captured.out
    assert "警告 [placeholder] 初稿里缺少摘要" in captured.err
    assert (tmp_path / "out.docx").is_file()


@pytest.mark.parametrize("problem", ["no_abstract", "no_keywords", "no_conclusion", "no_references", "no_acknowledgement"])
def test_the_placeholder_paragraphs_follow_the_schema_element_order(run_draft, problem):
    import zipfile

    from test_xml_order import check_part

    run = run_draft(problem, lists=LISTS)
    with zipfile.ZipFile(run.output) as z:
        assert check_part(z.read("word/document.xml"), "document.xml") == []
