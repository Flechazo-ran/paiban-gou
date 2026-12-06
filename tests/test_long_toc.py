import importlib.util

from docx import Document

from thesis_format.cli import main


def load(root):
    spec = importlib.util.spec_from_file_location("make_long_toc", root / "examples/bigc-sample/make_long_toc.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_long_toc_sample_builds_and_has_many_toc_entries(root, tmp_path, capsys, make_figures):
    md = tmp_path / "long-toc.md"
    md.write_text(load(root).make(), encoding="utf-8")
    make_figures(tmp_path / "figures")  # the sample refers to figures/fig-system.png
    assert main(["analyze", str(md), "-o", str(tmp_path / "s.json")]) == 0
    assert main(["build", str(tmp_path / "s.json"), "--school", "bigc", "-o", str(tmp_path / "o.docx")]) == 0
    assert "自检通过" in capsys.readouterr().out
    doc = Document(str(tmp_path / "o.docx"))
    headings = [p for p in doc.paragraphs if p.style.style_id in ("Heading1", "Heading2", "Heading3")]
    # 8 + 32 + 64 numbered headings, plus abstract, ABSTRACT, figure list, table list, references,
    # acknowledgement: the sample has one figure and one table so that both lists are built.
    # The sample has no conclusion: its heading is a placeholder (default mode), so one more
    assert len(headings) == 104 + 6 + 1
    # at 20 pt per entry about 34 fit on a page: the TOC runs over three pages
    assert len(headings) / 34 > 2
    assert len(doc.sections) == 2 + 1 + 2 + 8 + 1 + 2 + 1  # abstracts, TOC, two lists, chapters, conclusion placeholder, refs+ack, declaration
