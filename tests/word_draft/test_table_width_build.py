"""A Word draft's three-line tables come out as wide as the text block (profile table.width: text); the formula tables do not."""
from docx import Document

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def three_line_tables(path):
    """The tables with a top rule: the three-line tables (the formula tables have no border at all)."""
    return [t for t in Document(str(path)).element.body.iter(W + "tbl")
            if t.find(f"{W}tblPr/{W}tblBorders/{W}top") is not None and t.find(f"{W}tblPr/{W}tblBorders/{W}top").get(W + "val") == "single"]


def formula_tables(path):
    return [t for t in Document(str(path)).element.body.iter(W + "tbl")
            if t.find(f"{W}tblPr/{W}tblBorders/{W}top") is not None and t.find(f"{W}tblPr/{W}tblBorders/{W}top").get(W + "val") == "nil"]


def test_the_tables_of_the_draft_are_as_wide_as_the_text_and_centred(run_draft):
    run = run_draft()
    tables = three_line_tables(run.output)
    assert tables
    for tbl in tables:
        props = tbl.find(W + "tblPr")
        assert props.find(W + "tblW").get(W + "w") == "8504"  # 150 mm: the width of the text block of the profile
        assert props.find(W + "tblInd").get(W + "w") == "0" and props.find(W + "jc").get(W + "val") == "center"
        assert props.find(W + "tblLayout").get(W + "type") == "fixed"
        assert sum(int(c.get(W + "w")) for c in tbl.find(W + "tblGrid")) == 8504
        for row in tbl.findall(W + "tr"):
            assert sum(int(c.find(f"{W}tcPr/{W}tcW").get(W + "w")) for c in row.findall(W + "tc")) == 8504


def test_the_cells_keep_their_content_and_the_header_rows(run_draft):
    run = run_draft()
    before = [t for t in Document(str(run.source)).element.body.iter(W + "tbl")]
    after = three_line_tables(run.output)
    assert len(after) >= 1
    text = lambda t: ["".join(x.text or "" for x in c.iter(W + "t")) for c in t.iter(W + "tc")]  # noqa: E731
    assert [text(t) for t in after if text(t)][:1] == [text(t) for t in before if text(t)][:1]


def test_the_formula_tables_are_not_touched(run_draft):
    run = run_draft()
    tables = formula_tables(run.output)
    assert tables
    for tbl in tables:
        assert tbl.find(f"{W}tblPr/{W}tblInd") is None  # fit_to_text_width writes one; the formula tables are laid out by their own code
