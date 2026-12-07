from check_helpers import append_run, block, replace_text, set_run_xml
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from lxml import etree

from thesis_format.analyze.docx_reader import W
from thesis_format.check.report import ERROR
from thesis_format.check.rules_citations import check_citations
from thesis_format.layout.citations import CITATION_RE, citation_numbers, is_reversed_range


def test_citation_numbers():
    assert citation_numbers("[1,3-5]") == [1, 3, 4, 5]
    assert citation_numbers("[2，4–6]") == [2, 4, 5, 6]
    for dash in "-–—―－~～":  # hyphen, en dash, em dash, horizontal bar, full-width hyphen-minus, tilde, full-width tilde
        assert citation_numbers(f"[1{dash}3]") == [1, 2, 3], dash
        assert CITATION_RE.fullmatch(f"[1{dash}3]") and CITATION_RE.fullmatch(f"[1,3{dash}5]"), dash
    assert CITATION_RE.fullmatch("[1]15-19") and CITATION_RE.fullmatch("[1]15–19")  # the pages after the bracket
    assert citation_numbers("[1]15-19") == [1]
    assert is_reversed_range("[3-1]") and not is_reversed_range("[1-3]")


def test_the_built_sample_has_no_citation_finding(docx_path, apply_rule):
    assert apply_rule(docx_path, check_citations).findings == []


def test_a_reference_that_nobody_cites(edited, apply_rule):
    # the only citation of [12] is in a table cell; [11] was cited before, so nothing else changes
    report = apply_rule(edited(lambda d: replace_text(d, "[12]", "[11]")), check_citations)
    assert report.codes() == ["citation.uncited"]
    assert report.of(ERROR)[0].message == "参考文献 [12] 没有在正文里被引用"


def test_first_citation_order_has_no_gap(edited, apply_rule):
    report = apply_rule(edited(lambda d: replace_text(d, "[2,3]", "[3]")), check_citations)
    assert sorted(report.codes()) == ["citation.order", "citation.uncited"]  # [3] jumps ahead, [2] is never cited
    assert "引用 [3] 跳号" in " ".join(f.message for f in report.of(ERROR))


def test_a_number_beyond_the_list(edited, apply_rule):
    report = apply_rule(edited(lambda d: append_run(d, 83, "[13]", superscript=True)), check_citations)
    assert report.codes() == ["citation.out_of_range"]
    assert report.of(ERROR)[0].message == "引用编号 [13] 超出文献条数（共 12 条）"


def test_a_citation_in_a_heading(edited, apply_rule):
    report = apply_rule(edited(lambda d: append_run(d, 22, "[1]", superscript=True)), check_citations)
    assert report.codes() == ["citation.in_heading"]


def test_a_citation_that_is_not_superscript(edited, apply_rule):
    report = apply_rule(edited(lambda d: set_run_xml(d, "[8]", '<w:vertAlign w:val="baseline"/>')), check_citations)
    assert report.codes() == ["citation.not_superscript"]


def test_a_footnote_that_is_cited_twice_is_scanned_once(edited, apply_rule):
    def change(doc):
        part = next(p for p in doc.part.package.iter_parts() if str(p.partname) == "/word/footnotes.xml")
        root = etree.fromstring(part.blob)
        note = next(n for n in root.findall(W + "footnote") if n.get(W + "id") == "1")
        note.findall(W + "p")[-1].append(parse_xml(f'<w:r {nsdecls("w")}><w:t>[2]</w:t></w:r>'))  # not a superscript
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        reference = next(r for r in block(doc, 47).iter(qn("w:r")) if r.find(qn("w:footnoteReference")) is not None)
        block(doc, 55).append(etree.fromstring(etree.tostring(reference)))  # the same footnote again, further down

    report = apply_rule(edited(change), check_citations)
    assert report.codes() == ["citation.not_superscript"]
    assert report.of(ERROR)[0].where.startswith("第 47 块")


def test_reference_list_numbering_and_entries(edited, apply_rule):
    report = apply_rule(edited(lambda d: replace_text(d, "[5]", "[6]")), check_citations)
    assert sorted(report.codes()) == ["citation.missing_entry", "reference.numbering"]
