"""Heading numbers: the two spaces after the number are written like the template, with ``w:hint="eastAsia"``
(Chinese width) on every run of the title, and the numbers themselves still use the Latin font."""
import re
import zipfile

from docx.oxml.ns import qn
from lxml import etree

from test_xml_order import check_part

NUMBERED = re.compile(r"^(第\d+章|\d+\.\d+(\.\d+)?|附录[A-Z])")
STYLES = ("Heading1", "Heading2", "Heading3")


def numbered_headings(document: etree._Element) -> list[etree._Element]:
    found = []
    for p in document.iter(qn("w:p")):
        style = p.find(qn("w:pPr") + "/" + qn("w:pStyle"))
        text = "".join(t.text or "" for t in p.iter(qn("w:t")))
        if style is not None and style.get(qn("w:val")) in STYLES and NUMBERED.match(text):
            found.append(p)
    return found


def check_headings(document: etree._Element) -> None:
    """Every numbered heading: every run has ``rFonts`` with only ``hint="eastAsia"``; no autoSpace element."""
    headings = numbered_headings(document)
    kinds = {"chapter": 0, "section": 0, "subsection": 0, "conclusion": 0, "appendix": 0}
    for p in headings:
        text = "".join(t.text or "" for t in p.iter(qn("w:t")))
        kinds["chapter" if re.match(r"第\d+章", text) and "结论" not in text else
              "conclusion" if "结论" in text else
              "appendix" if text.startswith("附录") else
              "subsection" if text.count(".") == 2 else "section"] += 1
        runs = [r for r in p.iter(qn("w:r")) if r.find(qn("w:t")) is not None]
        assert runs, text
        for r in runs:
            fonts = r.find(qn("w:rPr") + "/" + qn("w:rFonts"))
            assert fonts is not None, (text, etree.tostring(r))
            assert {k.split("}")[1]: v for k, v in fonts.attrib.items()} == {"hint": "eastAsia"}, text
        assert p.find(qn("w:pPr") + "/" + qn("w:autoSpaceDE")) is None
        assert p.find(qn("w:pPr") + "/" + qn("w:autoSpaceDN")) is None
    assert all(kinds.values()), kinds
    assert check_part(etree.tostring(document), "document.xml") == []


def test_markdown_headings_carry_the_east_asia_hint_on_every_run(built_sample):
    work, _, _ = built_sample
    with zipfile.ZipFile(work / "thesis.docx") as z:
        check_headings(etree.fromstring(z.read("word/document.xml")))


def test_the_two_spaces_belong_to_a_run_with_the_hint_and_the_text_is_unchanged(built_sample):
    work, profile, _ = built_sample
    with zipfile.ZipFile(work / "thesis.docx") as z:
        document = etree.fromstring(z.read("word/document.xml"))
    texts = ["".join(t.text or "" for t in p.iter(qn("w:t"))) for p in numbered_headings(document)]
    sep = profile.numbering.heading_separator
    assert sep == "  "
    assert any(re.match(rf"第\d+章{sep}\S", t) for t in texts)
    assert any(re.match(rf"\d+\.\d+{sep}\S", t) for t in texts)
    assert any(re.match(rf"\d+\.\d+\.\d+{sep}\S", t) for t in texts)
