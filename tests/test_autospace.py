"""Style option ``autospace``: heading / TOC / header styles switch off Word's automatic CJK-Latin spacing."""
import zipfile

import pytest
from docx.oxml.ns import qn
from lxml import etree

from thesis_format.layout.package import new_document
from thesis_format.layout.styles import STYLE_IDS, build_styles
from thesis_format.profile import StyleSpec, load_profile

from test_xml_order import check_part

NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

#: profile style keys of the bigc profile that must have autospace switched off
OFF_KEYS = (
    "heading_1", "heading_2", "heading_3",  # chapter / section / subsection titles (also 摘要, ABSTRACT, 图清单, 表清单,
    "toc_title",                            # 主要符号说明, 参考文献, 致谢, 附录编号行 which use heading_1)
    "appendix_title", "decl_title",         # 附录标题行, 声明标题
    "toc_1", "toc_2", "toc_3",              # TOC entries; the figure / table lists are TOC 1 entries too
    "header",
)
OFF_IDS = tuple(STYLE_IDS[k] for k in OFF_KEYS)
ON_KEYS = tuple(k for k in STYLE_IDS if k not in OFF_KEYS)


@pytest.fixture(scope="module")
def profile():
    return load_profile("bigc")


@pytest.fixture()
def doc(profile):
    d = new_document()
    build_styles(d, profile)
    return d


def ppr_of(doc, sid):
    return doc.styles.element.xpath(f'w:style[@w:styleId="{sid}"]/w:pPr')[0]


def switches(ppr) -> dict[str, str]:
    return {name: (ppr.find(qn(f"w:{name}")).get(qn("w:val")) if ppr.find(qn(f"w:{name}")) is not None else None)
            for name in ("autoSpaceDE", "autoSpaceDN")}


def test_the_spec_field_defaults_to_on():
    assert StyleSpec(name="x", size=12).autospace is True


@pytest.mark.parametrize("key", OFF_KEYS)
def test_bigc_style_has_autospace_off_in_the_profile_and_in_styles_xml(profile, doc, key):
    assert profile.styles[key].autospace is False
    assert switches(ppr_of(doc, STYLE_IDS[key])) == {"autoSpaceDE": "0", "autoSpaceDN": "0"}


@pytest.mark.parametrize("key", ON_KEYS)
def test_other_styles_write_no_autospace_elements(profile, doc, key):
    assert profile.styles[key].autospace is True
    ppr = doc.styles.element.xpath(f'w:style[@w:styleId="{STYLE_IDS[key]}"]/w:pPr')
    for p in ppr:
        assert switches(p) == {"autoSpaceDE": None, "autoSpaceDN": None}


def test_derived_text_and_reference_styles_have_no_autospace_elements(doc):
    for sid in ("ThesisBody", "ThesisBodyAfterTable", "ThesisBodyMath", "ThesisAppendixBodyMath", "ThesisReference1",
                "ThesisReference3", "ThesisEquationGap"):
        assert switches(ppr_of(doc, sid)) == {"autoSpaceDE": None, "autoSpaceDN": None}, sid


def test_autospace_elements_sit_between_tabs_and_spacing(doc):
    for sid in OFF_IDS:
        names = [c.tag.split("}")[1] for c in ppr_of(doc, sid)]
        assert names.index("autoSpaceDE") + 1 == names.index("autoSpaceDN") < names.index("spacing"), (sid, names)
        if "tabs" in names:
            assert names.index("tabs") < names.index("autoSpaceDE"), (sid, names)
        if "pBdr" in names:
            assert names.index("pBdr") < names.index("autoSpaceDE"), (sid, names)


def test_styles_xml_passes_the_schema_order_check(doc):
    xml = etree.tostring(doc.styles.element)
    assert check_part(xml, "styles.xml") == []


def test_markdown_build_headings_get_the_switches_through_their_style(built_sample):
    work, _, _ = built_sample
    with zipfile.ZipFile(work / "thesis.docx") as z:
        styles = etree.fromstring(z.read("word/styles.xml"))
        document = etree.fromstring(z.read("word/document.xml"))
    used = {p.find(qn("w:pPr")).find(qn("w:pStyle")).get(qn("w:val"))
            for p in document.iter(qn("w:p")) if p.find(qn("w:pPr")) is not None and p.find(qn("w:pPr")).find(qn("w:pStyle")) is not None}
    assert {"Heading1", "Heading2", "Heading3", "TOC1", "TOCHeading", "AppendixTitle"} <= used
    for sid in ("Heading1", "Heading2", "Heading3", "TOC1", "TOCHeading", "AppendixTitle", "Header"):
        ppr = styles.xpath(f'w:style[@w:styleId="{sid}"]/w:pPr', namespaces=NS)[0]
        assert switches(ppr) == {"autoSpaceDE": "0", "autoSpaceDN": "0"}, sid
    for sid in ("ThesisBody", "TableText", "FigureCaption", "TableCaption", "FootnoteText"):
        ppr = styles.xpath(f'w:style[@w:styleId="{sid}"]/w:pPr', namespaces=NS)[0]
        assert switches(ppr) == {"autoSpaceDE": None, "autoSpaceDN": None}, sid
