"""Style option ``autospace``: the bigc profile keeps Word's automatic CJK-Latin spacing everywhere (like the template);
the option itself stays for schools that want it off."""
import zipfile

import pytest
from docx.oxml.ns import qn
from lxml import etree

from paiban_gou.layout.package import new_document
from paiban_gou.layout.styles import STYLE_IDS, build_styles
from paiban_gou.profile import OPTIONAL_STYLES, StyleSpec, load_profile

from test_xml_order import check_part

NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

#: the styles that were switched off by 5cb3c08 and are back to the default (the template leaves them on)
FORMER_OFF_KEYS = ("heading_1", "heading_2", "heading_3", "toc_title", "appendix_title", "decl_title",
                   "toc_1", "toc_2", "toc_3", "header")
#: what a school that wants the switch off writes (its profile builds the styles with ``autospace: false``)
OFF_KEYS = FORMER_OFF_KEYS
OFF_IDS = tuple(STYLE_IDS[k] for k in OFF_KEYS)


@pytest.fixture(scope="module")
def profile():
    return load_profile("bigc")


@pytest.fixture()
def doc(profile):
    d = new_document()
    build_styles(d, profile)
    return d


@pytest.fixture()
def off_profile(profile):
    """A copy of the bigc profile whose heading, TOC and header styles have ``autospace: false``."""
    copy = profile.model_copy(deep=True)
    for key in OFF_KEYS:
        copy.styles[key] = copy.styles[key].model_copy(update={"autospace": False})
    return copy


@pytest.fixture()
def off_doc(off_profile):
    d = new_document()
    build_styles(d, off_profile)
    return d


def ppr_of(doc, sid):
    return doc.styles.element.xpath(f'w:style[@w:styleId="{sid}"]/w:pPr')[0]


def switches(ppr) -> dict[str, str]:
    return {name: (ppr.find(qn(f"w:{name}")).get(qn("w:val")) if ppr.find(qn(f"w:{name}")) is not None else None)
            for name in ("autoSpaceDE", "autoSpaceDN")}


def test_the_spec_field_defaults_to_on():
    assert StyleSpec(name="x", size=12).autospace is True


NONE = {"autoSpaceDE": None, "autoSpaceDN": None}


@pytest.mark.parametrize("key", FORMER_OFF_KEYS)
def test_bigc_headings_toc_and_header_keep_the_automatic_spacing(profile, doc, key):
    assert profile.styles[key].autospace is True
    assert switches(ppr_of(doc, STYLE_IDS[key])) == NONE


@pytest.mark.parametrize("key", [k for k in STYLE_IDS if k not in OPTIONAL_STYLES])  # bigc has no optional style
def test_no_bigc_style_writes_autospace_elements(profile, doc, key):
    assert profile.styles[key].autospace is True
    for ppr in doc.styles.element.xpath(f'w:style[@w:styleId="{STYLE_IDS[key]}"]/w:pPr'):
        assert switches(ppr) == NONE


def test_the_bigc_profile_file_has_no_autospace_key(root):
    assert "autospace" not in (root / "schools" / "bigc" / "master" / "profile.yaml").read_text(encoding="utf-8")


def test_derived_text_and_reference_styles_have_no_autospace_elements(doc):
    for sid in ("ThesisBody", "ThesisBodyAfterTable", "ThesisBodyMath", "ThesisAppendixBodyMath", "ThesisReference1",
                "ThesisReference3", "ThesisEquationGap"):
        assert switches(ppr_of(doc, sid)) == NONE, sid


@pytest.mark.parametrize("key", OFF_KEYS)
def test_a_profile_with_autospace_false_writes_the_elements(off_profile, off_doc, key):
    assert off_profile.styles[key].autospace is False
    assert switches(ppr_of(off_doc, STYLE_IDS[key])) == {"autoSpaceDE": "0", "autoSpaceDN": "0"}


def test_autospace_elements_sit_between_tabs_and_spacing(off_doc):
    for sid in OFF_IDS:
        names = [c.tag.split("}")[1] for c in ppr_of(off_doc, sid)]
        assert names.index("autoSpaceDE") + 1 == names.index("autoSpaceDN") < names.index("spacing"), (sid, names)
        if "tabs" in names:
            assert names.index("tabs") < names.index("autoSpaceDE"), (sid, names)
        if "pBdr" in names:
            assert names.index("pBdr") < names.index("autoSpaceDE"), (sid, names)


def test_styles_xml_passes_the_schema_order_check(doc, off_doc):
    for d in (doc, off_doc):
        assert check_part(etree.tostring(d.styles.element), "styles.xml") == []


def test_markdown_build_has_no_autospace_element_in_any_style_or_paragraph(built_sample):
    work, _, _ = built_sample
    with zipfile.ZipFile(work / "thesis.docx") as z:
        styles = etree.fromstring(z.read("word/styles.xml"))
        document = etree.fromstring(z.read("word/document.xml"))
    assert not styles.xpath("//w:autoSpaceDE | //w:autoSpaceDN", namespaces=NS)
    assert not document.xpath("//w:autoSpaceDE | //w:autoSpaceDN", namespaces=NS)
