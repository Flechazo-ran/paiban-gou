import pytest
from docx.oxml import parse_xml

from thesis_format.layout.package import new_document

NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


@pytest.fixture()
def doc_with():
    """``doc_with(styles_xml, body_xml)``: a blank document with exactly these styles and body children."""

    def make(styles_xml: str, body_xml: str):
        doc = new_document()
        styles = doc.styles.element
        for child in list(styles):
            styles.remove(child)
        for node in list(parse_xml(f"<w:styles {NS}>{styles_xml}</w:styles>")):
            styles.append(node)
        anchor = doc.element.body[-1]  # the section properties
        for node in list(parse_xml(f"<w:body {NS}>{body_xml}</w:body>")):
            anchor.addprevious(node)
        return doc

    return make
