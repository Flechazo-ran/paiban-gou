import pytest
from docx import Document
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


@pytest.fixture()
def docx_path(built_sample):
    """The built sample thesis (never modify it; use ``edited``)."""
    return built_sample[0] / "thesis.docx"


@pytest.fixture()
def apply_rule(built_sample):
    """``apply_rule(path, *rules, structure=None)``: build the context of a file, run the rules, return the report."""
    from thesis_format.check.context import build_context
    from thesis_format.check.report import Report

    def run(path, *rules, structure=None):
        report = Report(source=path.name, school="bigc")
        ctx = build_context(path, built_sample[1], structure, report)
        for rule in rules:
            rule(ctx)
        return report

    return run


@pytest.fixture()
def edited(tmp_path, built_sample):
    """``edited(change)``: a copy of the built sample thesis after ``change(doc)`` ran on it; returns its path."""

    def make(change, name: str = "edited.docx"):
        work, _, _ = built_sample
        doc = Document(str(work / "thesis.docx"))
        change(doc)
        out = tmp_path / name
        doc.save(str(out))
        return out

    return make
