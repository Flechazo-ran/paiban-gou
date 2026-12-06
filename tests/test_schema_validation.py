"""Optional: validate the generated parts against the ECMA-376 Transitional schema.

The schema files are not part of the repository. Point ``OOXML_XSD_DIR`` at a
folder that holds ``wml.xsd`` and the files it imports; without it these tests
are skipped (they are not required in CI).
"""
import os
import zipfile
from pathlib import Path

import pytest
from lxml import etree

XSD_DIR = os.environ.get("OOXML_XSD_DIR", "")
pytestmark = pytest.mark.skipif(
    not (XSD_DIR and (Path(XSD_DIR) / "wml.xsd").is_file()),
    reason="set OOXML_XSD_DIR to a folder with the ECMA-376 Transitional wml.xsd",
)

MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"


def strip_mc(root):
    """Drop mc:Ignorable (python-docx's header template carries it); Word consumes it before validation."""
    for element in root.iter():
        element.attrib.pop(MC + "Ignorable", None)
    return root


@pytest.fixture(scope="module")
def schema():
    return etree.XMLSchema(etree.parse(str(Path(XSD_DIR) / "wml.xsd")))


def test_all_generated_wordprocessingml_parts_are_schema_valid(built_sample, schema):
    work, _, _ = built_sample
    errors = []
    with zipfile.ZipFile(work / "thesis.docx") as z:
        parts = [n for n in z.namelist() if n.startswith("word/") and n.endswith(".xml")]
        assert len(parts) >= 30  # document, styles, settings, footnotes, 14 headers, 14 footers
        for name in parts:
            root = strip_mc(etree.fromstring(z.read(name)))
            if not schema.validate(root):
                errors += [f"{name}:{e.line}: {e.message[:200]}" for e in list(schema.error_log)[:3]]
    assert errors == []
