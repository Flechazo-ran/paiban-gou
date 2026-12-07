"""Download the ECMA-376 Transitional XML schemas into a folder, for tests/test_schema_validation.py.

    python3 scripts/fetch_xsd.py DIR

The schemas are not part of the repository (see the plan of P4 for the source and the licence note). The download
is checked against a pinned SHA-256, so a changed or broken file stops the run instead of changing test results.
Then set ``OOXML_XSD_DIR=DIR`` and run pytest.
"""
from __future__ import annotations

import hashlib
import io
import sys
import time
import urllib.request
import zipfile
from pathlib import Path

URL = "https://ecma-international.org/wp-content/uploads/ECMA-376-4_5th_edition_december_2016.zip"
SHA256 = "bd25da1109f73762356596918bf5ff8b74a1331642dba5f1c1d1dfc6bed34ecd"
INNER = "OfficeOpenXML-XMLSchema-Transitional.zip"
IMPORT = '<xsd:import namespace="http://www.w3.org/XML/1998/namespace"/>'
#: wml.xsd and the schemas it imports; a download that lacks one of them is refused
REQUIRED = ("wml.xsd", "shared-math.xsd", "shared-commonSimpleTypes.xsd", "shared-relationshipReference.xsd",
            "shared-customXmlSchemaProperties.xsd", "dml-wordprocessingDrawing.xsd", "dml-main.xsd")
#: wml.xsd imports the xml: namespace without a schemaLocation; this stands in for https://www.w3.org/2001/xml.xsd
XML_XSD = """<?xml version="1.0"?>
<xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema" targetNamespace="http://www.w3.org/XML/1998/namespace" xml:lang="en">
  <xs:attribute name="lang" type="xs:language"/>
  <xs:attribute name="space"><xs:simpleType><xs:restriction base="xs:NCName"><xs:enumeration value="default"/><xs:enumeration value="preserve"/></xs:restriction></xs:simpleType></xs:attribute>
  <xs:attribute name="base" type="xs:anyURI"/>
  <xs:attribute name="id" type="xs:ID"/>
</xs:schema>
"""


def download(url: str, tries: int = 3) -> bytes:
    for attempt in range(1, tries + 1):
        try:
            with urllib.request.urlopen(url, timeout=120) as response:
                return response.read()
        except OSError as exc:
            print(f"download failed ({attempt}/{tries}): {exc}", file=sys.stderr)
            if attempt == tries:
                raise
            time.sleep(5 * attempt)
    raise AssertionError("unreachable")


def main(argv: list[str]) -> int:
    if len(argv) != 2:
        print(__doc__, file=sys.stderr)
        return 2
    target = Path(argv[1])
    data = download(URL)
    digest = hashlib.sha256(data).hexdigest()
    if digest != SHA256:
        print(f"SHA-256 of the download is {digest}, expected {SHA256}", file=sys.stderr)
        return 1
    with zipfile.ZipFile(io.BytesIO(data)) as outer:
        member = next((n for n in outer.namelist() if Path(n).name == INNER), None)  # wherever the archive keeps it
        if member is None:
            print(f"{INNER} is not in the download", file=sys.stderr)
            return 1
        inner = zipfile.ZipFile(io.BytesIO(outer.read(member)))
    target.mkdir(parents=True, exist_ok=True)
    for info in inner.infolist():
        name = Path(info.filename).name  # flat, and never a path that leaves the folder
        if name.endswith(".xsd"):
            (target / name).write_bytes(inner.read(info))
    missing = [name for name in REQUIRED if not (target / name).is_file()]
    if missing:
        print(f"the schemas {missing} are not in the download", file=sys.stderr)
        return 1
    (target / "xml.xsd").write_text(XML_XSD, encoding="utf-8")
    wml = target / "wml.xsd"
    text = wml.read_text(encoding="utf-8")
    if IMPORT not in text:
        print("wml.xsd no longer has the expected xml: namespace import", file=sys.stderr)
        return 1
    wml.write_text(text.replace(IMPORT, IMPORT[:-2] + ' schemaLocation="xml.xsd"/>'), encoding="utf-8")
    print(f"schemas written to {target}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
