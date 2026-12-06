"""settings.xml: update-fields flag, compatibility mode and math font."""
from __future__ import annotations

from docx.document import Document
from docx.oxml import parse_xml

from thesis_format.profile import Profile

#: Word 2013+ layout. Section breaks (next page) keep the space-before of the
#: first paragraph in this mode; see the plan's research notes.
COMPAT_MODE = 15

_NS = (
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
)


def apply_settings(doc: Document, profile: Profile, *, footnotes: bool) -> None:
    """Rebuild settings.xml. Element order follows the CT_Settings schema."""
    parts = [
        '<w:zoom w:percent="100"/>',
        '<w:defaultTabStop w:val="420"/>',
        '<w:characterSpacingControl w:val="doNotCompress"/>',
    ]
    if profile.toc.update_fields_on_open:
        parts.append('<w:updateFields w:val="true"/>')
    if footnotes:
        parts.append('<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>')
    parts.append(
        "<w:compat>"
        '<w:useFELayout/>'
        f'<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{COMPAT_MODE}"/>'
        '<w:compatSetting w:name="overrideTableStyleFontSizeAndJustification" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>'
        '<w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>'
        '<w:compatSetting w:name="doNotFlipMirrorIndents" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>'
        "</w:compat>"
    )
    parts.append(f'<m:mathPr><m:mathFont m:val="{profile.fonts.math}"/></m:mathPr>')
    parts.append('<w:themeFontLang w:val="en-US" w:eastAsia="zh-CN"/>')
    parts.append('<w:decimalSymbol w:val="."/>')
    parts.append('<w:listSeparator w:val=","/>')
    new = parse_xml(f"<w:settings {_NS}>{''.join(parts)}</w:settings>")
    root = doc.settings.element
    for child in list(root):
        root.remove(child)
    for child in list(new):
        root.append(child)
