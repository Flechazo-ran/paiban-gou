"""Table of contents and the figure / table lists, written as TOC fields.

A field is written complete (begin, instruction, separate, placeholder, end) so
the page is not blank before the user updates fields. ``settings.xml`` also asks
the application to update fields when the file is opened.
"""
from __future__ import annotations

from docx.document import Document

from thesis_format.layout.fields import complex_field
from thesis_format.layout.styles import style_id
from thesis_format.layout.xmlutil import append_to_body, new_paragraph, text_run
from thesis_format.profile import Profile

#: list keys -> the style (profile key) whose paragraphs they collect
LIST_STYLE_KEY = {"figures": "figure_caption", "tables": "table_caption"}


def main_toc_instruction(profile: Profile) -> str:
    """``\\f`` makes the TOC also collect TC fields (the declaration page entry)."""
    base = f'TOC \\o "1-{profile.toc.levels}" \\h \\z \\u'
    return base + (" \\f" if profile.declaration_toc_entry else "")


def list_instruction(profile: Profile, key: str) -> str:
    # The style name in \t must match the real style name exactly. The list
    # separator inside \t follows the system list separator (see research notes).
    name = profile.styles[LIST_STYLE_KEY[key]].name
    return f'TOC \\h \\z \\t "{name},1"'


def _add_field(doc: Document, profile: Profile, instruction: str, placeholder: str) -> None:
    """begin / instruction / separate / placeholder in one paragraph, ``end`` in the next.

    This is how Word itself lays out a TOC: the closing paragraph carries the
    field end (and, here, the section break), so updating the field never
    touches the section properties.
    """
    runs = complex_field(instruction, placeholder, dirty=True)
    first = new_paragraph(style_id("toc_1"))
    for run in runs[:-1]:
        first.append(run)
    last = new_paragraph(style_id("toc_1"))
    last.append(runs[-1])
    append_to_body(doc, first)
    append_to_body(doc, last)


def add_toc(doc: Document, profile: Profile) -> None:
    """Title ("目录", not itself listed) and the TOC field."""
    title = new_paragraph(style_id("toc_title"))
    title.append(text_run(profile.parts["toc"].title))
    append_to_body(doc, title)
    _add_field(doc, profile, main_toc_instruction(profile), profile.toc.placeholder)


def add_list(doc: Document, profile: Profile, key: str) -> None:
    """Title as a level-1 heading (it is listed in the TOC) and a ``\\t`` TOC field."""
    title = new_paragraph(style_id("heading_1"))
    title.append(text_run(profile.parts[key].title))
    append_to_body(doc, title)
    _add_field(doc, profile, list_instruction(profile, key), profile.toc.list_placeholder)
