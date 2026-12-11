"""The declaration page, built from the structured fragments of the profile."""
from __future__ import annotations

from docx.document import Document

from paiban_gou.layout.fields import tc_field
from paiban_gou.layout.styles import style_id
from paiban_gou.layout.xmlutil import add_to_ppr, append_to_body, el, new_paragraph, tab_run, text_run
from paiban_gou.profile import DeclLine, DeclPara, DeclTitle, Profile


def add_blank_pages(doc: Document, pages: int = 1) -> None:
    """``pages`` blank pages (the cover, or the declaration the user has to insert): empty paragraphs, the second and
    later ones starting a page of their own. No text on them: what to do is said in the build output and in check."""
    for n in range(pages):
        p = new_paragraph(style_id("normal"))
        if n:
            add_to_ppr(p, el("pageBreakBefore"))
        append_to_body(doc, p)


def add_declaration_page(doc: Document, profile: Profile, own: bool, blank_pages: int) -> None:
    """The declaration of the thesis: the user's own wording from the profile (``own``), otherwise blank pages."""
    if own:
        add_declaration(doc, profile)
    else:
        add_blank_pages(doc, blank_pages)


def add_declaration(doc: Document, profile: Profile) -> None:
    """Write the declaration page from the structured fragments of the profile: the user's own wording
    (declaration_placeholders is empty, see build.front_matter.prepare). A declaration the user does not provide is
    a blank page (add_blank_pages)."""
    for fragment in profile.declaration.fragments:
        if isinstance(fragment, DeclTitle):
            # normally both titles have no outline level and the TOC entry comes from a TC field;
            # with in_toc (fallback) the title itself is a level-1 heading
            p = new_paragraph(style_id("heading_1" if fragment.in_toc else "decl_title"))
            p.append(text_run(fragment.text))
            if fragment.toc_entry:
                for run in tc_field(fragment.toc_entry, 1):
                    p.append(run)
        elif isinstance(fragment, DeclPara):
            p = new_paragraph(style_id("decl_body"))
            p.append(text_run(fragment.text))
        else:
            assert isinstance(fragment, DeclLine)
            p = new_paragraph(style_id("decl_line"))
            if fragment.tabs:
                add_to_ppr(
                    p,
                    el("tabs", *[el("tab", val=t.align, pos=t.pos.twips()) for t in fragment.tabs]),
                )
            if fragment.space_before.value:
                add_to_ppr(p, el("spacing", before=fragment.space_before.twips()))
            for i, piece in enumerate(fragment.text.split("\t")):
                if i:
                    p.append(tab_run())
                if piece:
                    p.append(text_run(piece))
        append_to_body(doc, p)
