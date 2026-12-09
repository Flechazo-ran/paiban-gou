"""The declaration page, built from the structured fragments of the profile."""
from __future__ import annotations

from docx.document import Document

from paiban_gou.layout.fields import tc_field
from paiban_gou.layout.styles import style_id
from paiban_gou.layout.xmlutil import add_to_ppr, append_to_body, el, new_paragraph, tab_run, text_run
from paiban_gou.placeholders import PLACEHOLDER_COLOR, declaration_placeholders
from paiban_gou.profile import DeclLine, DeclPara, DeclTitle, Profile
from paiban_gou.report import BuildWarning


def add_declaration(doc: Document, profile: Profile, warnings: list[BuildWarning] | None = None,
                    copied: list | None = None) -> None:
    """Write the declaration page. A paragraph whose wording the user has not provided (a placeholder of the
    example file) is written in red and reported as a warning.

    ``copied``: the declaration taken from the draft or the template (build.front_matter), put in as it is; the titles
    the profile lists in the contents get their TC field, so the contents still have the entry."""
    if copied:
        _add_copied(doc, profile, copied)
        return
    left = declaration_placeholders(profile)
    if left and warnings is not None:
        warnings.append(BuildWarning(
            "declaration", f"声明页有 {len(left)} 段是占位文字（学校的声明原文不随仓库发布），已用红字写入。"
            "请从学校模板复制原文填进自己的 declaration.yaml（见 README），再重新排版"))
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
            p.append(text_run(fragment.text, color=PLACEHOLDER_COLOR if fragment.text in left else None))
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


def _add_copied(doc: Document, profile: Profile, copied: list) -> None:
    from paiban_gou.analyze.docx_reader import W, norm, para_text

    entries = [(norm(f.text), f.toc_entry or f.text) for f in profile.declaration.fragments
               if isinstance(f, DeclTitle) and (f.toc_entry or f.in_toc)] if profile.declaration else []
    paragraphs = [e for e in copied if e.tag == W + "p"]
    for title, entry in entries:
        target = next((p for p in paragraphs if norm(para_text(p)).startswith(title)), None)
        if target is None:  # the source names it differently: the entry goes on the first line of the page
            target = next((p for p in paragraphs if norm(para_text(p))), paragraphs[0] if paragraphs else None)
        if target is not None:
            for run in tc_field(entry, 1):
                target.append(run)
    for element in copied:
        append_to_body(doc, element)
