"""Page set-up, headers, footers and page numbers of every section (spec 3.2, 7)."""
from __future__ import annotations

from typing import Optional

from docx.oxml.ns import qn

from paiban_gou.analyze import docx_patterns as pat
from paiban_gou.analyze.docx_reader import field_kinds, norm
from paiban_gou.build.front_matter import blank_pages_of
from paiban_gou.check.context import Context
from paiban_gou.check.report import ERROR, MANUAL

_FORMAT_NAME = {"upperRoman": "大写罗马数字", "lowerRoman": "小写罗马数字", "decimal": "阿拉伯数字"}
_TOLERANCE_MM = 0.5
_TOLERANCE_TWIPS = 20


def _defined(sections, i: int, kind: str):
    """The footer a section really shows: its own, else the nearest one before it."""
    for j in range(i, -1, -1):
        part = getattr(sections[j], kind)
        if not part.is_linked_to_previous:
            return part
    return None


def expected_header_texts(ctx: Context) -> dict[int, str]:
    """Section number -> what the right-hand header text of that section has to be, from the first block of the
    section that names its part: a part title, a chapter title (without "第N章"), the conclusion, the references,
    the acknowledgement, an appendix (its title). Same rule as ``part_header`` of the build. Sections without
    such a block are not in the result."""
    if not ctx.has_roles:
        return {}
    profile = ctx.profile
    parts = profile.parts
    titles = {norm(parts[k].title).lower(): k for k in ("abstract", "abstract_en", "toc", "figures", "tables", "symbols")}
    declaration = {norm(f.text).lower() for f in (profile.declaration.fragments if profile.declaration else [])
                   if f.kind == "title"}
    wanted: dict[int, str] = {}
    for pos, block in enumerate(ctx.blocks):
        if block.section in wanted or block.is_table:
            continue
        key, text = norm(block.text).lower(), None
        if block.role in ("discard", "heading_1") and key in titles:
            text = profile.part_header(titles[key])
        elif block.role == "discard" and key in declaration:
            text = profile.part_header("declaration")
        elif block.role == "heading_1" and pat.CHAPTER_RE.match(block.text.strip()):
            text = pat.strip_heading_number(block.text, 1)[1].strip()
        elif block.role in ("conclusion", "references_heading", "acknowledgement"):
            text = profile.part_header({"references_heading": "references"}.get(block.role, block.role))
        elif block.role == "appendix_heading":
            found = pat.APPENDIX_RE.match(block.text.strip())
            rest = found.group(2).strip() if found else ""
            following = ctx.blocks[pos + 1] if pos + 1 < len(ctx.blocks) else None
            if not rest and following is not None and following.role == "appendix_title":
                rest = following.text.strip()  # "附录A" stands alone, the title is the next line
            text = rest or block.text.strip()
        if text is not None:
            wanted[block.section] = text
    return wanted


def blank_cover_sections(ctx: Context) -> set[int]:
    """The blank pages build left for the cover (section 1) and, right after it, for the declaration (section 2):
    no header and no page number, as the thesis was written."""
    blank = blank_pages_of(ctx.doc)
    if blank is None:
        return set()
    held = {n for n in blank.merged if n != blank.merged_back}  # the school's own pages (a declaration at the back has a header)
    blank_declaration = blank.declaration and (not blank.merged or blank.declaration_blank) and blank.at == "front"
    return held | ({1} if blank.cover else set()) | ({blank.declaration_section()} if blank_declaration else set())


def cover_sections(ctx: Context) -> set[int]:
    """The sections at the start that hold only the cover and the declaration (no header, no page number): every
    block with text in them is one analyze discards (the cover before the abstract, the declaration page)."""
    return _cover_sections(ctx) | blank_cover_sections(ctx)


def _cover_sections(ctx: Context) -> set[int]:
    if not ctx.has_roles:
        return set()
    parts = ctx.profile.parts
    front_titles = {norm(parts[k].title).lower() for k in ("abstract", "abstract_en", "toc", "figures", "tables", "symbols")}
    front_titles |= pat.ABSTRACT_TITLES | pat.ABSTRACT_EN_TITLES | pat.LIST_TITLES
    found: set[int] = set()
    for block in ctx.blocks:
        if not norm(block.text) and not block.is_table:
            continue
        # the contents and the lists are discarded too (build writes them again): their title ends the cover
        if block.role != "discard" or norm(block.text).lower() in front_titles:
            break
        found.add(block.section)
    if found and max(found) == max(b.section for b in ctx.blocks):
        return set()  # nothing but discarded blocks: not a document this check understands
    # a section holding the first block after the cover is not a cover section
    first = next((b.section for b in ctx.blocks if (b.role != "discard" or norm(b.text).lower() in front_titles)
                  and (norm(b.text) or b.is_table)), None)
    return {n for n in found if first is None or n < first}


def plain_cover_sections(ctx: Context, cover: set[int]) -> set[int]:
    """The cover sections without a declaration title: the cover itself, laid out as its source had it, so the
    margins of the profile do not apply to it."""
    titles = {norm(f.text) for f in (ctx.profile.declaration.fragments if ctx.profile.declaration else [])
              if f.kind == "title"} | pat.DECLARATION_TITLES
    with_title = {b.section for b in ctx.blocks if b.section in cover and norm(b.text) in titles}
    return cover - with_title


def check_page(ctx: Context) -> None:
    sections = ctx.doc.sections
    page = ctx.profile.page
    first_chapter: Optional[int] = None
    if ctx.has_roles:
        first_chapter = next((b.section for b in ctx.blocks
                              if b.role == "heading_1" and pat.CHAPTER_RE.match(b.text.strip())), None)
    if first_chapter is None:
        ctx.report.mark_undetermined("页码格式（找不到第一章所在的节）")
    expected = expected_header_texts(ctx)
    cover = cover_sections(ctx)
    plain = plain_cover_sections(ctx, cover)
    first_numbered = next((n for n in range(1, len(sections) + 1) if n not in cover), 1)
    blank = blank_pages_of(ctx.doc)
    own_pages = set(blank.merged) if blank is not None else set()  # the school's own pages keep their page set-up
    for n, section in enumerate(sections, start=1):
        where = f"第 {n} 节"
        if n in plain:  # the cover keeps the page set-up of its source; only its header and number are checked
            _check_no_header(ctx, section, where, "封面")
            footer = _defined(sections, n - 1, "footer")
            if footer is not None and any("PAGE" in field_kinds(p._p) for p in footer.paragraphs):
                ctx.report.add(ERROR, "page.number_unwanted", "封面不编页码，页脚里不该有页码（PAGE 域）", where)
            continue
        measures = (
            ("纸张宽度", "page.size", section.page_width, page.width), ("纸张高度", "page.size", section.page_height, page.height),
            ("上边距", "page.margin", section.top_margin, page.margin_top), ("下边距", "page.margin", section.bottom_margin, page.margin_bottom),
            ("左边距", "page.margin", section.left_margin, page.margin_left), ("右边距", "page.margin", section.right_margin, page.margin_right),
            ("装订线", "page.margin", section.gutter, page.gutter), ("页眉距", "page.margin", section.header_distance, page.header_distance),
            ("页脚距", "page.margin", section.footer_distance, page.footer_distance),
        )
        for name, code, actual, wanted in (() if n in own_pages else measures):
            if actual is None:
                ctx.report.mark_undetermined(name)
            elif abs(actual.mm - wanted.mm()) > _TOLERANCE_MM:
                ctx.report.add(ERROR, code, f"{name}是 {actual.mm:.1f} mm，应为 {wanted.mm():.1f} mm", where)
        kind = section._sectPr.find(qn("w:type"))
        section_type = kind.get(qn("w:val")) if kind is not None else "nextPage"  # the default of the schema
        if section_type != "nextPage" and n not in own_pages:
            ctx.report.add(ERROR, "page.section_type", f"分节符的类型是 {section_type}，应为下一页（nextPage）", where)
        front = first_chapter is not None and n < first_chapter
        if n in cover:
            _check_no_header(ctx, section, where, "声明页")
        elif front and not ctx.profile.header.in_front:
            _check_no_header(ctx, section, where, "前置部分（摘要、目录等）")
        else:
            _check_header(ctx, section, where, expected.get(n))
        footer = _defined(sections, n - 1, "footer")
        has_number = footer is not None and any("PAGE" in field_kinds(p._p) for p in footer.paragraphs)
        if n in cover:
            if has_number:
                ctx.report.add(ERROR, "page.number_unwanted", "封面和紧跟封面的声明页不编页码，页脚里不该有页码（PAGE 域）", where)
            continue
        if not has_number:
            ctx.report.add(ERROR, "page.number_missing", "页脚里没有页码（PAGE 域）", where)
        if first_chapter is not None:
            _check_number(ctx, section, n, first_chapter, first_numbered, where)


def _check_no_header(ctx: Context, section, where: str, what: str) -> None:
    """A section that has no header: its own header part (not the previous one's), without text and without the
    header style's bottom border."""
    if section.header.is_linked_to_previous:
        ctx.report.add(ERROR, "page.header_linked", "这一节没有自己的页眉（没有 headerReference，会沿用前一节），每一节要写自己的页眉", where)
        return
    for paragraph in section.header.paragraphs:
        border = ctx.resolver.paragraph_format(paragraph._p).border_bottom
        if paragraph.text.strip():
            ctx.report.add(ERROR, "page.header_unwanted", f"{what}不要页眉，这里的页眉是「{paragraph.text.strip()}」", where)
            return
        if border is not None and border[0] not in ("nil", "none"):
            ctx.report.add(ERROR, "page.header_unwanted", f"{what}不要页眉，这里的页眉是空的，但还有一条下边框线", where)
            return


def _check_header(ctx: Context, section, where: str, expected: Optional[str]) -> None:
    """Own header, its text and a bottom border. Left-text layout: the left text, the right text and one right tab
    stop at the right edge of the text. Centred layout: exactly the centred text, centred."""
    cfg = ctx.profile.header
    if section.header.is_linked_to_previous:
        ctx.report.add(ERROR, "page.header_linked", "这一节没有自己的页眉（没有 headerReference，会沿用前一节），每一节要写自己的页眉", where)
        return
    paragraphs = [p for p in section.header.paragraphs if p.text.strip()]
    if not paragraphs:
        want = f"「{cfg.center_text}」" if cfg.centered else f"「{cfg.left_text}」加右侧章名"
        ctx.report.add(ERROR, "page.header_missing", f"没有页眉（应为{want}）", where)
        return
    if cfg.centered:
        _check_centered_header(ctx, paragraphs[0], where)
        return
    left, _, right = paragraphs[0].text.partition("\t")
    if left.strip() != cfg.left_text:
        ctx.report.add(ERROR, "page.header_text", f"页眉左侧不是「{cfg.left_text}」", where)
    right = right.strip()
    if not right:
        ctx.report.add(ERROR, "page.header_right", "页眉右侧没有写章名", where)
    else:
        if expected is not None and norm(right) != norm(expected):
            ctx.report.add(ERROR, "page.header_right_text", f"页眉右侧是「{right}」，应为「{expected}」", where)
        if len(right) > cfg.max_right_chars:
            ctx.report.add(MANUAL, "manual.long_header",
                           f"页眉右侧「{right}」有 {len(right)} 个字，超过 {cfg.max_right_chars} 个字，一行可能放不下", where)
    fmt = ctx.resolver.paragraph_format(paragraphs[0]._p)
    border = fmt.border_bottom
    if border is None or border[0] in ("nil", "none") or abs(border[1] - round(cfg.border.pt() * 8)) > 1:
        ctx.report.add(ERROR, "page.header_border", f"页眉下面没有 {cfg.border.pt():g} 磅的下边框", where)
    want = cfg.right_tab.twips()
    right_tab = [pos for pos, kind in fmt.tabs.items() if kind == "right" and abs(pos - want) <= _TOLERANCE_TWIPS]
    if not right_tab:
        ctx.report.add(ERROR, "page.header_tab", f"页眉里没有对齐到版心右边界（{cfg.right_tab.mm():g} mm）的右对齐制表位", where)
    elif len(fmt.tabs) > len(right_tab):
        ctx.report.add(ERROR, "page.header_tab", "页眉里还有别的制表位（比如样式带来的居中制表位），右侧文字会跑偏", where)


def _check_centered_header(ctx: Context, paragraph, where: str) -> None:
    cfg = ctx.profile.header
    if norm(paragraph.text) != norm(cfg.center_text):
        ctx.report.add(ERROR, "page.header_text", f"页眉是「{paragraph.text.strip()}」，应为「{cfg.center_text}」", where)
    fmt = ctx.resolver.paragraph_format(paragraph._p)
    if "align" not in fmt.unresolved and fmt.align != "center":
        ctx.report.add(ERROR, "page.header_align", "页眉文字应为居中", where)
    border = fmt.border_bottom
    if border is None or border[0] in ("nil", "none") or abs(border[1] - round(cfg.border.pt() * 8)) > 1:
        ctx.report.add(ERROR, "page.header_border", f"页眉下面没有 {cfg.border.pt():g} 磅的下边框", where)


def _check_number(ctx: Context, section, n: int, first_chapter: int, first_numbered: int, where: str) -> None:
    pg = section._sectPr.find(qn("w:pgNumType"))
    fmt = pg.get(qn("w:fmt")) if pg is not None and pg.get(qn("w:fmt")) else "decimal"
    start = pg.get(qn("w:start")) if pg is not None else None
    numbers = ctx.profile.page_numbers
    wanted = numbers.front_format if n < first_chapter else numbers.body_format
    if fmt != wanted:
        ctx.report.add(ERROR, "page.number_format", f"页码格式是{_FORMAT_NAME.get(fmt, fmt)}，应为{_FORMAT_NAME[wanted]}", where)
    if n == first_chapter and start != "1":
        ctx.report.add(ERROR, "page.number_start", "第一章所在的节的页码没有从 1 开始", where)
    elif n == first_numbered and n != first_chapter and start not in (None, "1"):
        ctx.report.add(ERROR, "page.number_start", "第一个编页码的节没有从 I 开始", where)
    elif n not in (first_numbered, first_chapter) and start is not None:
        ctx.report.add(ERROR, "page.number_restart", "这一节重新起始了页码，应该接着上一节编号", where)
