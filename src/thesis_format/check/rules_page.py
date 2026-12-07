"""Page set-up, headers, footers and page numbers of every section (spec 3.2, 7)."""
from __future__ import annotations

from typing import Optional

from docx.oxml.ns import qn

from thesis_format.analyze import docx_patterns as pat
from thesis_format.analyze.docx_reader import field_kinds, norm
from thesis_format.check.context import Context
from thesis_format.check.report import ERROR, MANUAL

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
    for n, section in enumerate(sections, start=1):
        where = f"第 {n} 节"
        measures = (
            ("纸张宽度", "page.size", section.page_width, page.width), ("纸张高度", "page.size", section.page_height, page.height),
            ("上边距", "page.margin", section.top_margin, page.margin_top), ("下边距", "page.margin", section.bottom_margin, page.margin_bottom),
            ("左边距", "page.margin", section.left_margin, page.margin_left), ("右边距", "page.margin", section.right_margin, page.margin_right),
            ("装订线", "page.margin", section.gutter, page.gutter), ("页眉距", "page.margin", section.header_distance, page.header_distance),
            ("页脚距", "page.margin", section.footer_distance, page.footer_distance),
        )
        for name, code, actual, wanted in measures:
            if actual is None:
                ctx.report.mark_undetermined(name)
            elif abs(actual.mm - wanted.mm()) > _TOLERANCE_MM:
                ctx.report.add(ERROR, code, f"{name}是 {actual.mm:.1f} mm，应为 {wanted.mm():.1f} mm", where)
        kind = section._sectPr.find(qn("w:type"))
        section_type = kind.get(qn("w:val")) if kind is not None else "nextPage"  # the default of the schema
        if section_type != "nextPage":
            ctx.report.add(ERROR, "page.section_type", f"分节符的类型是 {section_type}，应为下一页（nextPage）", where)
        _check_header(ctx, section, where, expected.get(n))
        footer = _defined(sections, n - 1, "footer")
        if footer is None or not any("PAGE" in field_kinds(p._p) for p in footer.paragraphs):
            ctx.report.add(ERROR, "page.number_missing", "页脚里没有页码（PAGE 域）", where)
        if first_chapter is not None:
            _check_number(ctx, section, n, first_chapter, where)


def _check_header(ctx: Context, section, where: str, expected: Optional[str]) -> None:
    """Own header, left text, right text, a bottom border and one right tab stop at the right edge of the text."""
    cfg = ctx.profile.header
    if section.header.is_linked_to_previous:
        ctx.report.add(ERROR, "page.header_linked", "这一节没有自己的页眉（没有 headerReference，会沿用前一节），每一节要写自己的页眉", where)
        return
    paragraphs = [p for p in section.header.paragraphs if p.text.strip()]
    if not paragraphs:
        ctx.report.add(ERROR, "page.header_missing", f"没有页眉（应为「{cfg.left_text}」加右侧章名）", where)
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


def _check_number(ctx: Context, section, n: int, first_chapter: int, where: str) -> None:
    pg = section._sectPr.find(qn("w:pgNumType"))
    fmt = pg.get(qn("w:fmt")) if pg is not None and pg.get(qn("w:fmt")) else "decimal"
    start = pg.get(qn("w:start")) if pg is not None else None
    numbers = ctx.profile.page_numbers
    wanted = numbers.front_format if n < first_chapter else numbers.body_format
    if fmt != wanted:
        ctx.report.add(ERROR, "page.number_format", f"页码格式是{_FORMAT_NAME.get(fmt, fmt)}，应为{_FORMAT_NAME[wanted]}", where)
    if n == first_chapter and start != "1":
        ctx.report.add(ERROR, "page.number_start", "第一章所在的节的页码没有从 1 开始", where)
    elif n == 1 and n != first_chapter and start not in (None, "1"):
        ctx.report.add(ERROR, "page.number_start", "第一节的页码没有从 I 开始", where)
    elif n not in (1, first_chapter) and start is not None:
        ctx.report.add(ERROR, "page.number_restart", "这一节重新起始了页码，应该接着上一节编号", where)
