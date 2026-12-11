"""Build a thesis .docx from a Word draft and its structure.json (spec 6.1, 7).

The draft is read into memory and changed there; the original file is never written. The body is
taken apart, the blocks are formatted in place (the very same XML elements, so every relationship
id stays valid) and put back in the order the profile asks for, between generated titles, the table
of contents, the declaration page and freshly written sections, headers and footers.

Nothing may vanish silently: every child of ``w:body`` is accounted for. A block is emitted exactly
once (checked at the end); a marker between blocks (bookmark, comment range) travels with the next
block that is kept; a structure the build cannot place is refused up front (``preflight``).
The output is written to a temporary file in the same folder and replaces the old file only after
the self-check and the package check have passed.
"""
from __future__ import annotations

import copy
import io
import os
import re
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from lxml import etree

from paiban_gou.analyze import docx_patterns as pat
from paiban_gou.analyze.docx_analyzer import headings_without_parent
from paiban_gou.analyze.docx_preflight import find_textboxes, open_docx, preflight
from paiban_gou.analyze.docx_reader import BLOCK_TAGS, BODY_MARKER_TAGS, M, W, field_kinds, fields_of, in_textbox, norm, para_text
from paiban_gou.build import docx_blocks as blocks_
from paiban_gou.build.docx_citations import has_citation, superscript_citations
from paiban_gou.build.docx_clean import StyleMap, clean_note_part, clean_paragraph, fix_numbering, replace_styles
from paiban_gou.build.docx_renumber import RenumberReport, renumber
from paiban_gou.build.docx_text import insert_text_before_first_text
from paiban_gou.build.docx_package import drop_old_parts, drop_unreferenced_relationships, verify_package
from paiban_gou.build.from_markdown import BuildResult
from paiban_gou.build.base_file import NotInBase, check_result, plan_base, put_thesis_into_base
from paiban_gou.build.front_matter import Pages, finish_front, placed_notes, prepare
from paiban_gou.build.selfcheck import selfcheck
from paiban_gou.errors import BuildError, refuse_overwrite
from paiban_gou.layout.declaration import add_blank_pages, add_declaration_page
from paiban_gou.layout.footnotes import _AFTER_FOOTNOTE_PR
from paiban_gou.layout.package import save_document
from paiban_gou.layout.sections import SectionPlan, close_section, plan_section
from paiban_gou.layout.settings import apply_settings
from paiban_gou.layout.styles import EQUATION_GAP_ID, reference_style_id, style_id, text_style_id
from paiban_gou.layout.toc import add_list, add_toc
from paiban_gou.layout.xmlutil import append_to_body, new_paragraph, set_east_asia_hint, text_run
from paiban_gou.placeholders import Missing, find_missing, keywords_paragraph, placeholder_paragraph
from paiban_gou.profile import Profile
from paiban_gou.placeholders import declaration_placeholders
from paiban_gou.analyze.journal_front import block_ranges as _ranges
from paiban_gou.analyze.journal_front import journal_front_blocks, journal_front_message
from paiban_gou.report import ROLE_NAMES, BuildWarning, guess_warnings
from paiban_gou.structure import Structure, StructureError, load_structure, resolve_source

_TABLE_ROLES = {"table", "symbol_table", "equation", "discard"}
_HEADING_ROLES = ("heading_1", "heading_2", "heading_3", "conclusion", "references_heading", "acknowledgement",
                  "appendix_heading", "appendix_title")


@dataclass
class DocxBuildResult(BuildResult):
    written: bool = True  # False when a check failed and the output file was not touched
    renumber: RenumberReport | None = None  # what was numbered again (figures, tables, formulas, references)


@dataclass
class Item:
    index: int
    element: etree._Element
    role: str
    markers: list[etree._Element] = field(default_factory=list)  # bookmark and comment-range markers in front of it


@dataclass
class _Unit:
    key: str  # chapter | references | appendix | acknowledgement | symbols
    lead: Item
    items: list[Item] = field(default_factory=list)


@dataclass
class _Part:
    group: str  # "front" | "body"
    header: str
    emit: Callable[[], None]
    titled: bool = True  # starts with a level-1 title (the blank line of styles.title_spacer goes above it)


def _check_structure(structure: Structure, blocks: list[etree._Element]) -> None:
    if len(structure.blocks) != len(blocks):
        raise StructureError(
            f"structure.json 有 {len(structure.blocks)} 个块，初稿现在有 {len(blocks)} 个，对不上，请重新运行 analyze")
    for n, (b, element) in enumerate(zip(structure.blocks, blocks), start=1):
        is_table = element.tag == W + "tbl"
        if b.index != n or (b.kind == "table") != is_table:
            raise StructureError(f"第 {b.index} 个块和初稿对不上（类型不同），请重新运行 analyze")
        if is_table and b.role not in _TABLE_ROLES:
            raise StructureError(f"第 {b.index} 个块是表格，不能是 {b.role}")
        if not is_table and b.role in ("table", "symbol_table"):
            raise StructureError(f"第 {b.index} 个块是段落，不能是 {b.role}")


def _check_fields(blocks: list[etree._Element], discarded: set[int]) -> None:
    """A field (a cross reference, a contents list) that runs over several blocks is kept or dropped as a whole."""
    stack: list[int] = []
    for n, block in enumerate(blocks, start=1):
        for node in block.iter(W + "fldChar"):
            kind = node.get(W + "fldCharType")
            if kind == "begin":
                stack.append(n)
            elif kind == "end" and stack:
                start = stack.pop()
                if start != n and len({k in discarded for k in range(start, n + 1) if blocks[k - 1].tag != W + "tbl"}) > 1:
                    raise BuildError(
                        f"第 {start} 到第 {n} 个块之间有一个跨段落的域（目录、交叉引用等），其中有的块被丢弃、有的保留，"
                        "丢弃以后域会断开。请在 structure.json 里让这几个块都丢弃或都保留")


def _collect_items(structure: Structure, blocks: list[etree._Element], doc) -> tuple[list[Item], list[Item], list[etree._Element]]:
    """Kept items, dropped items and the markers after the last block. Every body child is accounted for.

    A bookmark or comment-range marker that stands between blocks belongs to the next block that is kept,
    so it keeps its place in the text even when the block next to it is dropped.
    """
    by_element = {id(b): (s.index, s.role) for s, b in zip(structure.blocks, blocks)}
    kept, dropped, pending = [], [], []
    for child in doc.element.body:
        if child.tag in BODY_MARKER_TAGS:
            pending.append(child)
        elif child.tag in BLOCK_TAGS:
            index, role = by_element[id(child)]
            if role == "discard":
                dropped.append(Item(index, child, role, pending))
            else:
                kept.append(Item(index, child, role, pending))
            pending = []
        elif child.tag != W + "sectPr":
            raise BuildError(f"正文里有没有登记去向的节点 {etree.QName(child).localname}")  # preflight refuses these
    carried: list[etree._Element] = []
    items = sorted(kept + dropped, key=lambda i: i.index)
    for item in items:
        carried += item.markers
        if item.role == "discard":
            item.markers = []
        else:
            item.markers, carried = carried, []
    return kept, dropped, carried + pending


def _split_front(items: list[Item]) -> tuple[dict[str, list[Item]], list[Item]]:
    """The abstract and the English abstract are *stretches* of the document, from the first to the last block
    that is theirs (text or keywords); a picture or table inside the stretch belongs to it."""
    spans: dict[str, tuple[int, int]] = {}
    for key, kw in (("abstract", "keywords"), ("abstract_en", "keywords_en")):
        found = [n for n, item in enumerate(items) if item.role in (key, kw)]
        if found:
            spans[key] = (found[0], found[-1])
    if len(spans) == 2 and not (spans["abstract"][1] < spans["abstract_en"][0] or spans["abstract_en"][1] < spans["abstract"][0]):
        raise BuildError("摘要和 ABSTRACT 的内容交错在一起，请在 structure.json 里把它们分开")
    front = {key: items[lo:hi + 1] for key, (lo, hi) in spans.items()}
    inside = {id(i) for group in front.values() for i in group}
    for group in front.values():
        for item in group:
            if item.role in _HEADING_ROLES or item.role in ("references_heading", "reference_item"):
                raise BuildError(f"第 {item.index} 个块（{item.role}）夹在摘要的正文和关键词之间，请检查它们的角色")
    return front, [i for i in items if id(i) not in inside]


_LEAD_ROLES = ("heading_1", "heading_2", "heading_3", "conclusion", "references_heading", "appendix_heading", "acknowledgement")


def _starts_symbols(items: list[Item], i: int) -> bool:
    """A level-1 heading starts the symbol list when a symbol table follows it before the next heading
    (a note may stand between the title and the table)."""
    if items[i].role != "heading_1":
        return False
    for later in items[i + 1:]:
        if later.role == "symbol_table":
            return True
        if later.role in _LEAD_ROLES:
            return False
    return False


def _group(items: list[Item]) -> list[_Unit]:
    units: list[_Unit] = []
    for i, item in enumerate(items):
        key = "symbols" if _starts_symbols(items, i) else {
            "heading_1": "chapter", "conclusion": "chapter", "references_heading": "references",
            "appendix_heading": "appendix", "acknowledgement": "acknowledgement"}.get(item.role)
        if key:
            units.append(_Unit(key, item))
        elif units:
            units[-1].items.append(item)
        else:
            raise BuildError(f"第 {item.index} 个块（{item.role}）前面没有标题。"
                             "请在 structure.json 里把它改成 discard，或者把它前面的标题改对")
    return units


def _heading_labels(profile: Profile, units: list[_Unit]) -> dict[int, str]:
    n = profile.numbering
    labels: dict[int, str] = {}
    roles = [(unit.lead.index, unit.lead.role) for unit in units if unit.key == "chapter"]
    for unit in units:
        if unit.key == "chapter":
            roles += [(item.index, item.role) for item in unit.items]
    roles.sort()
    for index in headings_without_parent(roles):
        raise BuildError(f"第 {index} 个块是三级标题，但它前面没有二级标题（缺少父级标题），编号会变成「1.0.1」。"
                         "请补上二级标题，或者在 structure.json 里改它的角色")
    chapter = section = subsection = appendices = 0
    for unit in units:
        if unit.key == "chapter":
            chapter += 1
            section = subsection = 0
            labels[unit.lead.index] = n.chapter.format(n=chapter)
            for item in unit.items:
                if item.role == "heading_2":
                    section += 1
                    subsection = 0
                    labels[item.index] = n.section.format(chapter=chapter, n=section)
                elif item.role == "heading_3":
                    subsection += 1
                    labels[item.index] = n.subsection.format(chapter=chapter, section=section, n=subsection)
        elif unit.key == "appendix":
            appendices += 1
            labels[unit.lead.index] = n.appendix_label(appendices)
    return labels


def _appendix_parts(item: Item) -> tuple[str, str]:
    match = pat.APPENDIX_RE.match(para_text(item.element).strip())
    if not match:
        raise BuildError(f"第 {item.index} 个块被标成附录标题，但文字不是「附录A …」或「附录1 …」的写法：{para_text(item.element)!r}")
    return match.group(1), match.group(2).strip()


def _has_inline_object(p: etree._Element) -> bool:
    """A formula, an object or a picture inside the text line: a fixed line height would clip it."""
    return any(any(not in_textbox(n) for n in p.iter(tag)) for tag in (M + "oMath", W + "object", W + "drawing", W + "pict"))


class _Builder:
    def __init__(self, doc, profile: Profile, styles: StyleMap, labels: dict[int, str]):
        self.doc, self.profile, self.styles, self.labels = doc, profile, styles, labels
        self.warnings: list[BuildWarning] = []
        self.pages = Pages()  # the cover and the declaration of the draft or the template: they go to a file of their own
        self.reference_count = 0
        self.emitted: Counter = Counter()  # block index -> how often it was put into the body
        self.last_tag = ""  # tag of the last block-level element that was put (two tables must not touch)
        self.equation_numbers: list[str] = []  # numbers of all formula paragraphs: the wide-formula tables share one width
        self.unknown_width: list[int] = []  # equation objects (MathType) whose width cannot be estimated
        self.fill: dict[str, Missing] = {}  # parts the draft lacks and that get a placeholder (complete mode)

    def warn(self, kind: str, item: Item | None, message: str) -> None:
        where = f"第 {item.index} 个块" if item else ""
        self.warnings.append(BuildWarning(kind, message, where))

    def flush(self, item: Item) -> None:
        """Warn about what the cleaning of ``item`` kept or dropped (each message once per block)."""
        for message in dict.fromkeys(m for _, m in self.styles.events):
            self.warn("format", item, message)
        self.styles.events.clear()

    def put(self, element: etree._Element, item: Item | None = None) -> None:
        """Add ``element`` to the body; for an ``item``, its markers go first and the item is counted."""
        if item is not None:
            self.flush(item)
            for marker in item.markers:
                append_to_body(self.doc, marker)
            self.emitted[item.index] += 1
        if element.tag == W + "tbl" and self.last_tag == W + "tbl":
            append_to_body(self.doc, new_paragraph(EQUATION_GAP_ID))  # Word would merge two tables that touch
        append_to_body(self.doc, element)
        self.last_tag = element.tag

    def drop(self, item: Item) -> None:
        """Count ``item`` as emitted without putting its paragraph (its content went into another one); its
        markers (bookmarks, comment ranges) are kept."""
        self.flush(item)
        for marker in item.markers:
            append_to_body(self.doc, marker)
        self.emitted[item.index] += 1

    def cite(self, element: etree._Element) -> None:
        """Citation marks as superscript in a paragraph, or in every paragraph of a table (not in its text boxes)."""
        for p in ([element] if element.tag == W + "p" else element.iter(W + "p")):
            if not in_textbox(p):
                superscript_citations(p)

    def title(self, text: str, key: str = "heading_1") -> None:
        p = new_paragraph(style_id(key))
        p.append(text_run(text))
        self.put(p)

    # -- parts
    def abstract(self, key: str, stretch: list[Item]) -> None:
        """Title, then the stretch in its own order: text and keywords, and whatever stands between them.

        A text or keywords line the draft lacks is written as a red placeholder (complete mode)."""
        self.title(self.profile.parts[key].title)
        kw_role = "keywords" if key == "abstract" else "keywords_en"
        missing = self.fill.get(key)
        text_key = self.profile.style_key(f"{key}_body")
        if missing is not None and missing.text:
            self.put(placeholder_paragraph(text_style_id(text_key), key))
        other: list[Item] = []
        for item in stretch:
            if item.role in (key, kw_role):
                self.blocks(other)
                other = []
                if item.role == key:
                    clean_paragraph(item.element, text_style_id(text_key, math=_has_inline_object(item.element)),
                                    self.styles, keep_numbering=True)
                else:
                    clean_paragraph(item.element, style_id("keywords"), self.styles)
                    blocks_.bold_keywords_label(item.element, self.profile.labels.keywords_label_size)
                self.put(item.element, item)
            else:
                other.append(item)
        self.blocks(other)
        if missing is not None and missing.keywords:
            self.put(keywords_paragraph(self.profile, key))

    def conclusion_placeholder(self, label: str) -> None:
        p = new_paragraph(style_id("heading_1"))
        p.append(text_run(f"{label}{self.profile.numbering.heading_separator}{self.profile.parts['conclusion'].title}"))
        set_east_asia_hint(p)
        self.put(p)
        self.put(placeholder_paragraph(text_style_id("body"), "conclusion"))

    def references_placeholder(self) -> None:
        self.title(self.profile.parts["references"].title)
        self.put(placeholder_paragraph(reference_style_id(0), "references"))

    def acknowledgement_placeholder(self) -> None:
        self.title(self.profile.parts["acknowledgement"].title)
        self.put(placeholder_paragraph(text_style_id("body"), "acknowledgement"))

    def heading(self, item: Item, key: str, level: int, label: str) -> None:
        """Format one heading: its hand-typed number is replaced by ``label``."""
        clean_paragraph(item.element, style_id(key), self.styles)
        number, rest = blocks_.renumber_heading(item.element, level, label, self.profile.numbering.heading_separator)
        if number and not rest:
            self.warn("heading", item, f"标题只有编号「{number}」，没有标题文字，请在初稿里补上")
        if pat.LEFTOVER_NUMBER_RE.match(rest):
            self.warn("heading", item, f"标题「{rest}」开头还有像手打编号的字样，程序没能删掉它，请手动改")
        if number and not _same_number(number, label):
            self.warn("heading", item, f"初稿写的编号是「{number}」，按顺序重新编号成「{label}」")
        set_east_asia_hint(item.element)
        self.put(item.element, item)

    def chapter(self, unit: _Unit) -> None:
        lead = unit.lead
        if lead.role == "conclusion":
            clean_paragraph(lead.element, style_id("heading_1"), self.styles)
            blocks_.retitle(lead.element, f"{self.labels[lead.index]}{self.profile.numbering.heading_separator}"
                            f"{self.profile.parts['conclusion'].title}")
            set_east_asia_hint(lead.element)
            self.put(lead.element, lead)
        else:
            self.heading(lead, "heading_1", 1, self.labels[lead.index])
        self.blocks(unit.items, chapter=True)

    def simple_title(self, item: Item, key: str) -> None:
        clean_paragraph(item.element, style_id("heading_1"), self.styles)
        blocks_.retitle(item.element, self.profile.parts[key].title)
        self.put(item.element, item)

    def references(self, unit: _Unit) -> None:
        self.simple_title(unit.lead, "references")
        counted: list[tuple[int, int]] = []  # (block index, label)  # entries that had no [n] of their own (Word numbers them): the position gives the label
        for item in unit.items:
            if item.role in ("body", "list_item"):  # a note on the list: kept in its place as body text
                self.warn("reference", item, f"这段在「参考文献」下面，但不是文献条目（识别为{ROLE_NAMES[item.role]}），按正文段落排在原位置。"
                          "它是一条文献的话，在 structure.json 里改成 reference_item；是不该交上去的说明文字，就从初稿里删掉")
                self.blocks([item])
                continue
            if item.role != "reference_item":
                raise BuildError(f"第 {item.index} 个块在「参考文献」下面，只能放参考文献条目（reference_item）、正文段落（body）"
                                 f"或者丢弃（discard），现在是 {item.role}。请在 structure.json 里改掉它，再重新运行")
            self.reference_count += 1
            if not pat.REFERENCE_LABEL_RE.match(para_text(item.element)):
                counted.append((item.index, self.reference_count))
            number = blocks_.format_reference(item.element, self.profile, self.styles, self.reference_count)
            if number != self.reference_count:
                self.warn("reference", item, f"参考文献编号是 [{number}]，按顺序应为 [{self.reference_count}]。编号保留初稿的写法，请核对正文引用")
            self.put(item.element, item)
        if counted:
            self.warnings.append(BuildWarning(
                "reference", f"这些参考文献没有手写的 [n]（Word 自动编号），已按它们在列表里的位置补上 [{counted[0][1]}]～[{counted[-1][1]}]，"
                f"共 {len(counted)} 条，请核对正文里的引用对得上", _ranges([i for i, _ in counted])))

    def appendix(self, unit: _Unit) -> None:
        """"附录A" in a Heading 1 paragraph; the title follows in its own paragraph.

        When the draft wrote both in one paragraph, that paragraph becomes the title (the label is cut off
        its front), so whatever is in the title (link, bookmark, comment) stays in it.
        """
        lead = unit.lead
        _, rest = _appendix_parts(lead)
        label_text = self.labels[lead.index]
        if self.profile.numbering.appendix_title_inline:
            self.blocks(self.inline_appendix_title(unit, rest, label_text), appendix=True)
            return
        if rest:
            label = new_paragraph(style_id("heading_1"))
            label.append(text_run(label_text))
            set_east_asia_hint(label)
            self.put(label, lead)
            clean_paragraph(lead.element, style_id("appendix_title"), self.styles)
            self.flush(lead)
            blocks_.split_appendix_title(lead.element)
            self.put(lead.element)
        else:
            clean_paragraph(lead.element, style_id("heading_1"), self.styles)
            blocks_.retitle(lead.element, label_text)
            set_east_asia_hint(lead.element)
            self.put(lead.element, lead)
        self.blocks(unit.items, appendix=True)

    def inline_appendix_title(self, unit: _Unit, rest: str, label_text: str) -> list[Item]:
        """One heading line "附录1标题": the label goes in front of the title, whether the draft has the title in the
        heading paragraph or in the next paragraph (then that paragraph becomes the heading and the bare "附录1"
        paragraph is dropped, its bookmarks and comments kept). Returns the items that follow the heading."""
        lead, items = unit.lead, list(unit.items)
        separator = self.profile.numbering.appendix_title_separator
        title = None
        if rest:
            title = lead
            self.flush(lead)
            blocks_.split_appendix_title(lead.element)
        elif items and items[0].role == "appendix_title":
            title, items = items[0], items[1:]
            moved = [c for c in lead.element if c.tag in BODY_MARKER_TAGS
                     or (c.tag == W + "r" and c.find(W + "commentReference") is not None)]
            ppr = title.element.find(W + "pPr")
            at = 0 if ppr is None else list(title.element).index(ppr) + 1
            for k, node in enumerate(moved):  # the bookmarks and comments of the bare label go to the heading
                title.element.insert(at + k, node)
            self.drop(lead)
        if title is None:  # no title at all: the label alone
            clean_paragraph(lead.element, style_id("heading_1"), self.styles)
            blocks_.retitle(lead.element, label_text)
            title = lead
        else:
            clean_paragraph(title.element, style_id("heading_1"), self.styles)
            insert_text_before_first_text(title.element, label_text + separator)
        set_east_asia_hint(title.element)
        self.put(title.element, title)
        return items

    def acknowledgement(self, unit: _Unit) -> None:
        self.simple_title(unit.lead, "acknowledgement")
        self.blocks(unit.items)

    def symbols(self, unit: _Unit) -> None:
        self.simple_title(unit.lead, "symbols")
        self.blocks(unit.items)

    # -- blocks inside a chapter, an appendix, the acknowledgement, the symbol list or an abstract
    def blocks(self, items: list[Item], *, appendix: bool = False, chapter: bool = False) -> None:
        last = ""
        caption_text = ""
        for item in items:
            role, p = item.role, item.element
            after_table = last == "table"
            if role in ("body", "list_item", "figure_caption", "table_caption"):
                self.check_fields(item)
            if role in ("figure_caption", "table_caption"):
                self.check_caption(item)
            put = p
            if role in ("body", "list_item"):
                key = "appendix_body" if appendix else "body"
                clean_paragraph(p, text_style_id(key, after_table=after_table, math=_has_inline_object(p)),
                                self.styles, keep_numbering=True)
                self.cite(p)
            elif role in ("heading_2", "heading_3"):
                if not chapter:
                    raise BuildError(f"第 {item.index} 个块是二、三级标题，但它不在某一章里。"
                                     "附录、致谢下面不能再分二级、三级标题，请在 structure.json 里把它改成 body 或 appendix_title")
                self.heading(item, role, int(role[-1]), self.labels[item.index])
                last = role
                continue
            elif role == "appendix_title":
                clean_paragraph(p, style_id("appendix_title"), self.styles)
            elif role == "figure":
                clean_paragraph(p, style_id("figure"), self.styles)
                for width in blocks_.wide_pictures(p, self.profile):
                    self.warn("picture", item, f"图片宽 {width:.0f} mm，超过版心 {self.profile.page.text_width.mm():.0f} mm，没有改动，请在 WPS 里缩小")
                if blocks_.floating_pictures(p):
                    self.warn("picture", item, "这张图片是浮动的（锚定在段落上），位置没有改动，请在 WPS 里核对")
            elif role in ("figure_caption", "table_caption"):
                clean_paragraph(p, style_id(role), self.styles)
                caption_text = para_text(p)
                self.cite(p)
            elif role in ("table", "symbol_table"):
                marked = blocks_.marked_header_rows(p)
                merged: list[int] = []
                header_rows = blocks_.restyle_table(p, self.profile, self.styles, merged=merged)
                self.cite(p)
                if merged:
                    self.warn("table", item, f"{_table_name(caption_text if last == 'table_caption' else '')}第一列的 {merged[0]} 个空单元格已和上方分组标签合并，"
                              "表格结构动过，不需要的话可以在 WPS 里拆开")
                if header_rows > max(marked, 1):
                    self.warn("table", item, f"表头按 {header_rows} 行处理（根据合并单元格推断，初稿里标记的是 {marked} 行），请在 WPS 里核对表头线的位置")
                if role == "symbol_table":
                    self.warn("table", item, "主要符号说明表保持初稿里的顺序，规范 3.4 要求按英文字母排序，请在 WPS 里核对")
            elif role == "equation":
                put = self.equation(item)
            else:
                raise BuildError(f"第 {item.index} 个块：{role} 不能出现在这个位置")
            self.put(put, item)
            last = "table" if role == "table" else role

    def check_fields(self, item: Item) -> None:
        """A cross reference whose result was set as superscript: updating the field gives the result back its own format."""
        for instr, runs in fields_of(item.element):
            if instr.split(None, 1)[:1] == ["REF"] and any(
                    (r.find(f"{W}rPr/{W}vertAlign") is not None and r.find(f"{W}rPr/{W}vertAlign").get(W + "val") == "superscript")
                    for r in runs):
                self.warn("field", item, "正文里的交叉引用（REF 域）结果设成了上标，更新域后上标可能会丢，请更新后核对")
                return

    def check_caption(self, item: Item) -> None:
        if field_kinds(item.element) & {"SEQ", "STYLEREF"}:
            self.warn("caption", item, "题注由 Word 题注域（SEQ）生成，更新域后 Word 会按 SEQ 重新算编号，自动改的文字会被覆盖，"
                      "所以这个题注的编号没有改，请在 Word 里更新域，再核对编号和正文里的引用")

    def equation(self, item: Item) -> etree._Element:
        """Format a formula block. Returns the element that goes into the body (the table of a wide formula, or the paragraph)."""
        p = item.element
        if not blocks_.has_formula(p):
            raise BuildError(f"第 {item.index} 个块的角色是公式（equation），但里面没有公式。"
                             "请在 structure.json 里把它改成 body 或别的角色")
        if p.tag == W + "tbl":
            for message in blocks_.restyle_equation_table(p, self.profile, self.styles):
                self.warn("equation", item, message)
            return p
        for kind, _, message in blocks_.prepare_equation(p):  # renumber did this already (and said so): only what it missed is left
            if kind == "moved":
                self.warn("equation", item, message)
        clean_paragraph(p, style_id("equation"), self.styles)
        width = blocks_.omml_width_mm(p, self.profile)
        parts = blocks_.equation_parts(p)
        numbered = parts is not None and bool(parts.number_runs)
        wide_formula = width is not None and width > self.profile.equation.wide_threshold.mm()
        if width is None:
            self.unknown_width.append(item.index)
        if numbered and width is not None or wide_formula:
            # a number beside the formula in one line makes Word and WPS lay the formula out inline (limits at the
            # side, small fractions): every numbered formula goes in the three-column table, as a display formula
            wide = blocks_.wide_equation_table(p, self.profile, self.styles, self.equation_numbers)
            if wide is not None:
                for message in wide[1]:
                    self.warn("equation", item, message)
                return wide[0]
            if wide_formula:
                self.warn("equation", item, "公式可能比半个版心还宽，但它的结构没法换成三列表格，请在 WPS 里处理")
        for message in blocks_.layout_equation(p, self.profile, self.styles):
            self.warn("equation", item, message)
        return p


def _is_landscape(sect: etree._Element) -> bool:
    size = sect.find(W + "pgSz")
    if size is None:
        return False
    if size.get(W + "orient") == "landscape":
        return True
    width, height = size.get(W + "w"), size.get(W + "h")
    return bool(width and height and width.isdigit() and height.isdigit() and int(width) > int(height))


def _cover_warnings(structure) -> list[BuildWarning]:
    """The dropped blocks at the start of the draft, up to the abstract or the table of contents title: the cover and
    the title page. The copy starts with the abstract, and a student who does not know that thinks the cover was lost
    by mistake. The draft's own "摘要" or "目录" title is dropped too (the build writes its own) and is not counted."""
    lead = []
    for block in structure.blocks:
        text = norm(block.text)
        if block.role != "discard" or text in pat.ABSTRACT_TITLES or text.lower() in pat.ABSTRACT_EN_TITLES \
                or text in pat.LIST_TITLES:
            break
        lead.append(block)
    if not any(b.text.strip() for b in lead):
        return []
    return [BuildWarning("cover", "初稿开头的封面、题名页没有排进副本。"
                                  "排版狗不生成封面和题名页，请用学校的封面模板另做，交稿时放在最前面",
                         _ranges([b.index for b in lead]))]


def _landscape_warnings(doc) -> list[BuildWarning]:
    """The build writes portrait pages only: the blocks of every landscape section of the draft are listed."""
    blocks, section, landscape = 0, [], []
    for child in doc.element.body:
        if child.tag in BLOCK_TAGS:
            blocks += 1
            section.append(blocks)
            end = child.find(f"{W}pPr/{W}sectPr") if child.tag == W + "p" else None
            if end is not None:
                if _is_landscape(end):
                    landscape += section
                section = []
    last = doc.element.body.find(W + "sectPr")
    if last is not None and _is_landscape(last):
        landscape += section
    if not landscape:
        return []
    return [BuildWarning("page", "初稿里有横向页，排版后全部改成纵向，宽表格、大图可能超出版心，请在 WPS 里核对", _ranges(landscape))]


def _table_name(caption: str) -> str:
    """"表 5-2" for the table whose caption text is ``caption`` (already numbered); "这张表" when there is none."""
    match = re.match(r"\s*表\s*([A-Z]?\d+\s*[-.－]\s*\d+)", caption)
    return "表 " + "".join(match.group(1).split()) + " " if match else "这张表"


def _same_number(hand: str, label: str) -> bool:
    """Does the hand-typed number say the same as the generated label (第3章 / 第三章 / 3.1 / (一))?"""
    typed, wanted = pat.numbers_in(hand), pat.numbers_in(label)
    return typed == wanted or (len(typed) == 1 and bool(wanted) and typed[-1] == wanted[-1])


def missing_parts(profile: Profile, front: dict[str, list[Item]], units: list[_Unit]) -> list[tuple[str, bool]]:
    """What a complete thesis has and this draft lacks: ``(message, nothing of it will be written)`` in the order of the thesis.

    Checked: the abstract (text and keywords), the English abstract, the chapters, the conclusion, the
    references and the acknowledgement. The appendices and the symbol list are optional.
    """
    out: list[tuple[str, bool]] = []
    for key, kw_role in (("abstract", "keywords"), ("abstract_en", "keywords_en")):
        have = {item.role for item in front.get(key, [])}
        names = {key: "正文", kw_role: "关键词"}
        absent = [role for role in (key, kw_role) if role not in have]
        if absent:
            out.append((f"{profile.parts[key].title}的{'、'.join(names[r] for r in absent)}（角色 {'、'.join(absent)}）", len(absent) == 2))
    chapters = [u for u in units if u.key == "chapter"]
    for label, role, present in (
        ("正文章节", "heading_1", any(u.lead.role == "heading_1" for u in chapters)),
        ("结论", "conclusion", any(u.lead.role == "conclusion" for u in chapters)),
        (profile.parts["references"].title, "references_heading", any(u.key == "references" for u in units)),
        (profile.parts["acknowledgement"].title, "acknowledgement", any(u.key == "acknowledgement" for u in units)),
    ):
        if not present:
            out.append((f"{label}（角色 {role}）", True))
    return out


def _declaration(builder: "_Builder") -> None:
    """The declaration: the user's own wording from the profile, otherwise blank pages for the school's."""
    pages = builder.pages
    add_declaration_page(builder.doc, builder.profile, pages.own_declaration, pages.declaration_pages)


def _plan_parts(profile: Profile, builder: _Builder, front: dict[str, list[Item]], units: list[_Unit],
                lists: list[str]) -> list[_Part]:
    parts: list[_Part] = []
    by_key: dict[str, list[_Unit]] = {}
    for unit in units:
        by_key.setdefault(unit.key, []).append(unit)

    # the cover is never written by the program: a blank page of its own section (no header, no page number)
    parts.append(_Part("cover", "", lambda: add_blank_pages(builder.doc), False))
    for key in profile.front_order:
        header = profile.part_header(key)
        if key == "declaration":  # right after the cover: neither header nor page number
            parts.append(_Part("cover", header, lambda: _declaration(builder), False))
        elif key in ("abstract", "abstract_en"):
            if not front.get(key) and key not in builder.fill:
                continue  # nothing of it in the draft and no placeholder (--partial): the missing part was reported before
            parts.append(_Part("front", header, lambda k=key: builder.abstract(k, front.get(k, []))))
        elif key == "toc":
            parts.append(_Part("front", header, lambda: add_toc(builder.doc, profile)))
        elif key in ("figures", "tables") and key in lists:
            parts.append(_Part("front", header, lambda k=key: add_list(builder.doc, profile, k)))
        elif key == "symbols" and "symbols" in lists:
            if "symbols" not in by_key:
                raise BuildError("要生成主要符号说明表，初稿里需要「主要符号说明」标题和紧跟着的一张表格")
            parts.append(_Part("front", header, lambda u=by_key["symbols"][0]: builder.symbols(u)))

    for unit in by_key.get("chapter", []):
        if unit.lead.role == "conclusion":
            header = profile.part_header("conclusion")
        else:
            header = pat.strip_heading_number(para_text(unit.lead.element), 1)[1].strip()
        parts.append(_Part("body", header, lambda u=unit: builder.chapter(u),
                           unit.lead.role in ("heading_1", "conclusion")))
    if "conclusion" in builder.fill:  # the last chapter
        label = profile.numbering.chapter.format(n=len(by_key.get("chapter", [])) + 1)
        parts.append(_Part("body", profile.part_header("conclusion"), lambda: builder.conclusion_placeholder(label)))

    for key in profile.back_order:
        if key == "references":
            for unit in by_key.get("references", []):
                parts.append(_Part("body", profile.part_header("references"), lambda u=unit: builder.references(u)))
            if "references" in builder.fill:
                parts.append(_Part("body", profile.part_header("references"), builder.references_placeholder))
        elif key == "appendix":
            for unit in by_key.get("appendix", []):
                parts.append(_Part("body", _appendix_header(unit, builder), lambda u=unit: builder.appendix(u)))
        elif key == "acknowledgement":
            for unit in by_key.get("acknowledgement", []):
                parts.append(_Part("body", profile.part_header("acknowledgement"),
                                   lambda u=unit: builder.acknowledgement(u)))
            if "acknowledgement" in builder.fill:
                parts.append(_Part("body", profile.part_header("acknowledgement"), builder.acknowledgement_placeholder))
        elif key == "declaration":
            parts.append(_Part("body", profile.part_header("declaration"), lambda: _declaration(builder), False))
    return parts


def _appendix_header(unit: _Unit, builder: _Builder) -> str:
    """The right-hand header of an appendix: its title, whether it is in the heading paragraph or in the next one."""
    _, rest = _appendix_parts(unit.lead)
    if not rest:
        rest = next((para_text(i.element).strip() for i in unit.items if i.role == "appendix_title"), "")
    return rest or builder.labels[unit.lead.index]


def _anchors_lost(element: etree._Element) -> list[str]:
    lost = []
    if any(next(element.iter(W + t), None) is not None for t in ("commentReference", "commentRangeStart", "commentRangeEnd")):
        lost.append("批注")
    if any(next(element.iter(W + t), None) is not None for t in ("footnoteReference", "endnoteReference")):
        lost.append("脚注或尾注")
    return lost


def _clean_notes(doc, styles: StyleMap) -> None:
    """Footnotes and endnotes: one style, no direct formatting, citation marks as superscript."""
    for rel in doc.part.rels.values():
        if rel.is_external or rel.reltype not in (RT.FOOTNOTES, RT.ENDNOTES):
            continue
        part = rel.target_part
        root = part.element if hasattr(part, "element") else etree.fromstring(part.blob)
        clean_note_part(root, styles)
        for p in root.iter(W + "p"):
            superscript_citations(p)
        if not hasattr(part, "element"):
            part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _restore_note_settings(doc, old_settings: etree._Element) -> None:
    """``apply_settings`` writes a new settings.xml; footnote and endnote properties name the separator notes."""
    root = doc.settings.element
    after = _AFTER_FOOTNOTE_PR - {"endnotePr"}
    for tag in ("footnotePr", "endnotePr"):
        found = old_settings.find(W + tag)
        if found is None:
            continue
        mark = copy.deepcopy(found)
        for child in root:
            if etree.QName(child).localname in after:
                child.addprevious(mark)
                break
        else:
            root.append(mark)


def _drop_section_references(doc) -> None:
    """The body is taken apart, so the old section properties go with it; the one at the end of the body is
    cleared here (the others sat in the paragraphs that were cleaned). No header or footer reference survives."""
    for sect in doc.element.body.iter(W + "sectPr"):
        for ref in list(sect.findall(W + "headerReference")) + list(sect.findall(W + "footerReference")):
            sect.remove(ref)


def _save_checked(doc, output: Path, profile: Profile, plans: list[SectionPlan], lists: list[str], job=None):
    """Write to a temporary file next to ``output``, check it, and only then replace ``output`` (atomically). With ``job``
    (build.base_file) the cover, and the declaration where it can, stay in the file they are in: the thesis goes into that file.
    Returns ``(problems, written, what was put in)``."""
    output.parent.mkdir(parents=True, exist_ok=True)
    temporary = output.with_name(f".{output.name}.{os.getpid()}.tmp")
    joined = output.with_name(f".{output.name}.{os.getpid()}.base.tmp")
    try:
        save_document(doc, temporary)
        problems = selfcheck(temporary, profile, plans, lists) + verify_package(temporary)
        if problems:
            return problems, False, None
        base = None
        if job is None:
            os.replace(temporary, output)
        else:
            try:
                base = put_thesis_into_base(temporary, job, joined)
            except NotInBase as exc:
                return [f"封面放不进论文：{exc}"], False, None
            problems = verify_package(joined) + check_result(joined, job.toc_entry)
            if problems:
                return problems, False, None
            os.replace(joined, output)
        return [], True, base
    finally:
        temporary.unlink(missing_ok=True)
        joined.unlink(missing_ok=True)


def build_from_docx(structure_path: Path, profile: Profile, output: Path, lists: list[str] | None = None,
                    partial: bool = False, template: Path | None = None) -> DocxBuildResult:
    """``template``: the school's template; its cover and declaration page go to a file of their own when the draft
    has none of its own (build.front_matter)."""
    refuse_overwrite(output, structure_path)
    structure = load_structure(structure_path)
    source = resolve_source(structure, structure_path)
    refuse_overwrite(output, source)
    lists = list(structure.options.lists if lists is None else lists)
    bad = [x for x in lists if x not in ("figures", "tables", "symbols")]
    if bad:
        raise BuildError(f"lists 只能取 figures、tables、symbols，收到 {bad}")

    doc = open_docx(io.BytesIO(source.read_bytes()))  # the original file is only read; this is the copy
    notices = preflight(doc)  # tracked changes and structures that cannot be placed stop the run first
    blocks = [c for c in doc.element.body if c.tag in BLOCK_TAGS]
    _check_structure(structure, blocks)
    warnings = guess_warnings(structure, "第 {} 个块")
    warnings += [BuildWarning("comment", n) for n in notices]
    warnings += [BuildWarning("textbox", "文本框或形状里的文字没有套用格式，请在 WPS 里手动检查", f"第 {i} 个块")
                 for i in find_textboxes(doc)]

    warnings += _landscape_warnings(doc)
    warnings += _cover_warnings(structure)
    front_blocks = journal_front_blocks(blocks, [b.role for b in structure.blocks])
    if front_blocks:
        warnings.append(BuildWarning("journal", journal_front_message(front_blocks)))
    kept, dropped, trailing = _collect_items(structure, blocks, doc)
    _check_fields(blocks, {item.index for item in dropped})
    for item in dropped:
        lost = _anchors_lost(item.element)
        if lost:
            warnings.append(BuildWarning("discard", f"被丢弃的内容里有{'、'.join(lost)}，它们失去了在正文里的位置", f"第 {item.index} 个块"))
    titles = [i for i in kept if i.role in _HEADING_ROLES and has_citation(para_text(i.element))]
    if titles:
        listing = "\n".join(f"  第 {i.index} 个块：{para_text(i.element).strip()}" for i in titles)
        raise BuildError(f"各级标题里不能有引用标注，程序不自动改，请在初稿里改掉再重新运行：\n{listing}")

    front, rest = _split_front(kept)
    units = _group(rest)
    present = {"figures": any(i.role == "figure_caption" for i in kept),
               "tables": any(i.role == "table_caption" for i in kept)}
    empty = [x for x in lists if present.get(x) is False]
    lists = [x for x in lists if x not in empty]
    for key in empty:
        what = "图" if key == "figures" else "表"
        warnings.append(BuildWarning("lists", f"设置了{what}清单，但初稿里没有{what}题，已不生成{what}清单页"))
    omitted: set[int] = set()
    if "symbols" not in lists:
        for unit in (u for u in units if u.key == "symbols"):
            omitted |= {unit.lead.index} | {i.index for i in unit.items}
            warnings.append(BuildWarning("lists", f"初稿里有主要符号说明（第 {unit.lead.index} 个块起），但没有选择 symbols，已省略"))
    if not kept:
        raise BuildError("初稿里没有任何正文内容（没有识别出一个要保留的块），没有东西可排版。"
                         "请检查初稿是不是空的，或者 structure.json 里的块是不是都被设成了 discard")
    labels = _heading_labels(profile, units)
    missing = missing_parts(profile, front, units)
    fill: list[Missing] = []
    if not partial:
        if not any(u.lead.role == "heading_1" for u in units if u.key == "chapter"):
            raise BuildError("初稿里没有任何正文内容（没有识别出一个正文章节，角色 heading_1），没有东西可排版。"
                             "请检查初稿是不是空的，或者 structure.json 里的块是不是都被设成了 discard 或认错了角色。"
                             "只想排版结论、参考文献、致谢这样的部分，请加 --partial")
        chapters = [u for u in units if u.key == "chapter"]
        have = {"conclusion"} if any(u.lead.role == "conclusion" for u in chapters) else set()
        have |= {u.key for u in units if u.key in ("references", "acknowledgement")}
        fill = find_missing(profile, {i.role for group in front.values() for i in group}, have)
        warnings += [BuildWarning("placeholder", "初稿里" + m.warning) for m in fill]
    else:
        warnings += [BuildWarning("part", "初稿里缺少" + message + ("，已跳过" if skipped else "")) for message, skipped in missing]

    report = renumber(doc, units, profile)  # captions, formula numbers and the references to them, in the copy
    warnings += report.warnings

    # take the body apart: the blocks are put back, formatted, in the order of the profile
    body = doc.element.body
    for child in list(body):
        if child.tag != W + "sectPr":
            body.remove(child)
    old_settings = copy.deepcopy(doc.settings.element)
    styles = replace_styles(doc, profile)
    fix_numbering(doc, styles)
    _clean_notes(doc, styles)
    warnings += [BuildWarning("format", message, "脚注或尾注") for message in dict.fromkeys(m for _, m in styles.events)]
    styles.events.clear()
    _drop_section_references(doc)
    drop_old_parts(doc)

    builder = _Builder(doc, profile, styles, labels)
    builder.pages = prepare(template=template, draft=source, own_declaration=not declaration_placeholders(profile))
    if builder.pages.cover is not None:  # the dropped start of the draft is not "no cover" any more
        dropped = [w for w in warnings if w.kind == "cover"]
        warnings = [w for w in warnings if w.kind != "cover"]
        if dropped and builder.pages.cover[0] == "模板":
            warnings.append(BuildWarning("cover", "初稿开头这几块不像填好的封面，没有排进副本，封面用的是模板的",
                                         dropped[0].location))
    warnings += [BuildWarning(kind, message) for kind, message in builder.pages.notes]
    builder.warnings = warnings
    builder.equation_numbers = blocks_.equation_numbers((i.element for i in kept if i.role == "equation"),
                                                        profile.numbering.equation)
    builder.fill = {m.key: m for m in fill}
    parts = _plan_parts(profile, builder, front, units, lists)

    plans: list[SectionPlan] = []
    previous_group = None
    for n, part in enumerate(parts):
        if part.titled and profile.title_spacer:
            builder.put(new_paragraph(style_id("title_spacer")))
        part.emit()
        if n == len(parts) - 1:
            for marker in trailing:
                append_to_body(doc, marker)
        plan = plan_section(profile, part.group, part.header, previous_group)
        previous_group = part.group
        section = close_section(doc, plan, profile, last=n == len(parts) - 1, warnings=builder.warnings)
        plans.append(plan)

    wrong = sorted(i.index for i in kept if i.index not in omitted and builder.emitted[i.index] != 1)
    if wrong:
        raise BuildError(f"内部错误：第 {wrong} 个块没有恰好输出一次（输出次数 {[builder.emitted[i] for i in wrong]}），"
                         "为了不丢内容，没有生成文件。请把初稿和 structure.json 一起报告")
    if builder.unknown_width:
        where = "、".join(str(i) for i in builder.unknown_width)
        builder.warnings.append(BuildWarning("equation", f"第 {where} 个块的公式是公式对象（比如 MathType），没法估计宽度，"
                                             "请在 WPS 里核对有没有超出版心、编号有没有被挤到下一行"))

    apply_settings(doc, profile)
    _restore_note_settings(doc, old_settings)
    reminders: list[str] = []
    job, blocked = plan_base(builder.pages, doc, profile.declaration_toc_entry)
    front = finish_front(builder.pages, doc, output, builder.warnings, reminders,
                         declaration_in_front=profile.declaration_in_front, job=job, blocked=blocked)
    drop_unreferenced_relationships(doc.part, doc.element)
    settings_part = next(rel.target_part for rel in doc.part.rels.values() if rel.reltype == RT.SETTINGS)
    drop_unreferenced_relationships(settings_part, settings_part.element)
    problems, written, base = _save_checked(doc, output, profile, plans, lists, job)
    if written and base is not None:
        notes_warnings, notes_reminders = placed_notes(builder.pages, job, base, base.info)
        builder.warnings += notes_warnings
        reminders += notes_reminders
    if not written and front is not None:
        front.unlink(missing_ok=True)  # the thesis was not written: no cover file without it
        front = None
    return DocxBuildResult(output, builder.warnings, plans, problems, lists, written=written, renumber=report,
                           placeholders=[m.name for m in fill], front_file=front, reminders=reminders)
