"""Build a thesis .docx from a Markdown source and its structure.json."""
from __future__ import annotations

import dataclasses
import os
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Optional

from docx.oxml.ns import qn
from lxml import etree

from paiban_gou.analyze.markdown_analyzer import MdBlock, apply_structure, parse_markdown
from paiban_gou.build.base_file import NotInBase, check_result, plan_base, put_thesis_into_base
from paiban_gou.build.docx_package import verify_package
from paiban_gou.build.front_matter import Pages, finish_front, placed_notes, prepare
from paiban_gou.build.inline import InlineContext, plain_text, render_inline
from paiban_gou.build.numbering import Numbered, is_symbol_heading, number_blocks, split_appendix
from paiban_gou.build.selfcheck import selfcheck
from paiban_gou.errors import BuildError, refuse_overwrite
from paiban_gou.layout.declaration import add_blank_pages, add_declaration_page
from paiban_gou.layout.equations import add_equation
from paiban_gou.layout.figures import add_caption, add_figure
from paiban_gou.layout.footnotes import FootnoteCollector, attach_footnotes
from paiban_gou.layout.package import new_document, save_document
from paiban_gou.layout.references import add_reference
from paiban_gou.layout.sections import SectionPlan, close_section, plan_section
from paiban_gou.layout.settings import apply_settings
from paiban_gou.layout.styles import build_styles, reference_style_id, style_id, text_style_id
from paiban_gou.layout.tables import TableCell, add_three_line_table
from paiban_gou.layout.toc import add_list, add_toc
from paiban_gou.layout.xmlutil import append_to_body, el, new_paragraph, set_east_asia_hint, text_run
from paiban_gou.placeholders import Missing, find_missing, keywords_label_run, keywords_paragraph, placeholder_paragraph
from paiban_gou.profile import Profile
from paiban_gou.placeholders import declaration_placeholders
from paiban_gou.report import ROLE_NAMES, BuildWarning, guess_warnings
from paiban_gou.structure import load_structure, resolve_source

_ABSTRACT_ROLES = ("abstract", "abstract_en", "keywords", "keywords_en")
_CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"


@dataclass
class BuildResult:
    path: Path
    warnings: list[BuildWarning]
    plans: list[SectionPlan]
    problems: list[str]  # failures of the minimal self-check
    lists: list[str] = field(default_factory=list)  # the figure/table/symbol lists that were built
    placeholders: list[str] = field(default_factory=list)  # parts the thesis lacks, written as red placeholders
    front_file: Optional[Path] = None  # the cover and the declaration of the draft or the template, as a file of their own
    reminders: list[str] = field(default_factory=list)  # what the user does next (the blank pages), not problems


@dataclass
class _Unit:
    key: str  # chapter | references | appendix | acknowledgement | symbols
    lead: MdBlock
    blocks: list[MdBlock] = field(default_factory=list)


def _group(blocks: list[MdBlock]) -> list[_Unit]:
    units: list[_Unit] = []
    i = 0
    while i < len(blocks):
        b = blocks[i]
        if is_symbol_heading(blocks, i):
            units.append(_Unit("symbols", b, [blocks[i + 1]]))
            i += 2
            continue
        key = {
            "heading_1": "chapter", "conclusion": "chapter", "references_heading": "references",
            "appendix_heading": "appendix", "acknowledgement": "acknowledgement",
        }.get(b.role)
        if key:
            units.append(_Unit(key, b))
        elif units:
            units[-1].blocks.append(b)
        else:
            raise BuildError(f"第 {b.index} 行的内容前面没有标题")
        i += 1
    return units


#: LaTeX commands that only decorate a symbol; they are not part of its sort key
_DECORATIONS = re.compile(
    r"\\(?:hat|widehat|bar|overline|underline|vec|tilde|widetilde|dot|ddot|breve|check|acute|grave"
    r"|mathbf|mathrm|mathit|mathsf|mathtt|mathcal|mathbb|mathfrak|boldsymbol|bm|text|operatorname)(?![A-Za-z])"
)


def _symbol_key(text: str) -> tuple[str, str]:
    """Sort key of a symbol such as ``$\\alpha$`` or ``$\\hat{I}$``: its letters and digits, ignoring case.

    ``\\hat{I}`` sorts as ``i`` and ``\\mathbf{x}`` as ``x``; ``\\alpha`` sorts as ``alpha``.
    """
    return re.sub(r"[^A-Za-z0-9]", "", _DECORATIONS.sub("", text)).lower(), text


class _Builder:
    def __init__(self, profile: Profile, numbered: Numbered, parsed_footnotes: dict[str, str],
                 source_name: str):
        self.profile = profile
        self.numbered = numbered
        self.doc = new_document()
        build_styles(self.doc, profile)
        self.warnings: list[BuildWarning] = []
        self.pages = Pages()  # the cover and the declaration of the draft or the template: they go to a file of their own
        self.collector = FootnoteCollector()
        self.ctx = InlineContext(numbered.refs, parsed_footnotes, self.collector, self.warnings, source_name)
        self.last = ""  # kind of the previous block ("table", ...)
        self.ref_count = 0
        self.table_caption: Optional[MdBlock] = None
        self.equation_numbers: list[str | None] = []  # numbers of all equations: the wide-formula tables share one width

    # ----- small helpers -----------------------------------------------------
    def _scratch(self, tokens, line: int, *, citations: bool) -> list[etree._Element]:
        p = el("p")
        render_inline(p, tokens, self.ctx, line, citations=citations)
        return list(p)

    def _paragraph(self, style: str, nodes: list[etree._Element], *, hint: bool = False) -> None:
        """``hint``: a numbered title, whose runs all get ``w:hint="eastAsia"`` like the template's."""
        p = new_paragraph(style)
        for node in nodes:
            p.append(node)
        if hint:
            set_east_asia_hint(p)
        append_to_body(self.doc, p)

    def _text_paragraph(self, key: str, nodes: list[etree._Element], *, after_table: bool = False) -> None:
        """Body-like paragraph; one that holds an inline formula gets the "at least" line height."""
        math = any(n.tag == qn("m:oMath") for n in nodes)
        self._paragraph(text_style_id(key, after_table=after_table, math=math), nodes)

    def _title(self, text: str, key: str = "heading_1", *, hint: bool = False) -> None:
        self._paragraph(style_id(key), [text_run(text)], hint=hint)

    def _caption(self, key: str, label: str, tokens, line: int) -> None:
        """Label, separator and the caption's inline content (italics, formulas, citation marks)."""
        p = el("p")
        p.append(text_run(f"{label}{self.profile.numbering.caption_separator}"))
        render_inline(p, tokens, self.ctx, line, citations=True)
        add_caption(self.doc, key, list(p))

    # ----- parts -------------------------------------------------------------
    def abstract(self, key: str, blocks: list[MdBlock], keywords: Optional[MdBlock]) -> None:
        """Title, the paragraphs and the keywords line; what the thesis lacks is written as a red placeholder."""
        self._title(self.profile.parts[key].title)
        text_key = self.profile.style_key(f"{key}_body")
        for b in blocks:
            self._text_paragraph(text_key, self._scratch(b.tokens, b.index, citations=False))
        if not blocks:
            append_to_body(self.doc, placeholder_paragraph(text_style_id(text_key), key))
        if keywords is None:
            append_to_body(self.doc, keywords_paragraph(self.profile, key))
            return
        en = key == "abstract_en"
        labels = self.profile.labels
        sep = labels.keywords_en_sep if en else labels.keywords_sep
        label = labels.keywords_en if en else labels.keywords
        words = sep.join(t.content for t in keywords.tokens)
        self._paragraph(style_id("keywords"), [keywords_label_run(self.profile, label), text_run(words)])

    def heading(self, b: MdBlock) -> None:
        label = self.numbered.labels[b.index]
        sep = self.profile.numbering.heading_separator
        key = {"heading_1": "heading_1", "conclusion": "heading_1", "heading_2": "heading_2", "heading_3": "heading_3"}[b.role]
        if b.role == "conclusion":
            nodes = [text_run(f"{label}{sep}{self.profile.parts['conclusion'].title}")]
        else:
            nodes = [text_run(f"{label}{sep}")] + self._scratch(b.tokens, b.index, citations=False)
        self._paragraph(style_id(key), nodes, hint=True)

    def chapter(self, unit: _Unit) -> None:
        self.heading(unit.lead)
        self.blocks(unit.blocks, appendix=False)

    def references(self, unit: _Unit) -> None:
        self._title(self.profile.parts["references"].title)
        for b in unit.blocks:
            if b.role in ("body", "list_item"):  # a note on the list: kept in its place as body text
                self.warnings.append(BuildWarning(
                    "reference", f"这段在「参考文献」下面，但不是文献条目（识别为{ROLE_NAMES[b.role]}），按正文段落排在原位置。"
                    "它是一条文献的话，写成「1. 作者. 题名…」这样的编号条目；是不该交上去的说明文字，就从 Markdown 里删掉",
                    self.ctx.where(b.index)))
                self.text_block(b, False, False)
                continue
            if b.role != "reference_item":
                raise BuildError(f"第 {b.index} 行：参考文献下面只能放条目或正文段落，现在是 {b.role}")
            self.ref_count += 1
            add_reference(self.doc, self.profile, self.ref_count, self._scratch(b.tokens, b.index, citations=False))

    def conclusion_placeholder(self, label: str) -> None:
        sep = self.profile.numbering.heading_separator
        self._paragraph(style_id("heading_1"), [text_run(f"{label}{sep}{self.profile.parts['conclusion'].title}")], hint=True)
        append_to_body(self.doc, placeholder_paragraph(text_style_id("body"), "conclusion"))

    def references_placeholder(self) -> None:
        self._title(self.profile.parts["references"].title)
        append_to_body(self.doc, placeholder_paragraph(reference_style_id(0), "references"))

    def acknowledgement_placeholder(self) -> None:
        self._title(self.profile.parts["acknowledgement"].title)
        append_to_body(self.doc, placeholder_paragraph(text_style_id("body"), "acknowledgement"))

    def appendix(self, unit: _Unit) -> None:
        _, title = split_appendix(plain_text(unit.lead.tokens))
        label = self.numbered.labels[unit.lead.index]
        numbering = self.profile.numbering
        if numbering.appendix_title_inline:
            self._title(f"{label}{numbering.appendix_title_separator if title else ''}{title}", hint=True)
        else:
            self._title(label, hint=True)
            if title:
                self._title(title, "appendix_title")
        self.blocks(unit.blocks, appendix=True)

    def acknowledgement(self, unit: _Unit) -> None:
        self._title(self.profile.parts["acknowledgement"].title)
        self.blocks(unit.blocks, appendix=False)

    def symbols(self, unit: _Unit) -> None:
        self._title(self.profile.parts["symbols"].title)
        table = unit.blocks[0]
        # rule 3.4: ordered by the English letters of the symbol; each row moves as a whole
        ordered = table.rows[:1] + sorted(table.rows[1:], key=lambda row: _symbol_key(row[0].text))
        self.table(dataclasses.replace(table, rows=ordered), symbols=True)

    # ----- blocks ------------------------------------------------------------
    def blocks(self, blocks: list[MdBlock], *, appendix: bool) -> None:
        self.last = ""  # a new section never inherits "the previous block was a table"
        for b in blocks:
            after_table = self.last == "table"
            kind = b.role
            if b.role in ("body", "list_item"):
                self.text_block(b, appendix, after_table)
            elif b.role in ("heading_2", "heading_3"):
                self.heading(b)
            elif b.role == "figure":
                add_figure(self.doc, self.profile, b.src, b.caption)
                self._caption("figure_caption", self.numbered.labels[b.index], b.tokens, b.index)
            elif b.role == "table_caption":
                self.table_caption = b
                continue  # emitted together with its table
            elif b.role == "table":
                self.table(b, symbols=False)
                kind = "table"
            elif b.role == "equation":
                add_equation(self.doc, self.profile, b.latex, self.numbered.labels.get(b.index),
                             location=self.ctx.where(b.index), warnings=self.warnings, numbers=self.equation_numbers)
            else:
                raise BuildError(f"第 {b.index} 行：{b.role} 不能出现在这个位置")
            self.last = kind

    def text_block(self, b: MdBlock, appendix: bool, after_table: bool) -> None:
        key = "appendix_body" if appendix else "body"
        nodes: list[etree._Element] = []
        if b.role == "list_item":
            nodes.append(text_run(self.list_marker(b.level, b.number)))
        nodes += self._scratch(b.tokens, b.index, citations=True)
        self._text_paragraph(key, nodes, after_table=after_table)

    @staticmethod
    def list_marker(depth: int, number: int) -> str:
        if depth == 0:
            return f"({number})"
        if depth == 1:
            return f"{number})"
        return _CIRCLED[number - 1] if 1 <= number <= len(_CIRCLED) else f"({number})"

    def table(self, b: MdBlock, *, symbols: bool) -> None:
        if not symbols:
            caption = self.table_caption
            self.table_caption = None
            if caption is None:
                raise BuildError(f"第 {b.index} 行：表格缺少表题（table_caption）")
            self._caption("table_caption", self.numbered.labels[caption.index], caption.tokens, caption.index)
        rows = []
        for row in b.rows:
            cells = []
            for cell in row:
                nodes = [] if cell.vmerge == "continue" else self._scratch(cell.tokens, b.index, citations=True)
                cells.append(TableCell(nodes, cell.colspan, cell.vmerge))
            rows.append(cells)
        widths = [w.twips() for w in self.profile.table.symbol_widths] if symbols else None
        add_three_line_table(self.doc, self.profile, rows, b.header_rows, widths)


@dataclass
class _Part:
    group: str  # "cover" (no page number) | "front" (roman page numbers) | "body" (arabic page numbers)
    header: str
    emit: Callable[[], None]
    titled: bool = True  # starts with a level-1 title (the blank line of styles.title_spacer goes above it)


def _declaration(builder: "_Builder") -> None:
    """The declaration: the user's own wording from the profile, otherwise blank pages for the school's."""
    pages = builder.pages
    add_declaration_page(builder.doc, builder.profile, pages.own_declaration, pages.declaration_pages)


def _plan_parts(profile: Profile, builder: _Builder, front: dict[str, list[MdBlock]],
                units: list[_Unit], lists: list[str], fill: dict[str, Missing]) -> list[_Part]:
    parts: list[_Part] = []
    by_key: dict[str, list[_Unit]] = {}
    for u in units:
        by_key.setdefault(u.key, []).append(u)

    # the cover is never written by the program: a blank page of its own section (no header, no page number)
    parts.append(_Part("cover", "", lambda: add_blank_pages(builder.doc), False))
    for key in profile.front_order:
        header = profile.part_header(key)
        if key == "declaration":  # right after the cover: neither header nor page number
            parts.append(_Part("cover", header, lambda: _declaration(builder), False))
        elif key in ("abstract", "abstract_en"):
            kw_role = "keywords" if key == "abstract" else "keywords_en"
            parts.append(_Part("front", header, lambda k=key, r=kw_role: builder.abstract(
                k, front.get(k, []), front[r][0] if front.get(r) else None)))
        elif key == "toc":
            parts.append(_Part("front", header, lambda: add_toc(builder.doc, profile)))
        elif key in ("figures", "tables") and key in lists:
            parts.append(_Part("front", header, lambda k=key: add_list(builder.doc, profile, k)))
        elif key == "symbols" and "symbols" in lists:
            if "symbols" not in by_key:
                raise BuildError("要生成主要符号说明表，Markdown 里需要「# 主要符号说明」和一张表格")
            parts.append(_Part("front", header, lambda u=by_key["symbols"][0]: builder.symbols(u)))

    for u in by_key.get("chapter", []):
        header = profile.part_header("conclusion") if u.lead.role == "conclusion" else plain_text(u.lead.tokens)
        parts.append(_Part("body", header, lambda u=u: builder.chapter(u), u.lead.role in ("heading_1", "conclusion")))
    if "conclusion" in fill:  # the last chapter
        label = profile.numbering.chapter.format(n=len(by_key.get("chapter", [])) + 1)
        parts.append(_Part("body", profile.part_header("conclusion"), lambda: builder.conclusion_placeholder(label)))

    for key in profile.back_order:
        if key == "references":
            for u in by_key.get("references", []):
                parts.append(_Part("body", profile.part_header("references"), lambda u=u: builder.references(u)))
            if "references" in fill:
                parts.append(_Part("body", profile.part_header("references"), builder.references_placeholder))
        elif key == "appendix":
            for u in by_key.get("appendix", []):
                _, title = split_appendix(plain_text(u.lead.tokens))
                header = title or builder.numbered.labels[u.lead.index]
                parts.append(_Part("body", header, lambda u=u: builder.appendix(u)))
        elif key == "acknowledgement":
            for u in by_key.get("acknowledgement", []):
                parts.append(_Part("body", profile.part_header("acknowledgement"), lambda u=u: builder.acknowledgement(u)))
            if "acknowledgement" in fill:
                parts.append(_Part("body", profile.part_header("acknowledgement"), builder.acknowledgement_placeholder))
        elif key == "declaration":
            parts.append(_Part("body", profile.part_header("declaration"), lambda: _declaration(builder), False))
    return parts


def build_from_markdown(structure_path: Path, profile: Profile, output: Path,
                        lists: list[str] | None = None, template: Path | None = None) -> BuildResult:
    """``template``: the school's template, whose cover and declaration page go to a file of their own (build.front_matter)."""
    refuse_overwrite(output, structure_path)
    structure = load_structure(structure_path)
    source = resolve_source(structure, structure_path)
    refuse_overwrite(output, source)
    parsed = parse_markdown(source)
    blocks = apply_structure(parsed, structure)
    lists = list(structure.options.lists if lists is None else lists)
    bad = [x for x in lists if x not in ("figures", "tables", "symbols")]
    if bad:
        raise BuildError(f"lists 只能取 figures、tables、symbols，收到 {bad}")

    front: dict[str, list[MdBlock]] = {}
    for b in blocks:
        if b.role in _ABSTRACT_ROLES:
            front.setdefault(b.role, []).append(b)
    body_blocks = [b for b in blocks if b.role not in _ABSTRACT_ROLES]
    # a list with nothing to list is skipped with a warning, not built as an empty page
    present = {"figures": any(b.role == "figure" for b in body_blocks),
               "tables": any(b.role == "table" for b in body_blocks)}
    empty = [x for x in lists if present.get(x) is False]
    lists = [x for x in lists if x not in empty]
    units = _group(body_blocks)
    numbered = number_blocks(body_blocks, profile)

    if not any(u.lead.role == "heading_1" for u in units if u.key == "chapter"):
        raise BuildError("文章里没有任何正文内容（没有一个「# 章标题」的正文章节），没有东西可排版")
    have = {"conclusion"} if any(u.lead.role == "conclusion" for u in units) else set()
    have |= {u.key for u in units if u.key in ("references", "acknowledgement")}
    missing = find_missing(profile, set(front), have)

    builder = _Builder(profile, numbered, parsed.footnotes, source.name)
    builder.pages = prepare(template=template, draft=None, own_declaration=not declaration_placeholders(profile))
    builder.warnings += [BuildWarning(kind, message) for kind, message in builder.pages.notes]
    builder.equation_numbers = [numbered.labels.get(b.index) for b in body_blocks if b.role == "equation"]
    builder.warnings += guess_warnings(structure, f"{source.name}:{{}}")
    builder.warnings += [BuildWarning("placeholder", m.warning) for m in missing]
    if "symbols" not in lists and any(u.key == "symbols" for u in units):
        builder.warnings.append(BuildWarning("lists", "文中有主要符号说明表，但没有选择 symbols，已省略"))
    for key in empty:
        what = "图" if key == "figures" else "表格"
        builder.warnings.append(BuildWarning("lists", f"设置了{what[0]}清单，但全文没有{what}，已不生成{what[0]}清单页"))
    parts = _plan_parts(profile, builder, front, units, lists, {m.key: m for m in missing})

    plans: list[SectionPlan] = []
    previous_group = None
    for n, part in enumerate(parts):
        if part.titled and profile.title_spacer:
            builder._paragraph(style_id("title_spacer"), [])
        part.emit()
        plan = plan_section(profile, part.group, part.header, previous_group)
        previous_group = part.group
        section = close_section(builder.doc, plan, profile, last=n == len(parts) - 1, warnings=builder.warnings)
        plans.append(plan)

    for label in dict.fromkeys([*parsed.unreferenced_footnotes, *parsed.footnotes]):
        if label not in builder.ctx.used_footnotes:
            builder.warnings.append(BuildWarning("footnote", f"脚注 [^{label}] 有定义但正文没有引用，已忽略", source.name))
    apply_settings(builder.doc, profile)
    attach_footnotes(builder.doc, builder.collector)
    reminders: list[str] = []
    job, blocked = plan_base(builder.pages, builder.doc, profile.declaration_toc_entry)
    front = finish_front(builder.pages, builder.doc, output, builder.warnings, reminders,
                         declaration_in_front=profile.declaration_in_front, job=job, blocked=blocked)
    output.parent.mkdir(parents=True, exist_ok=True)
    problems: list[str]
    if job is None:
        save_document(builder.doc, output)
        # a requested symbols list without its table has already stopped the build in _plan_parts
        problems = selfcheck(output, profile, plans, lists)
    else:  # the cover (and the declaration) stay in the file they are in: the thesis goes into that file
        thesis = output.with_name(f".{output.name}.{os.getpid()}.tmp")
        joined = output.with_name(f".{output.name}.{os.getpid()}.base.tmp")
        try:
            save_document(builder.doc, thesis)
            problems = selfcheck(thesis, profile, plans, lists)
            if problems:  # as without a cover: the file is written, the problems are reported
                os.replace(thesis, output)
            else:
                try:
                    base = put_thesis_into_base(thesis, job, joined)
                    problems = verify_package(joined) + check_result(joined, job.toc_entry)
                except NotInBase as exc:
                    problems = [f"封面放不进论文：{exc}"]
                    base = None
                os.replace(joined if not problems else thesis, output)
                if base is not None and not problems:
                    notes_warnings, notes_reminders = placed_notes(builder.pages, job, base, base.info)
                    builder.warnings += notes_warnings
                    reminders += notes_reminders
        finally:
            thesis.unlink(missing_ok=True)
            joined.unlink(missing_ok=True)
    return BuildResult(output, builder.warnings, plans, problems, lists, [m.name for m in missing], front, reminders)
