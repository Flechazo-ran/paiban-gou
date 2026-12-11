"""Word draft -> blocks with roles -> structure.json (spec 6.1).

Rules, in the order of priority: (1) an applied heading style or outline level, (2) a numbering
pattern (第1章, 1.1, 1.1.1, 图1-1, 表1-1, [n] after the reference heading), (3) a fixed title name
(摘要, ABSTRACT, 关键词, 目录, 结论, 参考文献, 附录, 致谢, 主要符号说明), (4) font size and bold, which
only ever gives a low confidence.

Two deliberate exceptions to "the style wins": a fixed title name overrides the style when the whole
line *is* that name (a "参考文献" in Heading 1 is a ``references_heading``, not a ``heading_1``), and
a numbering pattern that disagrees with the style gives way to the style, with a low confidence.

A numbering pattern alone is weak evidence ("1.5 倍提升" is a sentence), so a pattern without a heading
style is only trusted when it continues the numbers seen so far; a caption pattern ("图1-1 …") is only
trusted next to the picture or table it names.

The cover is everything before the first "摘要", "ABSTRACT" or "目录" title, but the search stops at the first
credible chapter heading, so a chapter is never swallowed. The old table of contents and the old
declaration page are discarded too; a region is decided before the type of a block is looked at.
"""
from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

from lxml import etree

from paiban_gou.analyze import docx_patterns as pat
from paiban_gou.analyze.docx_preflight import UnsupportedDocxError, find_textboxes, open_docx, preflight
from paiban_gou.analyze.journal_front import (
    first_chapter, is_journal_front, journal_front_blocks, journal_front_message,
)
from paiban_gou.analyze.docx_reader import (
    MC, W, StyleIndex, body_blocks, field_kinds, formula_children, has_anchor, has_visible_content, heading_level,
    in_textbox, is_discardable_sdt, is_formula_object, is_on, norm, para_text, paragraph_style_id, runs_of,
)
from paiban_gou.errors import refuse_overwrite
from paiban_gou.layout.citations import CITATION_RE
from paiban_gou.structure import Block, Options, Structure, save_structure, sha256_of

_SHORT = 40  # characters: the longest text a font-only heading hint can be


@dataclass
class Classified:
    role: str
    confidence: float
    #: what the block is when a condition that cannot be checked yet fails (a loose caption that is not next to a figure or table)
    alt: Optional["Classified"] = None


@dataclass
class DocxAnalysis:
    structure: Structure
    notices: list[str] = field(default_factory=list)


def _short(text: str, limit: int = 60) -> str:
    text = " ".join(text.split())
    return text if len(text) <= limit else text[: limit - 1] + "…"


# ----- small facts about one paragraph -----------------------------------------------------------

def _style_name(p: etree._Element, styles: StyleIndex) -> str:
    return styles.name(paragraph_style_id(p)).lower()


def _has_numpr(p: etree._Element) -> bool:
    return p.find(f"{W}pPr/{W}numPr") is not None


def _has_picture(p: etree._Element) -> bool:
    for tag in (W + "drawing", W + "pict"):
        for node in p.iter(tag):
            if in_textbox(node) or any(a.tag == MC + "Fallback" for a in node.iterancestors()):
                continue
            if next(node.iter(W + "txbxContent"), None) is not None:
                continue  # a text box, not a picture
            if node.getparent().tag == W + "object":
                continue  # the preview of an OLE object
            return True
    # an embedded object that is not an equation (a Visio or Excel drawing) is a picture too
    return any(not is_formula_object(run) for run in p.iter(W + "r") if run.find(W + "object") is not None)


def _is_bold(p: etree._Element, styles: StyleIndex) -> bool:
    runs = [r for r in runs_of(p) if "".join(r.itertext()).strip()]
    if runs:
        return all(is_on(r.find(f"{W}rPr/{W}b")) for r in runs)
    return is_on(styles.run_property(paragraph_style_id(p), "b"))


def _font_half_points(p: etree._Element, styles: StyleIndex) -> Optional[int]:
    for r in runs_of(p):
        size = r.find(f"{W}rPr/{W}sz")
        if size is not None:
            return int(size.get(W + "val", "0"))
    size = styles.run_property(paragraph_style_id(p), "sz")
    return int(size.get(W + "val", "0")) if size is not None else None


def _formula_and_number(p: etree._Element) -> Optional[bool]:
    """None when ``p`` is not a one-line formula; else whether a number stands next to it.

    A formula paragraph holds formula nodes and nothing but blanks, tabs and an optional number.
    """
    if not formula_children(p):
        return None
    rest = norm(para_text(p))
    if not rest:
        return False
    return True if pat.EQUATION_NUMBER_RE.match(rest) else None


def _is_toc_entry(p: etree._Element, styles: StyleIndex) -> bool:
    """An entry of an old list of contents: a TOC style, a hand-made line with a page number, or a blank."""
    if _style_name(p, styles).startswith(("toc ", "table of figures", "目录", "图表目录")):
        return True
    return not has_visible_content(p) or bool(pat.TOC_LINE_RE.match(para_text(p).strip()))


# ----- TOC fields ---------------------------------------------------------------------------------

def _toc_field_members(blocks: list[etree._Element]) -> tuple[set[int], bool]:
    """Positions of the blocks that lie inside a TOC field, and whether a TOC field was left open."""
    members: set[int] = set()
    stack: list[dict] = []
    for pos, block in enumerate(blocks):
        if block.tag != W + "p":
            continue
        for node in block.iter(W + "fldChar", W + "instrText", W + "fldSimple"):
            if node.tag == W + "fldSimple":
                if node.get(W + "instr", "").lstrip().upper().startswith("TOC"):
                    members.add(pos)
            elif node.tag == W + "instrText":
                if stack:
                    stack[-1]["instr"] += node.text or ""
            else:
                kind = node.get(W + "fldCharType")
                if kind == "begin":
                    stack.append({"instr": "", "start": pos})
                elif kind == "end" and stack:
                    field_ = stack.pop()
                    if field_["instr"].lstrip().upper().startswith("TOC"):
                        members.update(range(field_["start"], pos + 1))
    open_toc = any(f["instr"].lstrip().upper().startswith("TOC") for f in stack)
    return members, open_toc


# ----- the classifier -------------------------------------------------------------------------------

class _Classifier:
    def __init__(self, doc, blocks: list[etree._Element]):
        self.blocks = blocks
        self.styles = StyleIndex(doc.styles.element)
        self.toc_members, self.open_toc = _toc_field_members(blocks)
        self.section: Optional[str] = None  # abstract | abstract_en | references | appendix | symbols
        self.mode: Optional[str] = None  # "toc" | "decl": a region that is being discarded
        self.previous_role = ""
        self.cover_blocks = 0  # blocks before the abstract (or the first chapter), dropped as the cover; set by classify
        self.expect_appendix_title = False  # "附录A" stood alone: the next short line is the appendix title
        self.symbols_table_seen = False  # the first table after the symbol list title is the symbol table
        self.numbers = [0, 0, 0]  # chapter, section, subsection counted so far (hand-typed numbers win)

    # -- titles that stand alone
    def _title_key(self, p: etree._Element) -> str:
        raw = para_text(p).strip()
        if pat.APPENDIX_RE.match(raw) and len(raw) <= 80 and not raw.endswith(tuple(pat.SENTENCE_END)):
            return "appendix"  # "附录A 某某较长的标题" is longer than any other fixed title
        text = norm(raw)
        if not text or len(text) > 16:  # the longest fixed title: 研究生学位论文版权使用授权声明 (15)
            return ""
        if text in pat.ABSTRACT_TITLES:
            return "abstract"
        if text.lower() in pat.ABSTRACT_EN_TITLES:
            return "abstract_en"
        if text in pat.LIST_TITLES:
            return "list"
        if text in pat.DECLARATION_TITLES:
            return "declaration"
        if text in pat.SYMBOL_TITLES:
            return "symbols"
        core, _ = pat.fixed_title_core(raw)  # "9 结论", "第五章 结论", "6 参考文献"
        if core in pat.CONCLUSION_TITLES:
            return "conclusion"
        if core in pat.REFERENCE_TITLES:
            return "references"
        if core in pat.ACKNOWLEDGEMENT_TITLES:
            return "acknowledgement"
        return ""

    def _is_hard_title(self, p: etree._Element) -> bool:
        key = self._title_key(p)
        if key in ("abstract", "abstract_en", "conclusion", "references", "acknowledgement", "appendix", "symbols"):
            return True
        return bool(pat.CHAPTER_RE.match(para_text(p).strip())) or heading_level(p, self.styles) == 1

    # -- anchor of the cover
    def _credible_chapter(self, pos: int) -> bool:
        block = self.blocks[pos]
        if block.tag != W + "p" or pos in self.toc_members:
            return False
        text = para_text(block).strip()
        return bool(pat.CHAPTER_RE.match(text)) and len(text) <= 80 and not pat.TOC_LINE_RE.match(text)

    def cover_end(self) -> tuple[int, float]:
        """Position of the first "摘要" / "ABSTRACT" / "目录" title; everything before it is the cover.

        The search stops at the first credible chapter heading ("第N章 …", or "1 引言"): a "目录" that stands after
        the first chapter is a table of contents inside the text, and the chapter is not a cover. Without a title,
        the first "第N章" heading ends the cover, with a low confidence; a "1 引言" does so only when what stands in
        front of it looks like a filled cover (two of COVER_WORDS), as the build decides it too. A journal's title,
        authors and fund notes are never a cover: they stay where they are (journal_front).
        """
        strict = next((pos for pos in range(len(self.blocks)) if self._credible_chapter(pos)), None)
        numbered = first_chapter(self.blocks, self.toc_members)
        limit = min((p for p in (strict, numbered) if p is not None), default=None)
        end, confidence = 0, 1.0
        title = next((pos for pos, block in enumerate(self.blocks)
                      if (limit is None or pos < limit) and block.tag == W + "p" and pos not in self.toc_members
                      and self._title_key(block) in ("abstract", "abstract_en", "list")), None)
        if title is not None:
            end, confidence = title, 0.9
        elif strict is not None:
            end, confidence = strict, 0.6
        elif limit is not None:
            words = sum(1 for w in pat.COVER_WORDS
                        if any(w in para_text(b) for b in self.blocks[:limit] if b.tag == W + "p"))
            if words >= 2:
                end, confidence = limit, 0.6
        if end and is_journal_front(self.blocks, range(end)):
            return 0, 1.0
        return end, confidence

    # -- main entry
    def classify(self) -> list[Classified]:
        start, cover_confidence = self.cover_end()
        self.cover_blocks = start
        out: list[Classified] = [Classified("discard", cover_confidence)] * start
        for pos in range(start, len(self.blocks)):
            result = self._one(pos)
            out.append(result)
            self.previous_role = result.role
        return self._check_captions(out)

    @staticmethod
    def _check_captions(out: list[Classified]) -> list[Classified]:
        """A caption pattern is only trusted next to the picture or table it names: "图1-1 给出了结果" is a sentence."""
        wanted = {"figure_caption": "figure", "table_caption": "table"}
        for i, result in enumerate(out):
            if result.alt is not None:  # a caption without the hyphen: only next to its figure or table
                around = [out[j].role for j in (i - 1, i + 1) if 0 <= j < len(out)]
                out[i] = Classified(result.role, result.confidence) if wanted[result.role] in around else result.alt
                continue
            if result.role not in wanted or result.confidence != 0.9:
                continue
            around = [out[j].role for j in (i - 1, i + 1) if 0 <= j < len(out)]
            if wanted[result.role] not in around:
                out[i] = Classified(result.role, 0.7)
        return out

    def _one(self, pos: int) -> Classified:
        block = self.blocks[pos]
        if block.tag == W + "sdt":
            return self._sdt(pos, block)
        if pos in self.toc_members:
            return Classified("discard", 0.9)
        key = self._title_key(block) if block.tag == W + "p" else ""
        if key == "list":
            self.mode, self.section = "toc", None
            return Classified("discard", 0.95)
        if key == "declaration":
            self.mode, self.section = "decl", None
            return Classified("discard", 0.9)
        # the old contents list and the old declaration page are decided before the type of the block is
        # looked at: a signature table on the declaration page is not a table of the thesis
        if self.mode == "toc":
            if block.tag == W + "p" and _is_toc_entry(block, self.styles):
                return Classified("discard", 0.9)
            self.mode = None
        if self.mode == "decl":
            if block.tag == W + "p" and self._is_hard_title(block):
                self.mode = None
            else:
                return Classified("discard", 0.9)
        if block.tag == W + "tbl":
            return self._table(block)
        return self._paragraph(block, key)

    def _sdt(self, pos: int, sdt: etree._Element) -> Classified:
        if is_discardable_sdt(sdt):
            return Classified("discard", 0.9)
        raise UnsupportedDocxError(
            f"第 {pos + 1} 个块是内容控件（w:sdt），程序没法安全地处理它。"
            "请在 Word 或 WPS 里右键它，选「删除内容控件」（保留内容），保存后重新运行。"
        )

    def _table(self, tbl: etree._Element) -> Classified:
        if self.section == "symbols" and not self.symbols_table_seen:
            self.symbols_table_seen = True  # a note may stand between the title and the table
            return Classified("symbol_table", 0.9)
        rows = tbl.findall(W + "tr")
        cells = [c for r in rows for c in r.findall(W + "tc")]
        if len(rows) == 1 and 2 <= len(cells) <= 3:
            paragraphs = [p for c in cells for p in c.findall(W + "p")]
            formulas = [p for p in paragraphs if formula_children(p)]
            rest = norm("".join(para_text(p) for p in paragraphs))
            if formulas and (not rest or pat.EQUATION_NUMBER_RE.match(rest)):
                return Classified("equation", 0.85)
        return Classified("table", 0.95)

    # -- one paragraph
    def _paragraph(self, p: etree._Element, key: str) -> Classified:
        text = para_text(p).strip()
        style_level = heading_level(p, self.styles)
        if not has_visible_content(p):
            # a blank paragraph that holds a bookmark, a comment range or a field boundary is kept for a person to look at
            return Classified("body", 0.7) if has_anchor(p) else Classified("discard", 0.95)
        if pat.CONTINUED_RE.match(norm(text)):  # 续表: made again from the profile when the tables are split
            return Classified("discard", 0.9)
        if _has_picture(p) and not text:
            return Classified("figure", 0.9)
        if _has_picture(p) and text:
            return Classified("body", 0.5)
        numbered_formula = _formula_and_number(p)
        if numbered_formula is not None:
            return Classified("equation", 0.95 if numbered_formula else 0.9)
        if self.expect_appendix_title:
            self.expect_appendix_title = False
            title = self._appendix_title(key, text)
            if title:
                return title
        special = self._special(p, key, text)
        if special:
            return special
        if self.section == "references":
            return self._reference(p, text, style_level)
        heading = self._heading(p, text, style_level)
        if heading:
            return heading
        caption = self._caption(p, text)
        if caption:
            return caption
        return self._rest(p, text)

    def _rest(self, p: etree._Element, text: str) -> Classified:
        """What a paragraph is when it is no title, no heading, no caption: abstract text, list item, font hint, body."""
        if self.section in ("abstract", "abstract_en"):
            return Classified(self.section, 0.9)
        if pat.LIST_ITEM_RE.match(text) or _has_numpr(p) or _style_name(p, self.styles).startswith("list"):
            return Classified("list_item", 0.9 if pat.LIST_ITEM_RE.match(text) else 0.85)
        hint = self._font_hint(p, text)
        return hint or Classified("body", 0.9)

    def _special(self, p: etree._Element, key: str, text: str) -> Optional[Classified]:
        if key in ("abstract", "abstract_en"):
            self.section = key
            return Classified("discard", 0.95)  # the title is generated again from the profile
        in_abstract = self.section in ("abstract", "abstract_en")
        has_colon = any(c in text[:12] for c in ":：")
        if pat.KEYWORDS_RE.match(text) and (in_abstract or has_colon) and len(text) < 200:
            self.section = None
            return Classified("keywords", 0.95)
        if pat.KEYWORDS_EN_RE.match(text) and (in_abstract or has_colon) and len(text) < 300:
            self.section = None
            return Classified("keywords_en", 0.95)
        simple = {"conclusion": "conclusion", "references": "references_heading",
                  "acknowledgement": "acknowledgement", "appendix": "appendix_heading", "symbols": "heading_1"}
        if key in simple:
            self.section = {"references": "references", "appendix": "appendix", "symbols": "symbols"}.get(key)
            if key == "symbols":
                self.symbols_table_seen = False
            if key == "conclusion":
                self._count(1, pat.leading_number(text))
            self.expect_appendix_title = key == "appendix" and not pat.APPENDIX_RE.match(text).group(2).strip()
            numbered = key in ("conclusion", "references", "acknowledgement") and pat.fixed_title_core(text)[1]
            return Classified(simple[key], 0.9 if numbered else 0.95)
        return None

    def _appendix_title(self, key: str, text: str) -> Optional[Classified]:
        """The line under a stand-alone "附录A": short, no sentence punctuation, not a numbered heading."""
        numbered = pat.CHAPTER_RE.match(text) or pat.SECTION_RE.match(text)
        if key or numbered or len(text) > _SHORT or text.endswith(tuple(pat.SENTENCE_END)):
            return None
        return Classified("appendix_title", 0.85)

    def _count(self, level: int, typed: Optional[int] = None) -> None:
        """Remember a heading of ``level`` (typed: the number the author wrote, when we could read it)."""
        self.numbers[level - 1] = typed if typed is not None else self.numbers[level - 1] + 1
        for deeper in range(level, 3):
            self.numbers[deeper] = 0

    def _continues_numbering(self, level: int, text: str) -> bool:
        """Does a hand-typed "1.2" / "1.2.1" continue the numbers counted so far?

        "1.5 倍提升" after section 1.1 does not; "1.2" after "1.1" does.
        """
        match = (pat.SECTION_RE if level == 2 else pat.SUBSECTION_RE).match(text)
        typed = [int(g) for g in match.groups()[:level]]
        expected = self.numbers[: level - 1] + [self.numbers[level - 1] + 1]
        return typed == expected

    def _heading(self, p: etree._Element, text: str, style_level: Optional[int]) -> Optional[Classified]:
        numbered = None
        if len(text) <= 80 and not text.endswith(tuple(pat.SENTENCE_END)):
            sub, sec = pat.SUBSECTION_RE.match(text), pat.SECTION_RE.match(text)
            if pat.CHAPTER_RE.match(text):
                numbered = 1
            elif sub and sub.group(4):
                numbered = 3
            elif sec and sec.group(3):  # "1.3 3D模型" is a heading; whether "1.5 倍提升" is one is decided by the numbering
                numbered = 2
        if style_level:  # the style wins over a numbering pattern that says something else (spec 6.1)
            level = min(style_level, 3)
            self.section = None
            typed = pat.chapter_number(text) if level == 1 else None
            self._count(level, typed)
            if numbered and numbered != style_level:
                return Classified(f"heading_{level}", 0.7)
            return Classified(f"heading_{level}", 0.97 if numbered else (0.95 if style_level <= 3 and len(text) <= 80 else 0.6))
        if numbered:
            self.section = None
            if numbered == 1:
                self._count(1, pat.chapter_number(text))
                return Classified("heading_1", 0.9)
            # without a heading style a number is weak evidence: trust it only when it continues the numbering
            fits = self._continues_numbering(numbered, text)
            if fits:  # a doubtful line must not move the counters for the lines after it
                self._count(numbered, int(re.findall(r"\d+", text)[numbered - 1]))
            return Classified(f"heading_{numbered}", 0.9 if fits else 0.6)
        return None

    def _caption(self, p: etree._Element, text: str) -> Optional[Classified]:
        match = pat.CAPTION_RE.match(text)
        named = _style_name(p, self.styles) in ("caption", "题注", "图题", "表题")
        if text.startswith(("图", "表")) and len(text) <= 80 and not text.endswith("。") \
                and field_kinds(p) & {"SEQ", "STYLEREF"}:
            return Classified("figure_caption" if text.startswith("图") else "table_caption", 0.95)  # made by Word's "insert caption"
        if not match and not named:
            loose = pat.LOOSE_CAPTION_RE.match(text)
            if loose and len(text) <= 80 and not text.endswith("。"):
                return Classified("figure_caption" if loose.group(1) == "图" else "table_caption", 0.85,
                                  alt=self._rest(p, text))
            return None
        if match:
            role = "figure_caption" if match.group(1) == "图" else "table_caption"
        else:
            role = "figure_caption" if text.startswith("图") else "table_caption" if text.startswith("表") else ""
            if not role:
                return None
        sentence = text.endswith("。") or len(text) > 80
        if sentence and not named:
            return None
        if match and not match.group(4) and not named:
            return Classified(role, 0.7 if len(text) <= _SHORT else 0.5)
        return Classified(role, 0.95 if named else 0.9)

    def _reference(self, p: etree._Element, text: str, style_level: Optional[int]) -> Classified:
        heading = self._heading(p, text, style_level)  # a heading ends the reference list
        if heading:
            return heading
        if pat.REFERENCE_LABEL_RE.match(text):
            return Classified("reference_item", 0.95)
        if self._is_reference_note(text):  # "参考文献说明：现有27篇……": no entry, a person decides (discard or something else)
            return Classified("body", 0.5)
        return Classified("reference_item", 0.85 if _has_numpr(p) else 0.7)

    @staticmethod
    def _is_reference_note(text: str) -> bool:
        """No ``[n]``, no type mark ([J], [M]…), and it starts with 说明/注 or has a colon early: a note, not an entry."""
        if pat.REFERENCE_TYPE_RE.search(text):
            return False
        return text.startswith(("说明", "注")) or any(c in text[:20] for c in ":：")

    def _font_hint(self, p: etree._Element, text: str) -> Optional[Classified]:
        """Rule 4: a short line without sentence punctuation that is big or bold looks like a heading."""
        if len(text) > _SHORT or text.endswith(tuple(pat.SENTENCE_END)) or "\n" in text:
            return None
        size = _font_half_points(p, self.styles) or 0
        if size >= 32:
            return Classified("heading_1", 0.5)
        if size >= 28:
            return Classified("heading_2", 0.5)
        if _is_bold(p, self.styles):
            return Classified("heading_3", 0.4)
        return None


# ----- entry point ----------------------------------------------------------------------------------

def _table_text(tbl: etree._Element) -> str:
    first = tbl.find(W + "tr")
    cells = first.findall(W + "tc") if first is not None else []
    return " | ".join(para_text(c.find(W + "p")).strip() if c.find(W + "p") is not None else "" for c in cells)


def headings_without_parent(roles: list[tuple[int, str]]) -> list[int]:
    """Indexes of the ``heading_3`` blocks that have no ``heading_2`` before them in their chapter.

    ``roles`` is ``(index, role)`` in document order. Numbering such a heading would give "1.0.1".
    """
    found, has_section = [], False
    for index, role in roles:
        if role in ("heading_1", "conclusion"):
            has_section = False
        elif role == "heading_2":
            has_section = True
        elif role == "heading_3" and not has_section:
            found.append(index)
    return found


def _collect_notices(doc, notices: list[str], blocks: list[etree._Element], structure_blocks: list[Block],
                     classifier: _Classifier) -> list[str]:
    if classifier.open_toc:
        notices.append("目录域没有结束（缺少 end 标记），按目录样式和页码格式识别旧目录，请核对被丢弃的部分。")
    for index in find_textboxes(doc):
        notices.append(f"第 {index} 个块里有文本框或形状，里面的文字不会套用格式，请在 WPS 里手动检查。")
    cover = [b for b in structure_blocks[:classifier.cover_blocks] if b.text.strip()]
    if cover:
        notices.append(f"初稿开头第 1～{classifier.cover_blocks} 个块（从「{cover[0].text.strip()}」开始）"
                       "当作封面、题名页，不当作论文正文排版。像填好的封面（有作者、导师这类信息）的话，原样留在论文里；"
                       "不像的话，没有排进论文，论文第 1 页留封面空白页：给了学校模板（--template）时封面用模板的，"
                       "否则请用学校的封面另做，放进这张空白页。")
    front_blocks = journal_front_blocks(blocks, [b.role for b in structure_blocks], classifier.toc_members)
    if front_blocks:
        notices.append(journal_front_message(front_blocks))
    roles = {b.role for b in structure_blocks}
    for role, label in (("abstract", "摘要"), ("keywords", "关键词"), ("abstract_en", "ABSTRACT"),
                        ("keywords_en", "KEYWORDS"), ("heading_1", "正文章节"), ("conclusion", "结论"),
                        ("references_heading", "参考文献"), ("acknowledgement", "致谢")):
        if role not in roles:
            notices.append(f"没有识别到{label}。")
    for index in headings_without_parent([(b.index, b.role) for b in structure_blocks]):
        notices.append(f"第 {index} 个块是三级标题，但它前面没有二级标题（缺少父级标题），build 会报错，请先改角色或补上二级标题。")
    for b in structure_blocks:
        text = para_text(blocks[b.index - 1]).strip() if b.kind == "paragraph" else ""
        if b.role in ("heading_1", "heading_2", "heading_3", "conclusion", "references_heading", "acknowledgement",
                      "appendix_heading", "appendix_title") \
                and CITATION_RE.search(text):
            notices.append(f"第 {b.index} 个块是标题，里面有引用标注，build 会报错，请先改掉：{text}")
    return notices


def analyze_docx(source: Path, output: Path) -> DocxAnalysis:
    refuse_overwrite(output, source)
    doc = open_docx(str(source))
    notices = preflight(doc)  # first: the roles of a draft with tracked changes mean nothing
    blocks = body_blocks(doc)
    classifier = _Classifier(doc, blocks)
    classified = classifier.classify()
    structure_blocks = []
    for n, (element, result) in enumerate(zip(blocks, classified), start=1):
        is_table = element.tag == W + "tbl"
        if is_table:
            text = _table_text(element)
        elif element.tag == W + "sdt":
            text = _short(" ".join(para_text(p) for p in element.iter(W + "p")))
        else:
            text = para_text(element, marks=True)
        structure_blocks.append(Block(
            id=n, kind="table" if is_table else "paragraph", index=n, role=result.role,
            text=_short(text), confidence=result.confidence,
        ))
    notices = _collect_notices(doc, notices, blocks, structure_blocks, classifier)
    output.parent.mkdir(parents=True, exist_ok=True)
    structure = Structure(
        source=Path(os.path.relpath(source.resolve(), output.resolve().parent)).as_posix(),
        sha256=sha256_of(source),
        options=Options(lists=["symbols"] if any(b.role == "symbol_table" for b in structure_blocks) else []),
        blocks=structure_blocks,
    )
    save_structure(structure, output)
    return DocxAnalysis(structure, notices)
