"""The cover and the declaration page, taken as they are from a Word file: the draft itself, or the school's template.

The program does not make a cover or a declaration page, and never writes either into the thesis: every school has
its own, with a logo, tables and its own fonts, and the program does not change the content of a thesis. The thesis
gets a blank page for each, where the school puts it (see layout.declaration.add_blank_pages); the user puts the
school's pages there. When the draft already has a filled cover (and declaration), or the user gives the school's
template, those pages go to a file of their own (write_front_file): a copy of that file cut down to the cover and
the declaration, so its layout is the original's to the character (copying a cover into the thesis changed the
characters per line, as the default font size, the grid and the compatibility options of the two files differ).
A declaration after the cover in the same file goes with it (WUST: right after the cover; BIGC: at the end of the
template, so the file has the cover, a section break, then the declaration). A declaration that is in the other
file than the cover is copied in after it with Copier. A declaration the user wrote into the profile (their own
wording) is written into the thesis by the program, so no blank page is left for it.

Where things are in the source file:

* the cover is everything before the page of the first "摘要" / "ABSTRACT" / "目录" title, or before the page of the
  declaration when the declaration comes first (as in the WUST template);
* the declaration runs from the page of its first title to the end of that section (or of the file).

Copier, for a declaration that comes from the other file: every style the pages use comes along under a new id and name
(``模板·…``), with the source's document defaults folded into it, so the pages do not take the formatting of the copy's Normal style; theme
fonts are written as the font names of the source's theme; pictures and embedded objects come with their parts;
bookmarks, comments and list numbering are left out (their ids belong to the other file).
"""
from __future__ import annotations

import copy
import json
import re
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Optional

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.part import Part
from lxml import etree

from paiban_gou.analyze import docx_patterns as pat
from paiban_gou.analyze.docx_preflight import open_docx, preflight
from paiban_gou.analyze.docx_reader import W, is_on, norm
from paiban_gou.analyze.journal_front import first_chapter, is_journal_front
from paiban_gou.layout.xmlutil import el

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
W14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
V = "{urn:schemas-microsoft-com:vml}"
O = "{urn:schemas-microsoft-com:office:office}"

#: words of a filled cover: a draft's first page is kept as its cover only when it has two of them
COVER_WORDS = pat.COVER_WORDS
#: a template's instructions left on the cover: （黑体一号加粗居中）, （二选一）, （填写实际答辩时间）
INSTRUCTION_RE = re.compile(r"[（(][^（()）]*?(?:号|加粗|居中|靠下|二选一|填写|字体|Times New Roman|新罗马|宋体|黑体|仿宋|楷体|封面为)"
                            r"[^（()）]*[）)]")
_PARENTHESES_RE = re.compile(r"[（(][^（()）]*[）)]")

_RPR_ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow",
              "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern",
              "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs",
              "em", "lang", "eastAsianLayout", "specVanish", "oMath"]
_PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
              "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
              "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
              "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
              "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"]
_STYLE_ORDER = ["name", "aliases", "basedOn", "next", "link", "autoRedefine", "hidden", "uiPriority", "semiHidden",
                "unhideWhenUsed", "qFormat", "locked", "personal", "personalCompose", "personalReply", "rsid", "pPr", "rPr",
                "tblPr", "trPr", "tcPr", "tblStylePr"]
_SECT_SETUP = ("pgSz", "pgMar", "vAlign", "docGrid", "cols", "textDirection", "lnNumType", "pgBorders")
_DROPPED = ("bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "permStart", "permEnd", "proofErr")


def _sort(parent: etree._Element, order: list[str]) -> None:
    rank = {name: n for n, name in enumerate(order)}
    children = list(parent)
    children.sort(key=lambda c: rank.get(etree.QName(c).localname, len(order)))
    for child in children:
        parent.append(child)


def _text(node: etree._Element) -> str:
    return "".join(t.text or "" for t in node.iter(W + "t"))


def _key(node: etree._Element) -> str:
    """The text of a block as a title: no blanks, no instruction in parentheses (摘  要 （黑体小二号加粗） -> 摘要)."""
    return _PARENTHESES_RE.sub("", norm(_text(node)))


def _has_content(node: etree._Element) -> bool:
    if node.tag != W + "p":
        return True
    if norm(_text(node)):
        return True
    return any(True for tag in ("drawing", "pict", "object") for _ in node.iter(W + tag))


def _page_breaks(p: etree._Element) -> list[etree._Element]:
    return [br for br in p.iter(W + "br") if br.get(W + "type") == "page"]


def _sect_of(block: etree._Element) -> Optional[etree._Element]:
    return block.find(f"{W}pPr/{W}sectPr") if block.tag == W + "p" else None


def _breaks_before(block: etree._Element) -> bool:
    mark = block.find(f"{W}pPr/{W}pageBreakBefore") if block.tag == W + "p" else None
    return mark is not None and is_on(mark)


def is_copied_style(style_id: Optional[str], name: Optional[str] = None) -> bool:
    """A style that came with a copied cover or declaration (Copier): its pages keep the source's format."""
    return bool(style_id and style_id.startswith(COPIED_PREFIXES)) or bool(name and name.startswith(COPIED_LABELS))


#: id prefixes and name prefixes of the styles Copier writes
COPIED_PREFIXES = ("Tpl", "Src")
COPIED_LABELS = ("模板·", "初稿·")


@dataclass
class _Start:
    """Where a page starts: before block ``index``, or inside it after its last page break (``inside``)."""
    index: int
    inside: bool = False


def _page_start(blocks: list[etree._Element], i: int) -> _Start:
    for j in range(i, -1, -1):
        block = blocks[j]
        if j < i and _sect_of(block) is not None:
            return _Start(j + 1)
        if block.tag == W + "p" and _page_breaks(block):
            text_after = _split(block)[1]
            if j < i or (text_after is not None and _has_content(text_after)):
                return _Start(j, inside=True)
        if _breaks_before(block):
            return _Start(j)
    return _Start(0)


def _split(p: etree._Element) -> tuple[Optional[etree._Element], Optional[etree._Element]]:
    """The paragraph cut at its last page break: what stands before it and what after it (None when nothing),
    each a paragraph of its own with the paragraph's properties; the break itself is left out."""
    br = _page_breaks(p)[-1]
    run = br.getparent()
    while run.getparent() is not p:  # a break inside a hyperlink or a smart tag: cut at the child of the paragraph
        run = run.getparent()
    ppr = p.find(W + "pPr")
    before, after = [], []
    side = before
    for child in p:
        if child is ppr:
            continue
        if child is run:
            first, second = copy.deepcopy(run), copy.deepcopy(run)
            # in the first copy, drop everything from the break on; in the second, everything up to it
            for copy_, keep_before in ((first, True), (second, False)):
                mark = [b for b in copy_.iter(W + "br") if b.get(W + "type") == "page"][-1]
                holder = mark.getparent()
                siblings = list(holder)
                at = siblings.index(mark)
                for k, sibling in enumerate(siblings):
                    if sibling.tag == W + "rPr":
                        continue
                    if (keep_before and k >= at) or (not keep_before and k <= at):
                        holder.remove(sibling)
            before.append(first)
            side = after
            after.append(second)
            continue
        side.append(copy.deepcopy(child))

    def paragraph(children):
        if not any(c.tag != W + "pPr" and (_text(c).strip() or c.find(f".//{W}drawing") is not None) for c in children):
            return None
        new = el("p")
        if ppr is not None:
            new.append(copy.deepcopy(ppr))
        for child in children:
            new.append(child)
        return new

    return paragraph(before), paragraph(after)


def _trim(blocks: list[etree._Element]) -> list[etree._Element]:
    while blocks and not _has_content(blocks[-1]):
        blocks.pop()
    return blocks


def _region(blocks: list[etree._Element], start: _Start, end: _Start) -> list[etree._Element]:
    """Copies of the blocks from ``start`` to ``end`` (a page start), the cut blocks split."""
    out = []
    for i in range(start.index, min(end.index + (1 if end.inside else 0), len(blocks))):
        block = blocks[i]
        if i == start.index and start.inside:
            piece = _split(block)[1]
        elif i == end.index and end.inside:
            piece = _split(block)[0]
        else:
            piece = copy.deepcopy(block)
        if piece is not None:
            out.append(piece)
    return out


def _is_hard_title(key: str) -> bool:
    return (key in pat.ABSTRACT_TITLES or key.lower() in pat.ABSTRACT_EN_TITLES or key in pat.LIST_TITLES
            or key in pat.REFERENCE_TITLES or key in pat.ACKNOWLEDGEMENT_TITLES
            or bool(pat.CHAPTER_RE.match(key)) and len(key) <= 40)


def _declaration_start(blocks: list[etree._Element], keys: list[str], title: int) -> _Start:
    """The page of the first declaration title, but no further back than the short lines right above it (the school
    name over the title): a draft without page breaks would otherwise give the chapters before it."""
    start = _page_start(blocks, title)
    for i in range(title - 1, start.index - 1, -1):
        block, text = blocks[i], norm(_text(blocks[i]))
        school = len(text) <= 20 and text.endswith(("大学", "学院", "学校", "研究院", "研究所"))
        if block.tag != W + "p" or not (school or not _has_content(block)):
            return _Start(i + 1)
    return start


@dataclass
class FrontMatter:
    """The cover and the declaration of one source file (copies of its elements, not yet in the formatted copy)."""
    source: Path
    doc: object  # the source document (python-docx), for its parts and styles
    cover: list[etree._Element] = field(default_factory=list)
    cover_setup: Optional[etree._Element] = None  # the sectPr that governs the cover in the source
    cover_blocks: tuple[int, int] = (0, 0)  # 1-based, for the messages
    declaration: list[etree._Element] = field(default_factory=list)
    declaration_setup: Optional[etree._Element] = None  # the sectPr that governs the declaration in the source
    cover_end: Optional[_Start] = None  # where the cover ends in the source (its blocks start at 0)
    declaration_range: Optional[tuple[_Start, _Start]] = None
    declaration_follows_cover: bool = False  # the declaration starts where the cover ends (WUST)


def locate(path: Path, *, draft: bool) -> FrontMatter:
    """The cover and the declaration of ``path``. For a draft (``draft``), the first pages count as a cover only when
    they look like a filled one (two of COVER_WORDS); a template's first pages are its cover whatever they say."""
    doc = open_docx(path)
    if not draft:
        preflight(doc)  # tracked changes in the template would be copied as they are
    body = doc.element.body
    blocks = [c for c in body if c.tag in (W + "p", W + "tbl", W + "sdt")]
    keys = [_key(b) if b.tag == W + "p" else "" for b in blocks]
    found = FrontMatter(path, doc)
    titles = [i for i, k in enumerate(keys) if k in pat.DECLARATION_TITLES]
    first_hard = next((i for i, k in enumerate(keys) if _is_hard_title(k)), None)
    declaration_start = _declaration_start(blocks, keys, titles[0]) if titles else None
    if titles:
        end_index = len(blocks)
        for k in range(titles[-1], len(blocks)):
            if _sect_of(blocks[k]) is not None:
                end_index = k + 1
                break
        end = _Start(end_index)
        after = next((i for i in range(titles[-1] + 1, len(blocks)) if _is_hard_title(keys[i])), None)
        if after is not None:
            limit = _page_start(blocks, after)
            if (limit.index, limit.inside) < (end.index, end.inside):
                end = limit
        found.declaration = _trim(_region(blocks, declaration_start, end))
        found.declaration_range = (declaration_start, end)
        found.declaration_setup = next((s for b in blocks[titles[0]:] if (s := _sect_of(b)) is not None),
                                       body.find(W + "sectPr"))
    # the cover ends where the abstract (or the contents, or the first chapter) or a declaration in front begins
    hard_start = None
    if first_hard is not None:
        hard_start = _page_start(blocks, first_hard)
        if hard_start.index == 0 and not hard_start.inside:  # no page break before it: the title itself ends the cover
            hard_start = _Start(first_hard)
    # a draft's cover ends at the latest where its first chapter begins ("第1章 …" or "1 引言"): a draft without
    # a "摘要" title must not give the whole text as its cover
    chapter = first_chapter(blocks) if draft else None
    ends = [s for s in (hard_start,
                        (declaration_start if titles and (first_hard is None or titles[0] < first_hard) else None),
                        _Start(chapter) if chapter is not None else None)
            if s is not None]
    cover_end = min(ends, key=lambda s: (s.index, s.inside)) if ends else _Start(len(blocks))
    cover = _trim(_region(blocks, _Start(0), cover_end))
    if draft and (not ends or sum(1 for w in COVER_WORDS if any(w in _text(b) for b in cover)) < 2
                  or is_journal_front(blocks, range(cover_end.index))):
        cover = []  # no end to be found, no marks of a filled cover, or a journal's title and authors: no cover
    if cover:
        found.cover = cover
        found.cover_end = cover_end
        found.declaration_follows_cover = bool(titles) and (declaration_start.index, declaration_start.inside) == \
            (cover_end.index, cover_end.inside)
        last = cover_end.index if cover_end.inside else cover_end.index - 1
        found.cover_blocks = (1, max(1, last + 1))
        setup = next((s for b in blocks[max(0, last):] if (s := _sect_of(b)) is not None), None)
        found.cover_setup = setup if setup is not None else body.find(W + "sectPr")
    return found


#: a text that is only a format description: 仿宋_GB2312三号加粗靠下居中, Times New Roman, 宋体五号
_FORMAT_WORD = (r"(?:仿宋_GB2312|楷体_GB2312|华文[\u4e00-\u9fff]{2}|宋体|黑体|仿宋|楷体|隶书|幼圆|Times\s*New\s*Roman|新罗马|Arial|"
                r"小?[初一二三四五六七八]号|小初|\d+(?:\.\d+)?\s*(?:号|磅|pt)|不?加粗|居中|居左|居右|靠下|靠上|靠左|靠右|"
                r"两端对齐|斜体|下划线|字体|字号|行距|[、，,/／\s])")
FORMAT_ONLY_RE = re.compile(rf"^{_FORMAT_WORD}+$")
_RED = {"FF0000", "C00000", "E60000", "FF0101", "RED"}


def _own_texts(p: etree._Element) -> list[etree._Element]:
    """The w:t of ``p`` itself (not of a text box or a nested table inside it)."""
    out = []
    for t in p.iter(W + "t"):
        holder = t.getparent()
        while holder is not None and holder.tag != W + "p":
            holder = holder.getparent()
        if holder is p:
            out.append(t)
    return out


def _is_red(run: Optional[etree._Element]) -> bool:
    color = run.find(f"{W}rPr/{W}color") if run is not None else None
    return color is not None and (color.get(W + "val") or "").upper() in _RED


def strip_instructions(node: etree._Element) -> list[str]:
    """Take a template's instructions out of ``node``: red text (the schools write their instructions in red), a
    parenthesis that describes a format or tells what to do (（黑体一号加粗居中）, （二选一）, （填写实际答辩时间）), and a
    paragraph that is nothing but a format description (仿宋_GB2312三号加粗靠下居中, where the value goes). Underlined
    blanks, tabs and the rest stay. A paragraph left without text keeps the format of what was taken out on its
    paragraph mark, so what the user types there gets it. Returns the texts taken out."""
    removed: list[str] = []
    paragraphs = [node] if node.tag == W + "p" else []
    paragraphs += [p for p in node.iter(W + "p") if p is not node]
    for p in paragraphs:
        texts = _own_texts(p)
        if not texts:
            continue
        full = "".join(t.text or "" for t in texts)
        drop = [False] * len(full)
        at = 0
        for t in texts:
            n = len(t.text or "")
            if _is_red(t.getparent()):
                drop[at:at + n] = [True] * n
            at += n
        for m in INSTRUCTION_RE.finditer(full):
            drop[m.start():m.end()] = [True] * (m.end() - m.start())
        left = "".join(ch for ch, gone in zip(full, drop) if not gone)
        if left.strip() and FORMAT_ONLY_RE.match(left):
            drop = [True] * len(full)
        if not any(drop):
            continue
        piece, pieces = [], []
        for ch, gone in zip(full, drop):
            if gone:
                piece.append(ch)
            elif piece:
                pieces.append("".join(piece)); piece = []
        if piece:
            pieces.append("".join(piece))
        removed += [x.strip() for x in pieces if x.strip()]
        first_format = None
        at = 0
        for t in texts:
            text = t.text or ""
            kept = "".join(ch for ch, gone in zip(text, drop[at:at + len(text)]) if not gone)
            if kept != text and first_format is None and t.getparent().find(W + "rPr") is not None:
                first_format = t.getparent().find(W + "rPr")
            at += len(text)
            t.text = kept
            if kept != kept.strip():
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        for t in texts:  # a run that held only removed text goes; runs with tabs, breaks, pictures stay
            run = t.getparent()
            if not (t.text or ""):
                run.remove(t)
                if run.tag == W + "r" and not [c for c in run if c.tag != W + "rPr"] and run.getparent() is not None:
                    run.getparent().remove(run)
        if not norm(_text(p)) and first_format is not None:
            ppr = p.find(W + "pPr")
            if ppr is None:
                ppr = el("pPr")
                p.insert(0, ppr)
            mark = copy.deepcopy(first_format)
            for color in mark.findall(W + "color"):
                mark.remove(color)
            for old in ppr.findall(W + "rPr"):
                ppr.remove(old)
            ppr.append(mark)
            _sort(ppr, _PPR_ORDER)
    return removed


def instructions(blocks) -> list[str]:
    """The template's instructions left in these texts: （黑体一号加粗居中）, （二选一）, …"""
    return [m.group(0) for text in blocks for m in INSTRUCTION_RE.finditer(text)]


# -- copying into the formatted copy ------------------------------------------------------------------------------

def fix_units(node: etree._Element) -> None:
    """Outline levels go: the copied titles are not thesis headings, and the contents must not list them (the BIGC
    template's declaration titles have one)."""
    for level in list(node.iter(W + "outlineLvl")):
        level.getparent().remove(level)


def _theme_fonts(doc) -> dict[str, str]:
    """minorHAnsi -> the font name, from the theme of ``doc`` ({} when it has none)."""
    try:
        theme = doc.part.part_related_by(RT.THEME)
    except KeyError:
        return {}
    root = etree.fromstring(theme.blob)
    fonts = {}
    for kind in ("major", "minor"):
        node = root.find(f".//{A}{kind}Font")
        if node is None:
            continue
        latin = node.find(A + "latin")
        ea = node.find(A + "ea")
        cs = node.find(A + "cs")
        hans = next((f.get("typeface") for f in node.findall(A + "font") if f.get("script") == "Hans"), "")
        if latin is not None and latin.get("typeface"):
            fonts[f"{kind}HAnsi"] = fonts[f"{kind}Ascii"] = latin.get("typeface")
        east = (ea.get("typeface") if ea is not None else "") or hans
        if east:
            fonts[f"{kind}EastAsia"] = east
        if cs is not None and cs.get("typeface"):
            fonts[f"{kind}Bidi"] = cs.get("typeface")
    return fonts


def _resolve_fonts(node: etree._Element, theme: dict[str, str]) -> None:
    for fonts in node.iter(W + "rFonts"):
        for attr, plain in (("asciiTheme", "ascii"), ("hAnsiTheme", "hAnsi"), ("eastAsiaTheme", "eastAsia"),
                            ("cstheme", "cs")):
            value = fonts.get(W + attr)
            if value is None:
                continue
            name = theme.get(value)
            if name:
                fonts.set(W + plain, name)
                del fonts.attrib[W + attr]


class Copier:
    """Copies elements of ``source`` (a python-docx document) into ``target``: styles, parts and ids follow."""

    def __init__(self, target, source, label: str = "模板"):
        self.target, self.source, self.label = target, source, label
        self.prefix = "Tpl" if label == "模板" else "Src"
        self.styles: dict[str, str] = {}  # source style id -> id in the target
        self.parts: dict[str, Part] = {}  # source partname -> the copy in the target
        self.dropped: list[str] = []  # what could not come along, for a warning
        self.removed: list[str] = []  # the template's instructions taken out (strip_instructions)
        self.theme = _theme_fonts(source)
        self._source_styles = {s.get(W + "styleId"): s for s in source.styles.element.findall(W + "style")}
        defaults = source.styles.element.find(W + "docDefaults")
        self._default_rpr = defaults.find(f"{W}rPrDefault/{W}rPr") if defaults is not None else None
        self._default_ppr = defaults.find(f"{W}pPrDefault/{W}pPr") if defaults is not None else None
        self._next_drawing_id = 1 + max((int(d.get("id")) for d in target.element.body.iter(WP + "docPr")
                                         if (d.get("id") or "").isdigit()), default=0)
        self._shape_serial = 0

    # styles
    def _taken(self) -> tuple[set[str], set[str]]:
        styles = self.target.styles.element.findall(W + "style")
        return ({s.get(W + "styleId") for s in styles},
                {s.find(W + "name").get(W + "val") for s in styles if s.find(W + "name") is not None})

    def style(self, sid: Optional[str]) -> Optional[str]:
        """The id in the target of the source style ``sid`` (copied with its basedOn chain the first time)."""
        if sid is None or sid not in self._source_styles:
            return None
        if sid in self.styles:
            return self.styles[sid]
        source = self._source_styles[sid]
        ids, names = self._taken()
        new_id, n = f"{self.prefix}{sid}", 2
        while new_id in ids:
            new_id, n = f"{self.prefix}{sid}{n}", n + 1
        self.styles[sid] = new_id  # before the chain: a style that names itself must not loop
        style = copy.deepcopy(source)
        style.set(W + "styleId", new_id)
        for attr in ("default", "customStyle"):
            style.attrib.pop(W + attr, None)
        style.set(W + "customStyle", "1")
        name = style.find(W + "name")
        base_name = name.get(W + "val") if name is not None else sid
        title, n = f"{self.label}·{base_name}", 2
        while title in names:
            title, n = f"{self.label}·{base_name}{n}", n + 1
        if name is None:
            name = el("name")
            style.insert(0, name)
        name.set(W + "val", title)
        for tag in ("aliases", "link", "rsid", "autoRedefine", "locked"):
            for node in style.findall(W + tag):
                style.remove(node)
        based = style.find(W + "basedOn")
        if based is not None:
            mapped = self.style(based.get(W + "val"))
            if mapped:
                based.set(W + "val", mapped)
            else:
                style.remove(based)
                based = None
        following = style.find(W + "next")
        if following is not None:
            mapped = self.style(following.get(W + "val")) if following.get(W + "val") != sid else new_id
            if mapped:
                following.set(W + "val", mapped)
            else:
                style.remove(following)
        for numbering in list(style.iter(W + "numPr")):
            numbering.getparent().remove(numbering)
        fix_units(style)
        if based is None and style.get(W + "type") in ("paragraph", "character", "table"):
            self._fold_defaults(style)
        _resolve_fonts(style, self.theme)
        _sort(style, _STYLE_ORDER)
        self.target.styles.element.append(style)
        return new_id

    def _fold_defaults(self, style: etree._Element) -> None:
        """The source's document defaults written into a root style, so the target's defaults do not show through."""
        rpr = style.find(W + "rPr")
        if rpr is None:
            rpr = el("rPr")
            style.append(rpr)
        if self._default_rpr is not None:
            have = {c.tag for c in rpr}
            for child in self._default_rpr:
                if child.tag not in have:
                    rpr.append(copy.deepcopy(child))
        if rpr.find(W + "sz") is None:  # nothing anywhere: Word shows 10 pt
            rpr.append(el("sz", val=20))
            rpr.append(el("szCs", val=20))
        _sort(rpr, _RPR_ORDER)
        if style.get(W + "type") == "paragraph":
            ppr = style.find(W + "pPr")
            if ppr is None:
                ppr = el("pPr")
                style.append(ppr)
            have = {c.tag for c in ppr}
            if self._default_ppr is not None:
                for child in self._default_ppr:
                    if child.tag not in have:
                        ppr.append(copy.deepcopy(child))
            if ppr.find(W + "spacing") is None:  # the schema's defaults, which the target's defaults may change
                ppr.append(el("spacing", before=0, after=0, line=240, lineRule="auto"))
            _sort(ppr, _PPR_ORDER)

    def default_paragraph_style(self) -> Optional[str]:
        default = next((sid for sid, s in self._source_styles.items()
                        if s.get(W + "type") == "paragraph" and s.get(W + "default") in ("1", "true", "on")), None)
        return self.style(default)

    # parts
    def _copy_part(self, part: Part) -> Part:
        key = str(part.partname)
        if key in self.parts:
            return self.parts[key]
        package = self.target.part.package
        base, ext = key.rsplit("/", 1)[0], part.partname.ext
        new = Part(package.next_partname(f"{base}/{self.prefix.lower()}%d.{ext}"), part.content_type, part.blob, package)
        self.parts[key] = new
        for rid, rel in part.rels.items():  # the same ids: the part's own XML refers to them
            if rel.is_external:
                new.rels.add_relationship(rel.reltype, rel.target_ref, rid, is_external=True)
            else:
                new.rels.add_relationship(rel.reltype, self._copy_part(rel.target_part), rid)
        return new

    def _relink(self, node: etree._Element) -> None:
        rels = self.source.part.rels
        mapped: dict[str, str] = {}
        for element in node.iter():
            for attr, value in list(element.attrib.items()):
                if not attr.startswith(f"{{{R_NS}}}") or value not in rels:
                    continue
                if value not in mapped:
                    rel = rels[value]
                    if rel.is_external:
                        mapped[value] = self.target.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                    elif rel.reltype in (RT.FOOTNOTES, RT.ENDNOTES, RT.COMMENTS, RT.HEADER, RT.FOOTER):
                        mapped[value] = ""
                    else:
                        mapped[value] = self.target.part.relate_to(self._copy_part(rel.target_part), rel.reltype)
                if mapped[value]:
                    element.set(attr, mapped[value])
                else:
                    del element.attrib[attr]

    # elements
    def copy(self, elements: list[etree._Element], *, strip: bool = False) -> list[etree._Element]:
        """Copies of ``elements`` for the target; a section break inside them goes. ``strip``: the template's instructions are taken out (strip_instructions), the removed text in ``removed``."""
        default = self.default_paragraph_style()
        out = []
        for element in elements:
            node = copy.deepcopy(element)
            self._clean(node)
            if strip:
                self.removed += strip_instructions(node)
            fix_units(node)
            for p in ([node] if node.tag == W + "p" else []) + list(node.iter(W + "p"))[1 if node.tag == W + "p" else 0:]:
                self._paragraph(p, default)
            for ref in node.iter(W + "rStyle"):
                mapped = self.style(ref.get(W + "val"))
                if mapped:
                    ref.set(W + "val", mapped)
                else:
                    ref.getparent().remove(ref)
            for ref in node.iter(W + "tblStyle"):
                mapped = self.style(ref.get(W + "val"))
                if mapped:
                    ref.set(W + "val", mapped)
                else:
                    ref.getparent().remove(ref)
            _resolve_fonts(node, self.theme)
            self._relink(node)
            self._unique_ids(node)
            out.append(node)
        return out

    def _paragraph(self, p: etree._Element, default: Optional[str]) -> None:
        ppr = p.find(W + "pPr")
        if ppr is None:
            ppr = el("pPr")
            p.insert(0, ppr)
        ref = ppr.find(W + "pStyle")
        mapped = self.style(ref.get(W + "val")) if ref is not None else default
        if ref is None and mapped:
            ref = el("pStyle")
            ppr.insert(0, ref)
        if mapped:
            ref.set(W + "val", mapped)
        elif ref is not None:
            ppr.remove(ref)
        sect = ppr.find(W + "sectPr")
        if sect is not None:
            ppr.remove(sect)
        for numbering in ppr.findall(W + "numPr"):
            ppr.remove(numbering)
            self.dropped.append("自动编号")
        for change in ppr.findall(W + "pPrChange"):
            ppr.remove(change)

    def _clean(self, node: etree._Element) -> None:
        for tag in _DROPPED:
            for mark in list(node.iter(W + tag)):
                mark.getparent().remove(mark)
        for tag in ("commentReference", "footnoteReference", "endnoteReference"):
            for mark in list(node.iter(W + tag)):
                run = mark.getparent()
                if tag != "commentReference":
                    self.dropped.append("脚注")
                if run.getparent() is not None:
                    run.getparent().remove(run)
        for element in node.iter():
            for attr in (W14 + "paraId", W14 + "textId"):
                element.attrib.pop(attr, None)

    def _unique_ids(self, node: etree._Element) -> None:
        for drawing in node.iter(WP + "docPr"):
            drawing.set("id", str(self._next_drawing_id))
            self._next_drawing_id += 1
        renamed: dict[str, str] = {}
        for shape in node.iter():
            if shape.tag.startswith(V) and shape.get("id"):
                self._shape_serial += 1
                renamed[shape.get("id")] = f"{shape.get('id')}_{self.prefix.lower()}{self._shape_serial}"
                shape.set("id", renamed[shape.get("id")])
        for ole in node.iter(O + "OLEObject"):
            if ole.get("ShapeID") in renamed:
                ole.set("ShapeID", renamed[ole.get("ShapeID")])


def apply_setup(sect: etree._Element, setup: Optional[etree._Element], tags=_SECT_SETUP + ("type",)) -> None:
    """Give a section of the copy the page set-up of the source's section: for the cover everything (size, margins,
    columns, alignment, grid, and the type, so a continuous break stays continuous); for the declaration only the
    grid (``tags``), which sets its line and character pitch, and the margins of the profile stay."""
    if setup is None:
        return
    for tag in tags:
        wanted = setup.find(W + tag)
        if wanted is None:
            continue
        for old in sect.findall(W + tag):
            sect.remove(old)
        sect.append(copy.deepcopy(wanted))
    order = ["footnotePr", "endnotePr", "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType",
             "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid",
             "printerSettings", "sectPrChange"]
    refs = [c for c in sect if etree.QName(c).localname in ("headerReference", "footerReference")]
    for ref in refs:
        sect.remove(ref)
    _sort(sect, order)
    for ref in reversed(refs):
        sect.insert(0, ref)


# -- what goes into the thesis and into the file of its own --------------------------------------------------------------

def page_count(elements: list[etree._Element]) -> int:
    """How many pages ``elements`` fill, as far as the file says without a rendering: one, plus every page break in
    it (a page-break character, a paragraph that starts a page, a section break of the type next page)."""
    breaks = 0
    for element in elements:
        breaks += sum(1 for br in element.iter(W + "br") if br.get(W + "type") == "page")
        breaks += sum(1 for flag in element.iter(W + "pageBreakBefore") if is_on(flag))
        breaks += sum(1 for sect in element.iter(W + "sectPr")
                      if (sect.find(W + "type") is None or sect.find(W + "type").get(W + "val") == "nextPage"))
    return 1 + breaks


@dataclass
class Pages:
    """What the thesis gets of the cover and the declaration: always a blank page for each (the program never
    writes either), and, when the draft or the school's template has them, a file of its own that holds them
    (write_front_file). ``own_declaration``: the user's own wording is in the profile and goes into the thesis, so no
    blank page is left for it."""
    cover: Optional[tuple[str, "FrontMatter"]] = None  # (初稿 or 模板, where its cover is)
    declaration: Optional[tuple[str, "FrontMatter"]] = None  # the same for the declaration
    own_declaration: bool = False
    declaration_pages: int = 1  # pages the blank declaration takes; counted from the source when there is one
    notes: list[tuple[str, str]] = field(default_factory=list)  # (kind, message) for the warnings of the build

    @property
    def has_file(self) -> bool:
        return self.cover is not None or self.declaration is not None

    @property
    def blank_declaration(self) -> bool:
        return not self.own_declaration


def prepare(*, template: Optional[Path], draft: Optional[Path], own_declaration: bool = False) -> Pages:
    """Find the cover and the declaration: the draft's own when it has them (the user's details are already on
    them), otherwise the template's; nothing when neither has them. Nothing is copied into the thesis here.

    ``own_declaration``: the profile has the user's own declaration wording (no placeholder left), which the user
    wrote in on purpose; it goes into the thesis, and neither the draft's nor the template's declaration is taken."""
    pages = Pages(own_declaration=own_declaration)
    sources = []
    if draft is not None:
        sources.append(("初稿", locate(draft, draft=True)))
    if template is not None:
        sources.append(("模板", locate(template, draft=False)))
    pages.cover = next(((label, f) for label, f in sources if f.cover), None)
    if pages.cover is None and template is not None:
        pages.notes.append(("cover", f"模板 {template.name} 里没有找到封面（「摘要」之前没有内容），封面要另做"))
    if not own_declaration:
        pages.declaration = next(((label, f) for label, f in sources if f.declaration), None)
    if pages.declaration is not None:
        pages.declaration_pages = page_count(pages.declaration[1].declaration)
    return pages


@dataclass
class BlankPages:
    """What the thesis was written with in place of the school's cover and declaration (the document variable BLANK_VAR):
    blank pages, or the pages themselves, put into the thesis. What check reminds of."""
    cover: bool = True  # a blank page where the cover goes
    declaration: int = 0  # pages (blank, or the school's own); 0: the declaration is in the thesis (the user's own wording)
    at: str = "back"  # "front": right after the cover; "back": the last pages
    counted: bool = False  # the number of declaration pages was read from the draft or the template
    file: Optional[str] = None  # the file of its own that holds the cover or the declaration
    holds: list[str] = field(default_factory=list)  # "cover", "declaration": what the file holds
    merged: list[int] = field(default_factory=list)  # 1-based sections of the thesis that hold the school's own pages
    merged_back: int = 0  # the one of them that is the declaration at the back (it has a header and a page number)
    source: str = ""  # 初稿 or 模板: where the pages put into the thesis come from
    source_name: str = ""  # the file
    declaration_blank: bool = False  # the school's declaration is not in the thesis: its pages are blank (or in a file)
    toc_entry: str = ""  # the line of the contents for the declaration page, made by a TC field on the declaration (placed pages)

    @property
    def placed(self) -> list[str]:
        """What of the cover and the declaration is in the thesis: ``cover`` and/or ``declaration``."""
        if not self.merged:
            return []
        return ["cover"] + (["declaration"] if self.declaration and not self.declaration_blank else [])

    def declaration_section(self) -> int:
        """The 1-based number of the section of the blank declaration page: right after the school's own pages."""
        return (max(self.merged) + 1) if self.merged else 2

    def message(self) -> str:
        placed = self.placed
        if placed:
            return self._placed_message(placed)
        first = ["论文第 1 页是封面空白页"] if self.cover else []
        if self.declaration:
            n = self.declaration
            if self.at == "front":
                where = "第 2 页" if n == 1 else f"第 2～{1 + n} 页"
            else:
                where = "最后一页" if n == 1 else f"最后 {n} 页"
            first.append(f"{where}是声明页空白页")
        text = "，".join(first)
        if self.declaration:
            text += "（声明页的页数按模板或初稿里的留）" if self.counted else "（声明页按 1 页留，学校的声明不止一页的话，请自己加页）"
        if self.file is None:
            return text + "。请用学校的封面和声明页替换这几张空白页" + self._toc_note()
        have = "、".join({"cover": "封面", "declaration": "声明页"}[h] for h in self.holds)
        text += f"。打印时把 {self.file} 里的{have}放进对应的空白页，或者导出 PDF 后替换"
        left = [n for n, held, wanted in (("封面", "cover" in self.holds, self.cover),
                                          ("声明页", "declaration" in self.holds, bool(self.declaration)))
                if wanted and not held]
        if left:
            text += f"；{'、'.join(left)}不在这个文件里，请用学校的替换对应的空白页"
        return text + self._toc_note()

    def _placed_message(self, placed: list[str]) -> str:
        names = "和".join({"cover": "封面", "declaration": "声明页"}[h] for h in placed)
        where = "（初稿自己的）" if self.source == "初稿" else (f"（来自模板 {self.source_name}）" if self.source_name else "")
        text = f"{names}已经在论文里了{where}，格式和原文件一样。请在 WPS 里填上自己的信息"
        text += "；封面和紧跟封面的声明页没有页眉、不编页码" if self.at == "front" else "；封面没有页眉、不编页码"
        if "declaration" not in placed and self.declaration:
            n = self.declaration
            where2 = ("第 2 页" if n == 1 else f"第 2～{1 + n} 页") if self.at == "front" else ("最后一页" if n == 1 else f"最后 {n} 页")
            text += f"。{where2}是声明页空白页"
            if self.file is not None:
                text += (f"，声明页在 {self.file} 里：它和封面不在同一个文件里，两个文件的默认设置不一样，合不进论文。"
                         "把声明页放进初稿，或者只给模板，就能合成一份；要用这个文件的话，打印时放进空白页，或者导出 PDF 后替换")
            else:
                text += "，请用学校的声明页替换"
        return text + self._toc_note()

    def _toc_note(self) -> str:
        """The contents is made without the school's pages and the blank ones. How to update it is said once, at the end of
        the build output and in the check report (``contents.update_note``); this is only what those pages change."""
        if not self.declaration:
            return ""
        if self.toc_entry and "declaration" in self.placed:
            return (f"。封面不进目录；声明页在目录里有一项「{self.toc_entry}」，更新目录时由声明页里的目录项域自动生成"
                    "（WPS 不认这个域的话，目录里只会少这一项，请在最后一次更新目录之后自己加上，再更新目录会把它冲掉）")
        return ("。这些页不进目录，学校的目录里要列出声明页的话，请在最后一次更新目录之后，自己在目录里加上这一条"
                "（再更新目录会把它冲掉）；声明页要加页的话，先加好页再更新目录")


def apply_layout(target, source) -> None:
    """The document-wide settings the cover of ``source`` was laid out with: the compatibility options (underline the
    blanks at the end of a line, balance half- and full-width characters, …), the punctuation compression, the
    default tab stop, and the fonts it names (with their substitution data). The compatibility mode itself stays the
    copy's, which the rest of the layout relies on."""
    if source is None:
        return
    src, dst = source.settings.element, target.settings.element
    src_compat, dst_compat = src.find(W + "compat"), dst.find(W + "compat")
    if src_compat is not None:
        if dst_compat is None:
            dst_compat = el("compat")
            dst.append(dst_compat)
        have = {c.tag for c in dst_compat}
        first_setting = dst_compat.find(W + "compatSetting")
        for flag in src_compat:
            if flag.tag == W + "compatSetting" or flag.tag in have:
                continue
            if first_setting is not None:
                first_setting.addprevious(copy.deepcopy(flag))
            else:
                dst_compat.append(copy.deepcopy(flag))
    for tag in ("defaultTabStop", "characterSpacingControl"):
        wanted, here = src.find(W + tag), dst.find(W + tag)
        if wanted is not None and here is not None:
            here.set(W + "val", wanted.get(W + "val"))
    _merge_fonts(target, source)


def _font_table(doc):
    try:
        return doc.part.part_related_by(RT.FONT_TABLE)
    except KeyError:
        return None


def _merge_fonts(target, source) -> None:
    src_part, dst_part = _font_table(source), _font_table(target)
    if src_part is None or dst_part is None:
        return
    src_root = src_part.element if hasattr(src_part, "element") else etree.fromstring(src_part.blob)
    dst_root = dst_part.element if hasattr(dst_part, "element") else etree.fromstring(dst_part.blob)
    have = {f.get(W + "name") for f in dst_root.findall(W + "font")}
    for font in src_root.findall(W + "font"):
        if font.get(W + "name") not in have:
            keep = copy.deepcopy(font)
            for embedded in [c for c in keep if etree.QName(c).localname.startswith("embed")]:
                keep.remove(embedded)  # embedded font data refers to parts of the other file
            dst_root.append(keep)
    if not hasattr(dst_part, "element"):
        dst_part._blob = etree.tostring(dst_root, xml_declaration=True, encoding="UTF-8", standalone=True)




#: the document variables that tell check where the cover and the declaration are: the file of its own, and the
#: blank pages the thesis was written with (JSON of BlankPages)
FRONT_FILE_VAR = "paiban-gou-front-file"
BLANK_VAR = "paiban-gou-blank-pages"


def _stripped(label: str, elements: list[etree._Element]) -> list[str]:
    removed: list[str] = []
    if label == "模板":
        for element in elements:
            removed += strip_instructions(element)
    return removed


def _plain_section(sect: Optional[etree._Element]) -> Optional[etree._Element]:
    """A copy of ``sect`` that starts on a new page (a continuous break would put the declaration under the cover)."""
    if sect is None:
        return None
    new = copy.deepcopy(sect)
    kind = new.find(W + "type")
    if kind is not None and kind.get(W + "val") != "nextPage":
        new.remove(kind)
    return new


def _end_cover_section(kept: list[etree._Element], setup: Optional[etree._Element]) -> None:
    """Make the cover end in a section break (``setup``: the section it was in), unless it already does."""
    if not kept or any(_sect_of(k) is not None for k in kept[-1:]):
        return
    tail = kept[-1]
    if tail.tag != W + "p":
        tail = el("p")
        kept.append(tail)
    ppr = tail.find(W + "pPr")
    if ppr is None:
        ppr = el("pPr")
        tail.insert(0, ppr)
    section = copy.deepcopy(setup) if setup is not None else el("sectPr")
    kind = section.find(W + "type")
    if kind is not None:
        section.remove(kind)
    ppr.append(section)


def write_front_file(pages: Pages, output: Path) -> tuple[list[str], list[str], list[str]]:
    """Write the cover and the declaration that the draft or the template has to ``output``: a copy of the file
    they are in, cut down to those pages (the cover, then the declaration on a page of its own), so the whole of
    its layout (default font size, styles, character grid, compatibility options, headers and footers) is the
    original's. A template's instructions are taken out, a draft's cover is left as it is. A declaration from the
    other file (the draft has the cover, the template the declaration) is copied in after the cover. Returns
    ``(the instructions taken out, what the file holds, what could not come along)``."""
    base_label, base = pages.cover if pages.cover is not None else pages.declaration
    has_cover = pages.cover is not None
    declaration = pages.declaration
    own = declaration is not None and declaration[1] is base  # the declaration is in the file the cover is in
    doc = open_docx(base.source)
    body = doc.element.body
    blocks = [c for c in body if c.tag in (W + "p", W + "tbl", W + "sdt")]
    removed: list[str] = []
    dropped: list[str] = []
    holds = ["cover"] if has_cover else []
    if has_cover and own and base.declaration_follows_cover:  # one stretch of pages, as in the source (WUST)
        end = base.declaration_range[1]
        kept = _trim(_region(blocks, _Start(0), end))
        last = end.index if end.inside else end.index - 1  # the source block the pages end in
        governing = next((s for b in blocks[max(0, last):] if (s := _sect_of(b)) is not None), body.find(W + "sectPr"))
        final = copy.deepcopy(governing) if governing is not None else None
        removed += _stripped(base_label, kept)
        holds.append("declaration")
        after = []
    else:
        kept = _trim(_region(blocks, _Start(0), base.cover_end)) if has_cover else []
        removed += _stripped(base_label, kept)
        after: list[etree._Element] = []  # the declaration, when there is one
        if own:
            after = _trim(_region(blocks, *base.declaration_range))
            removed += _stripped(base_label, after)
            final = _plain_section(base.declaration_setup) if has_cover else copy.deepcopy(base.declaration_setup)
        elif declaration is not None:  # from the other file
            other_label, other = declaration
            copier = Copier(doc, other.doc, other_label)
            after = copier.copy(other.declaration, strip=other_label == "模板")
            removed += copier.removed
            dropped = list(dict.fromkeys(copier.dropped))
            final = _plain_section(base.cover_setup)
            if final is not None:
                apply_setup(final, other.declaration_setup, tags=("docGrid",))
            apply_layout(doc, other.doc)
        else:
            final = copy.deepcopy(base.cover_setup)
        if after:
            holds.append("declaration")
            if has_cover:
                _end_cover_section(kept, base.cover_setup)
            kept += after
    tail = kept[-1] if kept else None
    if tail is not None and not after and _sect_of(tail) is not None:  # its section break would end an empty last section
        tail.find(W + "pPr").remove(_sect_of(tail))
    for child in list(body):
        body.remove(child)
    for element in kept:
        body.append(element)
    if final is not None:
        body.append(final)
    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output))
    return removed, holds, dropped


def mark_front(doc, blank: BlankPages) -> None:
    """Record in the thesis (document variables, invisible) the file the cover and the declaration went to and the
    blank pages that wait for them."""
    settings = doc.settings.element
    old = settings.find(W + "docVars")
    if old is not None:
        settings.remove(old)
    variables = el("docVars", el("docVar", name=BLANK_VAR, val=json.dumps(asdict(blank), ensure_ascii=False)))
    if blank.file:
        variables.insert(0, el("docVar", name=FRONT_FILE_VAR, val=blank.file))
    anchor = settings.find(W + "compat")
    if anchor is not None:
        anchor.addnext(variables)
    else:
        settings.append(variables)


def blank_pages_of(doc) -> Optional[BlankPages]:
    """The blank pages the thesis was written with (mark_front), or None for a file that did not come from build."""
    var = doc.settings.element.find(f'{W}docVars/{W}docVar[@{W}name="{BLANK_VAR}"]')
    if var is None:
        return None
    try:
        return BlankPages(**json.loads(var.get(W + "val")))
    except (ValueError, TypeError):
        return None


def front_file_of(doc) -> Optional[str]:
    """The name of the file the cover and the declaration of this thesis went to (mark_front), or None."""
    var = doc.settings.element.find(f'{W}docVars/{W}docVar[@{W}name="{FRONT_FILE_VAR}"]')
    return var.get(W + "val") if var is not None else None


def front_file_name(output: Path) -> Path:
    """Where the file of the cover and the declaration of the thesis ``output`` goes: 论文_排版.docx -> 论文_排版_封面和声明.docx."""
    return output.with_name(f"{output.stem}_封面和声明{output.suffix}")


def finish_front(pages: Pages, doc, output: Path, warnings: list, reminders: list, *,
                 declaration_in_front: bool, job=None, blocked: Optional[str] = None) -> Optional[Path]:
    """Write the file of its own for the cover and the declaration (when they cannot go into the thesis) and say so in
    ``warnings``; note the blank pages in ``doc`` and in ``reminders`` (what the user does next, not a problem); returns
    the file or None. Call before the thesis is saved (the note goes into its settings).

    ``job`` (build.base_file.BaseJob): the cover, and the declaration when it is in the same file, are put into the file
    they are in once the thesis is saved; a declaration from another file (default settings of its own: it does not fit
    the cover's file) goes to a file of its own, and the thesis keeps a blank page for it. The messages about the pages
    that went in come after that (``placed_notes``). ``blocked``: why the cover could not go there (``plan_base``); the
    cover and the declaration go to a file of their own and the thesis has blank pages, as it does when there is no job."""
    from paiban_gou.errors import refuse_overwrite
    from paiban_gou.report import BuildWarning

    path = None
    blank = BlankPages(declaration=pages.declaration_pages if pages.blank_declaration else 0,
                       at="front" if declaration_in_front else "back",
                       counted=pages.declaration is not None,
                       declaration_blank=job is not None and not job.fill_declaration)
    to_file = pages
    if job is not None:
        to_file = Pages(declaration=pages.declaration) if pages.declaration is not None and not job.fill_declaration else Pages()
    if to_file.has_file:
        from paiban_gou.backup import make_backup, work_folder

        label, found = to_file.cover if to_file.cover is not None else to_file.declaration
        path = front_file_name(output)
        refuse_overwrite(path, found.source)
        backup = make_backup(path, work_folder(output)) if path.is_file() else None  # the user may have filled it in
        removed, holds, dropped = write_front_file(to_file, path)
        blank.file, blank.holds = path.name, holds
        where = {"初稿": "初稿自己的"}.get(label, f"模板 {found.source.name} 里的")
        names = "和".join({"cover": "封面", "declaration": "声明页"}[h] for h in holds)
        message = f"{names}用的是{where}，原样放进单独的文件 {path.name}（在原文件的副本上只留这几页，格式和原文件一样）"
        if label == "模板":
            message += "，请在 WPS 里填上自己的信息"
        if job is not None:
            message += ("。它和封面不在同一个文件里，两个文件的默认设置不一样，合不进论文，论文里留了声明页空白页；"
                        "把声明页放进初稿，或者只给模板，就能合成一份")
        elif blocked:
            message += f"。没能放进论文：{blocked}"
        elif pages.cover is not None and pages.declaration is not None and pages.cover[0] != pages.declaration[0]:
            message += (f"。声明页是从{pages.declaration[0]}里搬进这个文件的，不是来自封面所在的文件，"
                        "排版可能和原文件有出入，请对照原文件核对")
        if removed:
            message += "。已删掉模板的说明文字：" + "、".join(dict.fromkeys(removed))
        if dropped:
            message += f"。声明页里有{'、'.join(dropped)}，没有搬过来"
        if backup is not None:
            message += f"。原来的 {path.name} 已备份到 {backup.parent.name}/{backup.name}，里面填过的信息请从备份里抄回来"
        warnings.append(BuildWarning("cover", message))
    mark_front(doc, blank)
    if job is None:
        reminders.append(blank.message())
    return path


def placed_notes(pages: Pages, job, result, output_blank: BlankPages) -> tuple[list, list[str]]:
    """The warnings and reminders for a cover (and declaration) that went into the thesis (build.base_file.BaseResult)."""
    from paiban_gou.report import BuildWarning

    names = "和".join(["封面"] + (["声明页"] if result.declaration_filled else []))
    where = "初稿自己的" if job.label == "初稿" else f"模板 {job.source.name} 里的"
    message = (f"{names}用的是{where}，原样放进了论文（论文以这个文件为底稿，文件的默认设置、封面和声明页那几节都没有动，"
               "所以每行字数、下划线、右栏和原文件一样）")
    if job.label == "模板":
        message += "，请在 WPS 里填上自己的信息"
    if result.removed:
        message += "。已删掉模板的说明文字：" + "、".join(dict.fromkeys(result.removed))
    if job.toc_entry:
        message += f"。声明页第一段开头放了一个看不见的目录项域（TC「{job.toc_entry}」），目录里声明页那一项由它生成，段落的文字和格式没有动"
    if result.moved:
        used = [m for m in result.moved if not m["how"][0].startswith("封面没有用到")]
        kept = [m for m in result.moved if m["how"][0].startswith("封面没有用到")]
        if used:
            message += ("。文件里的" + "、".join(f"「{m['name']}」" for m in used) +
                        "样式，封面或声明页用着，论文的标题和目录要用同名的内置样式，所以它改名成「模板·…」，格式不变，封面里的引用跟着改了")
        if kept:
            message += ("。文件里的" + "、".join(f"「{m['name']}」" for m in kept) +
                        "样式，别的样式以它为基础，论文要用这个内置名字，所以它改名成「模板·…」，格式不变")
    levels = [o["name"] for o in result.outline_removed if not o["name"].startswith("模板·")]
    if levels:
        message += ("。封面或声明页用的样式" + "、".join(f"「{n}」" for n in levels) +
                    "带大纲级别，去掉了，免得这几页进目录")
    return [BuildWarning("cover", message)], [output_blank.message()]
