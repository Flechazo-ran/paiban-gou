"""Effective formatting of a paragraph and of its runs (spec section 8).

Resolution order, lowest priority first: ``docDefaults``, the table style (for text in a table), the paragraph
style chain (``basedOn``, base first), for a run the character style chain, then the direct formatting.
Every attribute is merged on its own, so a style that sets only the size does not hide the font of the style
below it.

What is not resolved is said so (``unresolved``) and never guessed:

* a size that no level sets (Word falls back to 10 pt, which was not confirmed in the standard's text);
* a toggle property (bold, italic, strike) set "on" by two of the style types ``docDefaults``, table style,
  paragraph style, character style. ECMA-376 17.7.3 XORs the levels; the details were not confirmed, so the
  answer is "unresolved". Along one ``basedOn`` chain the nearest style wins; direct formatting is absolute;
* the conditional formatting of a table style (``w:tblStylePr``): only the properties it sets, and only where
  no paragraph style, character style or direct formatting sets them again;
* an indent that comes from a numbering level, spacing counted in lines, a ``basedOn`` loop;
* a theme font the theme part does not name. The East Asian theme font is the ``ea`` typeface of the theme if
  it has one, else the ``<a:font script=...>`` of the run's ``w:lang`` East Asian language; without a language
  and without an ``ea`` typeface there is no answer.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Optional

from docx.document import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from lxml import etree

from thesis_format.analyze.docx_reader import W, is_on, paragraph_style_id

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_FIRST = ("firstLine", "firstLineChars", "hanging", "hangingChars")
_SLOTS = (("ascii", "asciiTheme"), ("hAnsi", "hAnsiTheme"), ("eastAsia", "eastAsiaTheme"), ("cs", "cstheme"))
_SCRIPTS = {"zh-CN": "Hans", "zh-SG": "Hans", "zh-TW": "Hant", "zh-HK": "Hant", "ja-JP": "Jpan", "ko-KR": "Hang"}
_TOGGLES = (("b", "bold"), ("i", "italic"), ("strike", "strike"))
#: what a conditional table style can set -> the property that becomes unresolved
_RUN_CONDITIONAL = {"rFonts": "font", "sz": "size", "b": "bold", "i": "italic", "strike": "strike", "u": "underline",
                    "color": "color", "highlight": "highlight", "shd": "shading", "vertAlign": "superscript"}
_PARA_CONDITIONAL = {"jc": ("align",), "spacing": ("line", "before", "after"), "ind": ("indent",),
                     "pBdr": ("border",), "tabs": ("tabs",)}
Edge = tuple[str, int]  # (w:val, w:sz in 1/8 pt) of one border


@dataclass
class ParaFormat:
    align: str = "left"  # left | center | right | both | distribute
    line_rule: str = "auto"  # auto | exact | atLeast
    line: int = 240  # 240ths of a line for auto, twips for exact and atLeast
    before_pt: float = 0.0
    after_pt: float = 0.0
    first_chars: Optional[float] = None  # first-line indent in characters, negative for a hanging indent
    first_pt: Optional[float] = None  # the same in points
    left_chars: Optional[float] = None
    left_pt: Optional[float] = None
    border_bottom: Optional[Edge] = None
    tabs: dict = field(default_factory=dict)  # position in twips -> "left" | "center" | "right" ...
    unresolved: set = field(default_factory=set)


@dataclass
class RunFormat:
    ascii: Optional[str] = None
    hansi: Optional[str] = None
    east_asia: Optional[str] = None
    size_pt: Optional[float] = None  # None: no level sets a size
    bold: Optional[bool] = False  # None: unresolved
    italic: Optional[bool] = False
    strike: Optional[bool] = False
    superscript: bool = False
    underline: bool = False
    color: Optional[str] = None  # the w:val of w:color ("auto" when only a theme colour is given), None when not set
    highlight: bool = False
    shaded: bool = False
    char_style: Optional[str] = None
    unresolved: set = field(default_factory=set)


def parse_theme(blob: bytes) -> dict[str, str]:
    """Theme fonts by the names ``w:asciiTheme`` uses ("minorHAnsi", "minorEastAsia"…); script fonts as "minor:Hans"."""
    root = etree.fromstring(blob, etree.XMLParser(resolve_entities=False, no_network=True))
    fonts: dict[str, str] = {}
    for tag, prefix in (("majorFont", "major"), ("minorFont", "minor")):
        scheme = root.find(f".//{A}{tag}")
        if scheme is None:
            continue
        for child, names in (("latin", ("Ascii", "HAnsi")), ("ea", ("EastAsia",)), ("cs", ("Bidi",))):
            face = scheme.find(A + child)
            if face is not None:
                for name in names:
                    fonts[prefix + name] = face.get("typeface", "")
        for font in scheme.findall(A + "font"):
            fonts[f"{prefix}:{font.get('script')}"] = font.get("typeface", "")
    return fonts


def _doc_theme(doc: Document) -> dict[str, str]:
    for rel in doc.part.rels.values():
        if rel.reltype == RT.THEME and not rel.is_external:
            return parse_theme(rel.target_part.blob)
    return {}


def _int(value: Optional[str]) -> Optional[int]:
    try:
        return int(value) if value is not None else None
    except ValueError:
        return None


def _merge_ppr(props: dict, ppr: Optional[etree._Element]) -> None:
    if ppr is None:
        return
    jc = ppr.find(W + "jc")
    if jc is not None:
        props["jc"] = jc.get(W + "val")
    spacing = ppr.find(W + "spacing")
    if spacing is not None:
        for name in ("before", "after", "line", "lineRule", "beforeLines", "afterLines",
                     "beforeAutospacing", "afterAutospacing"):
            if spacing.get(W + name) is not None:
                props["sp." + name] = spacing.get(W + name)
    ind = ppr.find(W + "ind")
    if ind is not None:
        if any(ind.get(W + name) is not None for name in _FIRST):
            for name in _FIRST:  # a first-line indent and a hanging indent replace each other
                props.pop("ind." + name, None)
        for name in _FIRST + ("left", "leftChars", "start", "startChars"):
            if ind.get(W + name) is not None:
                props["ind." + {"start": "left", "startChars": "leftChars"}.get(name, name)] = ind.get(W + name)
    num = ppr.find(f"{W}numPr/{W}numId")
    if num is not None:
        props["numId"] = num.get(W + "val")
    bottom = ppr.find(f"{W}pBdr/{W}bottom")
    if bottom is not None:
        props["bdr.bottom"] = (bottom.get(W + "val", "nil"), _int(bottom.get(W + "sz")) or 0)
    tabs = props.setdefault("tabs", {})
    for tab in ppr.findall(f"{W}tabs/{W}tab"):
        pos = _int(tab.get(W + "pos"))
        if pos is None:
            continue
        if tab.get(W + "val") == "clear":
            tabs.pop(pos, None)
        else:
            tabs[pos] = tab.get(W + "val", "left")


def _merge_rpr(slots: dict, props: dict, rpr: Optional[etree._Element]) -> None:
    """Everything but the toggle properties (those are decided level by level, see ``_toggle``)."""
    if rpr is None:
        return
    fonts = rpr.find(W + "rFonts")
    if fonts is not None:
        for slot, theme_attr in _SLOTS:
            if fonts.get(W + theme_attr):  # a theme name beats the explicit name in the same element
                slots[slot] = ("theme", fonts.get(W + theme_attr))
            elif fonts.get(W + slot) is not None:
                slots[slot] = ("font", fonts.get(W + slot))
    size = rpr.find(W + "sz")
    if size is not None and _int(size.get(W + "val")) is not None:
        props["sz"] = _int(size.get(W + "val"))
    for tag, key in (("vertAlign", "vertAlign"),):
        if rpr.find(W + tag) is not None:
            props[key] = rpr.find(W + tag).get(W + "val")
    lang = rpr.find(W + "lang")
    if lang is not None and lang.get(W + "eastAsia"):
        props["lang"] = lang.get(W + "eastAsia")
    underline = rpr.find(W + "u")
    if underline is not None:
        props["u"] = underline.get(W + "val", "single") != "none"
    color = rpr.find(W + "color")
    if color is not None:
        props["color"] = color.get(W + "val") or "auto"
    highlight = rpr.find(W + "highlight")
    if highlight is not None:
        props["highlight"] = highlight.get(W + "val", "yellow") != "none"
    shading = rpr.find(W + "shd")
    if shading is not None:
        props["shd"] = shading.get(W + "val") != "nil" and (shading.get(W + "fill") or "auto").lower() not in ("auto", "ffffff")


def _nearest(rprs: list, tag: str) -> Optional[bool]:
    """The value of a toggle property at the nearest level of one style chain (``rprs`` is base first)."""
    for rpr in reversed(rprs):
        if rpr is not None and rpr.find(W + tag) is not None:
            return is_on(rpr.find(W + tag))
    return None


def _toggle(levels: list[list], direct: Optional[etree._Element], tag: str) -> Optional[bool]:
    """A toggle property: direct formatting is absolute; one style level that says so decides; several levels
    that all say "off" are off; any other mix is a real toggle (None, unresolved)."""
    value = _nearest([direct], tag)
    if value is not None:
        return value
    said = [v for v in (_nearest(rprs, tag) for rprs in levels) if v is not None]
    if len(said) <= 1:
        return said[0] if said else False
    return False if set(said) == {False} else None


def _merge_borders(out: dict[str, Edge], node: Optional[etree._Element]) -> None:
    if node is None:
        return
    for edge in node:
        out[etree.QName(edge).localname] = (edge.get(W + "val", "nil"), _int(edge.get(W + "sz")) or 0)


def _tags(node: Optional[etree._Element]) -> set[str]:
    return {etree.QName(c).localname for c in node} if node is not None else set()


class Resolver:
    """Reads the effective format of the paragraphs and runs of one document."""

    def __init__(self, doc: Document, theme: Optional[dict[str, str]] = None):
        root = doc.styles.element
        self._styles = {s.get(W + "styleId"): s for s in root.findall(W + "style")}
        defaults = root.find(W + "docDefaults")
        self._ppr0 = defaults.find(f"{W}pPrDefault/{W}pPr") if defaults is not None else None
        self._rpr0 = defaults.find(f"{W}rPrDefault/{W}rPr") if defaults is not None else None
        self._default_paragraph = next(
            (sid for sid, s in self._styles.items()
             if s.get(W + "type") == "paragraph" and s.get(W + "default") in ("1", "true", "on")), None)
        self._theme = _doc_theme(doc) if theme is None else theme
        self._cyclic: set = set()  # ids of styles whose basedOn chain loops

    def _chain(self, style_id: Optional[str]) -> list[etree._Element]:
        """The style and the styles it is based on, base first."""
        found: list[etree._Element] = []
        seen: set = set()
        start = style_id
        while style_id and style_id in self._styles:
            if style_id in seen:
                self._cyclic.add(start)
                break
            seen.add(style_id)
            style = self._styles[style_id]
            found.append(style)
            based = style.find(W + "basedOn")
            style_id = based.get(W + "val") if based is not None else None
        return found[::-1]

    def _table_chain(self, node: etree._Element) -> tuple[list[etree._Element], set[str], set[str], bool]:
        """The style chain of the table ``node`` lies in; the pPr and rPr properties its conditional formatting sets;
        whether the chain loops."""
        table = next(node.iterancestors(W + "tbl"), None) if node.tag != W + "tbl" else node
        if table is None:
            return [], set(), set(), False
        style = table.find(f"{W}tblPr/{W}tblStyle")
        style_id = style.get(W + "val") if style is not None else None
        chain = self._chain(style_id)
        ptags: set[str] = set()
        rtags: set[str] = set()
        for s in chain:
            for cond in s.findall(W + "tblStylePr"):
                ptags |= _tags(cond.find(W + "pPr"))
                rtags |= _tags(cond.find(W + "rPr"))
        return chain, ptags, rtags, style_id in self._cyclic

    def paragraph_format(self, p: etree._Element) -> ParaFormat:
        props: dict = {}
        unresolved: set = set()
        _merge_ppr(props, self._ppr0)
        table_chain, ptags, _, table_loops = self._table_chain(p)
        for style in table_chain:
            _merge_ppr(props, style.find(W + "pPr"))
        style_id = paragraph_style_id(p) or self._default_paragraph
        chain = self._chain(style_id)
        if table_loops or style_id in self._cyclic:
            unresolved.add("style_chain")
        above = [s.find(W + "pPr") for s in chain]
        for ppr in above:
            _merge_ppr(props, ppr)
        direct = p.find(W + "pPr")
        _merge_ppr(props, direct)
        above.append(direct)
        for tag, names in _PARA_CONDITIONAL.items():  # a conditional table style that nothing above overrides
            if tag in ptags and not any(ppr is not None and ppr.find(W + tag) is not None for ppr in above):
                unresolved.update(names)
        fmt = ParaFormat(unresolved=unresolved)
        jc = props.get("jc") or "left"
        fmt.align = {"start": "left", "end": "right"}.get(jc, jc)
        fmt.line_rule = props.get("sp.lineRule", "auto")
        if "sp.line" in props:
            line = _int(props["sp.line"])
            if line is None:
                unresolved.add("line")
            else:
                fmt.line = line
        for key, attr in (("before", "before_pt"), ("after", "after_pt")):
            twips = _int(props.get("sp." + key, "0"))
            lines = props.get(f"sp.{key}Lines", "0") not in ("0", None)
            auto = props.get(f"sp.{key}Autospacing", "0").lower() in ("1", "true", "on")
            if twips is None or lines or auto:
                unresolved.add(key)
            else:
                setattr(fmt, attr, twips / 20)
        own_indent = direct is not None and direct.find(W + "ind") is not None
        if props.get("numId") not in (None, "0") and not own_indent:
            unresolved.add("indent")
        else:
            _read_indent(props, fmt)
        fmt.border_bottom = props.get("bdr.bottom")
        fmt.tabs = dict(props.get("tabs", {}))
        return fmt

    def run_format(self, r: etree._Element, p: etree._Element) -> RunFormat:
        slots: dict = {}
        props: dict = {}
        unresolved: set = set()
        table_chain, _, rtags, table_loops = self._table_chain(p)
        style_id = paragraph_style_id(p) or self._default_paragraph
        paragraph = self._chain(style_id)
        char = r.find(f"{W}rPr/{W}rStyle")
        char_id = char.get(W + "val") if char is not None else None
        character = self._chain(char_id)
        if table_loops or style_id in self._cyclic or (char_id is not None and char_id in self._cyclic):
            unresolved.add("style_chain")
        direct = r.find(W + "rPr")
        levels = {"defaults": [self._rpr0], "table": [s.find(W + "rPr") for s in table_chain],
                  "paragraph": [s.find(W + "rPr") for s in paragraph], "character": [s.find(W + "rPr") for s in character]}
        for rprs in levels.values():
            for rpr in rprs:
                _merge_rpr(slots, props, rpr)
        _merge_rpr(slots, props, direct)
        above = levels["paragraph"] + levels["character"] + [direct]
        for tag, name in _RUN_CONDITIONAL.items():  # a conditional table style that nothing above overrides
            if tag in rtags and not any(rpr is not None and rpr.find(W + tag) is not None for rpr in above):
                unresolved.add(name)
        lang = props.get("lang")
        fmt = RunFormat(
            ascii=self._font(slots, "ascii", lang, unresolved), hansi=self._font(slots, "hAnsi", lang, unresolved),
            east_asia=self._font(slots, "eastAsia", lang, unresolved),
            size_pt=props["sz"] / 2 if "sz" in props else None,
            superscript=props.get("vertAlign") == "superscript", underline=props.get("u", False),
            color=props.get("color"), highlight=props.get("highlight", False), shaded=props.get("shd", False),
            char_style=char_id)
        if fmt.size_pt is None:
            unresolved.add("size")
        for tag, name in _TOGGLES:
            value = _toggle(list(levels.values()), direct, tag)
            if value is None:
                unresolved.add(name)
            setattr(fmt, name, None if name in unresolved else value)
        fmt.unresolved = unresolved
        return fmt

    def _font(self, slots: dict, slot: str, lang: Optional[str], unresolved: set) -> Optional[str]:
        if slot not in slots:
            return None
        kind, value = slots[slot]
        if kind == "font":
            return value
        name = self._theme.get(value)
        if name:
            return name
        script = _SCRIPTS.get(lang or "")
        if value.endswith("EastAsia") and script:  # the East Asian theme font is named per script
            name = self._theme.get(f"{value[:5]}:{script}")
            if name:
                return name
        unresolved.add("font")
        return None

    def table_borders(self, tbl: etree._Element) -> tuple[dict[str, Edge], dict[str, Edge], bool]:
        """``(direct, styled, conditional)``: the borders written on the table, the borders its style chain gives it,
        and whether a conditional part of the style may change borders as well."""
        chain, _, _, _ = self._table_chain(tbl)
        direct: dict[str, Edge] = {}
        styled: dict[str, Edge] = {}
        _merge_borders(direct, tbl.find(f"{W}tblPr/{W}tblBorders"))
        for style in chain:
            _merge_borders(styled, style.find(f"{W}tblPr/{W}tblBorders"))
        conditional = any(c.find(f"{W}tblPr/{W}tblBorders") is not None or c.find(f"{W}tcPr/{W}tcBorders") is not None
                          for s in chain for c in s.findall(W + "tblStylePr"))
        return direct, styled, conditional


def _read_indent(props: dict, fmt: ParaFormat) -> None:
    if props.get("ind.firstLineChars") is not None and _int(props["ind.firstLineChars"]) is not None:
        fmt.first_chars = _int(props["ind.firstLineChars"]) / 100
    elif props.get("ind.hangingChars") is not None and _int(props["ind.hangingChars"]) is not None:
        fmt.first_chars = -_int(props["ind.hangingChars"]) / 100
    if _int(props.get("ind.firstLine")) is not None:
        fmt.first_pt = _int(props["ind.firstLine"]) / 20
    elif _int(props.get("ind.hanging")) is not None:
        fmt.first_pt = -_int(props["ind.hanging"]) / 20
    if _int(props.get("ind.leftChars")) is not None:
        fmt.left_chars = _int(props["ind.leftChars"]) / 100
    if _int(props.get("ind.left")) is not None:
        fmt.left_pt = _int(props["ind.left"]) / 20
