"""Replace the style sheet of a Word draft and clear its direct formatting (spec 6.1).

Paragraph: only the style reference (and, for lists, the numbering reference) survives. A list that
the *paragraph style* numbers is written back as a direct ``numPr``, because the style goes away.
Run: only bold, italic, underline, super/subscript, hidden text and a few character styles survive.
What a dropped character style said about bold, italic, underline and super/subscript is written
as direct formatting first, and an explicit "not bold" stays: these are meaning, not decoration.
Styles: the generated style sheet replaces the old one; styles of the draft that the profile does
not define are kept (without theme fonts) but no paragraph refers to them any more.
"""
from __future__ import annotations

import copy
from dataclasses import dataclass, field
from typing import Optional

from docx.document import Document
from lxml import etree

from thesis_format.analyze.docx_reader import W, in_textbox, runs_of
from thesis_format.layout.styles import HYPERLINK_ID, STYLE_IDS, build_styles, style_id as profile_style_id
from thesis_format.layout.xmlutil import el
from thesis_format.profile import Profile

#: character styles that carry meaning, by lower-case name: the generated style that replaces them,
#: or None to keep the draft's own definition
_SEMANTIC_RUN_STYLES: dict[str, Optional[str]] = {
    "hyperlink": HYPERLINK_ID, "footnote reference": STYLE_IDS["footnote_ref"],
    "endnote reference": STYLE_IDS["footnote_ref"], "annotation reference": None, "comment reference": None,
    "strong": None, "emphasis": None,
}
_NOTE_MARKS = (W + "footnoteReference", W + "endnoteReference", W + "footnoteRef", W + "endnoteRef")
_THEME_ATTRS = ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme")
_FALSE = ("0", "false", "off")
_FONT_ATTRS = ("ascii", "hAnsi", "eastAsia", "cs", "hint")
STRIKE_NOTICE = "文字有删除线，已保留（删除线带语义，属于内容），请核对是不是要表达「删除」的意思"
HIGHLIGHT_NOTICE = "文字有荧光笔标记，已清除，请核对原来的标记有没有表达什么"


def has_private_use(run: etree._Element) -> bool:
    """A character of the private use area U+F000-F0FF: what a Symbol or Wingdings font draws its signs with."""
    return any("\uf000" <= ch <= "\uf0ff" for t in run.iter(W + "t") for ch in t.text or "")


@dataclass
class StyleMap:
    """Original style id -> style id in the new sheet (None when the style was dropped)."""

    ids: dict[str, Optional[str]] = field(default_factory=dict)
    names: dict[str, str] = field(default_factory=dict)  # original style id -> lower-case name
    final_ids: set[str] = field(default_factory=set)
    generated_ids: set[str] = field(default_factory=set)  # the styles the profile defines (they do not number paragraphs)
    #: original character style id -> what it said (``b``, ``i``, ``u``, ``vert``), along its ``basedOn`` chain
    effects: dict[str, dict] = field(default_factory=dict)
    #: original paragraph style id -> the ``w:numPr`` it carries (own or inherited)
    numbering: dict[str, etree._Element] = field(default_factory=dict)
    #: things the cleaning kept or dropped that a person should look at: ``(kind, message)``, drained by the builder
    events: list[tuple[str, str]] = field(default_factory=list)

    def run_style(self, original: str) -> Optional[str]:
        """The character style a run may keep: only the ones that carry meaning."""
        name = self.names.get(original, "")
        if name not in _SEMANTIC_RUN_STYLES:
            return None
        replacement = _SEMANTIC_RUN_STYLES[name]
        if replacement:
            return replacement
        mapped = self.ids.get(original)
        return mapped if mapped in self.final_ids else None


def _inherited(by_id: dict[str, etree._Element], sid: str, pick):
    """The first value ``pick(style)`` finds on the style or, going up the ``basedOn`` chain, on its ancestors."""
    seen: set[str] = set()
    while sid in by_id and sid not in seen:
        seen.add(sid)
        found = pick(by_id[sid])
        if found is not None:
            return found
        based = by_id[sid].find(W + "basedOn")
        sid = based.get(W + "val") if based is not None else ""
    return None


def _character_effects(by_id: dict[str, etree._Element], sid: str) -> dict:
    """Bold, italic, underline and vertical alignment that character style ``sid`` stands for."""
    def flag(tag: str):
        node = _inherited(by_id, sid, lambda st: st.find(f"{W}rPr/{W}{tag}"))
        return None if node is None else _truthy(node)

    underline = _inherited(by_id, sid, lambda st: st.find(f"{W}rPr/{W}u"))
    vert = _inherited(by_id, sid, lambda st: st.find(f"{W}rPr/{W}vertAlign"))
    return {"b": flag("b"), "i": flag("i"),
            "u": copy.deepcopy(underline) if underline is not None and underline.get(W + "val", "single") != "none" else None,
            "vert": vert.get(W + "val") if vert is not None and vert.get(W + "val") in ("superscript", "subscript") else None}


def _list_is_on(num_pr: etree._Element) -> bool:
    num_id = num_pr.find(W + "numId")
    return num_id is not None and num_id.get(W + "val", "0") != "0"


def strip_theme_fonts(root: etree._Element) -> None:
    for fonts in root.iter(W + "rFonts"):
        for attr in _THEME_ATTRS:
            fonts.attrib.pop(W + attr, None)


def replace_styles(doc: Document, profile: Profile) -> StyleMap:
    """Write the profile's style sheet; keep the draft's other styles, rewired and without theme fonts."""
    styles = doc.styles.element
    originals = [copy.deepcopy(s) for s in styles.findall(W + "style")]
    by_id = {s.get(W + "styleId"): s for s in originals}
    build_styles(doc, profile)
    ours = {s.find(W + "name").get(W + "val").lower(): s for s in styles.findall(W + "style")}
    our_ids = {s.get(W + "styleId") for s in ours.values()}
    default_of = {s.get(W + "type"): s.get(W + "styleId") for s in ours.values() if s.get(W + "default") == "1"}
    result = StyleMap(generated_ids=set(our_ids))
    for sid, style in by_id.items():
        if style.get(W + "type") == "character":
            result.effects[sid] = _character_effects(by_id, sid)
        elif style.get(W + "type") == "paragraph":
            numbering = _inherited(by_id, sid, lambda st: st.find(f"{W}pPr/{W}numPr"))
            if numbering is not None and _list_is_on(numbering):
                result.numbering[sid] = copy.deepcopy(numbering)
    kept = []
    for style in originals:
        sid, kind = style.get(W + "styleId"), style.get(W + "type")
        name_el = style.find(W + "name")
        name = name_el.get(W + "val", "").lower() if name_el is not None else ""
        result.names[sid] = name
        if name in ours:
            result.ids[sid] = ours[name].get(W + "styleId")
        elif style.get(W + "default") == "1":
            result.ids[sid] = default_of.get(kind)
        elif sid in our_ids:
            result.ids[sid] = None  # the same id with another meaning: dropped
        else:
            result.ids[sid] = sid
            kept.append(style)
    for style in kept:
        for tag in ("basedOn", "next", "link"):
            ref = style.find(W + tag)
            if ref is None:
                continue
            target = result.ids.get(ref.get(W + "val"))
            if target is None:
                style.remove(ref)
            else:
                ref.set(W + "val", target)
        strip_theme_fonts(style)
        styles.append(style)
    result.final_ids = {s.get(W + "styleId") for s in styles.findall(W + "style")}
    return result


def fix_numbering(doc: Document, styles: StyleMap) -> None:
    """Theme fonts out of the list definitions, and the style links of the list levels rewritten.

    A level that was linked to a style of the draft follows the style to its new id. A link to a style
    that is gone, or to one of the generated styles (they number nothing), is removed: left in, it
    could make Word number the generated headings.
    """
    for rel in doc.part.rels.values():
        if rel.is_external or not rel.reltype.endswith("/numbering"):
            continue
        root = rel.target_part.element
        strip_theme_fonts(root)
        for link in list(root.iter(W + "pStyle")):
            if link.getparent().tag != W + "lvl":
                continue
            new = styles.ids.get(link.get(W + "val"))
            if new is None or new in styles.generated_ids:
                link.getparent().remove(link)
            else:
                link.set(W + "val", new)


# ----- run and paragraph properties ----------------------------------------------------------------

def _truthy(node: etree._Element) -> bool:
    return node.get(W + "val", "true").lower() not in _FALSE


def clean_run(run: etree._Element, styles: StyleMap) -> None:
    """Keep bold, italic, strikethrough, underline, super/subscript, hidden text, the font of a symbol and
    meaningful character styles. Strikethrough and highlight leave an event: the first is kept, the second dropped.

    What the run's own character style said is written as direct formatting when that style is dropped;
    an explicit "not bold" (``b=0``) stays; a direct value beats the style's.
    """
    old = run.find(W + "rPr")
    new = el("rPr")
    if any(run.find(tag) is not None for tag in _NOTE_MARKS):
        new.append(el("rStyle", val=profile_style_id("footnote_ref")))
    elif old is not None:
        rstyle = old.find(W + "rStyle")
        original = rstyle.get(W + "val", "") if rstyle is not None else ""
        mapped = styles.run_style(original) if rstyle is not None else None
        effects = {} if mapped else styles.effects.get(original, {})
        if mapped:
            new.append(el("rStyle", val=mapped))
        fonts = old.find(W + "rFonts")
        if fonts is not None and has_private_use(run):  # without its font a symbol shows as a box
            kept = el("rFonts")
            for attr in _FONT_ATTRS:
                if fonts.get(W + attr) is not None:
                    kept.set(W + attr, fonts.get(W + attr))
            new.append(kept)
        for tag, key in (("b", "b"), ("i", "i")):
            direct = old.find(W + tag)
            if direct is not None:
                new.append(copy.deepcopy(direct))
                complex_script = old.find(W + tag + "Cs")
                if complex_script is not None:
                    new.append(copy.deepcopy(complex_script))
            elif effects.get(key):
                new.append(el(tag))
                new.append(el(tag + "Cs"))
        for tag in ("strike", "dstrike"):
            mark = old.find(W + tag)
            if mark is not None and _truthy(mark):
                new.append(copy.deepcopy(mark))
                styles.events.append(("strike", STRIKE_NOTICE))
        highlight = old.find(W + "highlight")
        if highlight is not None and highlight.get(W + "val", "") != "none":
            styles.events.append(("highlight", HIGHLIGHT_NOTICE))
        vanish = old.find(W + "vanish")
        if vanish is not None and _truthy(vanish):
            new.append(copy.deepcopy(vanish))
        underline = old.find(W + "u")
        if underline is not None:
            if underline.get(W + "val", "single") != "none":
                new.append(copy.deepcopy(underline))
        elif effects.get("u") is not None:
            new.append(copy.deepcopy(effects["u"]))
        align = old.find(W + "vertAlign")
        vert = align.get(W + "val") if align is not None else effects.get("vert")
        if vert in ("superscript", "subscript"):
            new.append(el("vertAlign", val=vert))
    if old is not None:
        run.remove(old)
    if len(new):
        run.insert(0, new)


def remove_page_breaks(p: etree._Element) -> None:
    """Hand-made page and column breaks: the generated sections start every part on a new page."""
    for node in list(p.iter(W + "br", W + "lastRenderedPageBreak")):
        if in_textbox(node):
            continue
        if node.tag == W + "lastRenderedPageBreak" or node.get(W + "type") in ("page", "column"):
            run = node.getparent()
            run.remove(node)
            if run.tag == W + "r" and not [c for c in run if c.tag != W + "rPr"]:
                run.getparent().remove(run)


def clean_paragraph(p: etree._Element, style_id: str, styles: StyleMap, *, keep_numbering: bool = False) -> None:
    """Style reference only (plus the list reference when asked); then clean every run.

    The list reference is the paragraph's own ``numPr`` or, when the draft's paragraph style
    numbers the paragraph, that style's ``numPr`` (the style is replaced, the list must stay).
    Runs inside text boxes are not touched (``runs_of`` leaves them out).
    """
    old = p.find(W + "pPr")
    new = el("pPr", el("pStyle", val=style_id))
    if keep_numbering:
        numbering = old.find(W + "numPr") if old is not None else None
        if numbering is None and old is not None:
            original = old.find(W + "pStyle")
            numbering = styles.numbering.get(original.get(W + "val", "")) if original is not None else None
        if numbering is not None and _list_is_on(numbering):
            new.append(copy.deepcopy(numbering))
    if old is not None:
        p.remove(old)
    p.insert(0, new)
    remove_page_breaks(p)
    for run in runs_of(p):
        clean_run(run, styles)


def clean_note_part(root: etree._Element, styles: StyleMap) -> None:
    """Footnotes and endnotes: one paragraph style, one reference style, no direct formatting."""
    for note in list(root.findall(W + "footnote")) + list(root.findall(W + "endnote")):
        if note.get(W + "type") in ("separator", "continuationSeparator", "continuationNotice"):
            continue
        for p in note.iter(W + "p"):
            clean_paragraph(p, profile_style_id("footnote_text"), styles)
