"""Write the style sheet (``styles.xml``) from a profile.

Every style sets all four font slots (eastAsia, ascii, hAnsi, cs) and never
refers to a theme font. Indents are written twice: ``firstLineChars`` (units of
1/100 character) and the equivalent ``firstLine`` in twips.
"""
from __future__ import annotations

from docx.document import Document

from paiban_gou.layout.xmlutil import el
from paiban_gou.profile import OPTIONAL_STYLES, Length, LineMultiple, Profile, StyleSpec, TabStop

#: profile style key -> w:styleId
STYLE_IDS: dict[str, str] = {
    "normal": "Normal",
    "heading_1": "Heading1",
    "heading_2": "Heading2",
    "heading_3": "Heading3",
    "toc_title": "TOCHeading",
    "toc_1": "TOC1",
    "toc_2": "TOC2",
    "toc_3": "TOC3",
    "body": "ThesisBody",
    "abstract_body": "ThesisAbstractBody",        # optional
    "abstract_en_body": "ThesisAbstractEnBody",   # optional
    "title_spacer": "ThesisTitleSpacer",          # optional
    "keywords": "ThesisKeywords",
    "appendix_body": "ThesisAppendixBody",
    "figure": "ThesisFigure",
    "figure_caption": "FigureCaption",
    "table_caption": "TableCaption",
    "table_continued": "ThesisTableContinued",    # optional
    "table_text": "TableText",
    "equation": "ThesisEquation",
    "equation_cell": "ThesisEquationCell",
    "equation_number": "ThesisEquationNumber",
    "appendix_title": "AppendixTitle",
    "header": "Header",
    "footer": "Footer",
    "footnote_text": "FootnoteText",
    "footnote_ref": "FootnoteReference",
    "decl_title": "DeclarationTitle",
    "decl_body": "DeclarationBody",
    "decl_line": "DeclarationLine",
}
#: Derived text styles. "after table": space above (a blank line below a table).
#: "math": the paragraph holds an inline formula, so the fixed line height becomes
#: an "at least" line height and tall formulas are not clipped.
TEXT_KEYS = ("body", "appendix_body", "abstract_body", "abstract_en_body")
_VARIANT_SUFFIX = {(True, False): "AfterTable", (False, True): "Math", (True, True): "AfterTableMath"}
HYPERLINK_ID = "Hyperlink"
EQUATION_GAP_ID = "ThesisEquationGap"  # 1 pt separator between two adjacent equation tables


def style_id(key: str) -> str:
    return STYLE_IDS[key]


def profile_style_ids(profile: Profile) -> dict[str, str]:
    """The entries of STYLE_IDS that a document built with ``profile`` has: all but the optional styles it leaves out."""
    return {k: v for k, v in STYLE_IDS.items() if k in profile.styles or k not in OPTIONAL_STYLES}


def text_style_id(key: str, *, after_table: bool = False, math: bool = False) -> str:
    """Style id for a text paragraph: ``key`` is one of TEXT_KEYS that the profile has (see ``Profile.style_key``)."""
    suffix = _VARIANT_SUFFIX.get((after_table, math), "")
    return STYLE_IDS[key] + suffix


def reference_style_id(tier: int) -> str:
    return f"ThesisReference{tier + 1}"


_JC = {"left": "left", "center": "center", "right": "right", "justify": "both"}


def _rfonts(profile: Profile, spec: StyleSpec):
    cjk = profile.cjk_font(spec)
    latin = profile.fonts.latin
    return el("rFonts", ascii=latin, hAnsi=latin, eastAsia=cjk, cs=latin)


def _rpr(profile: Profile, spec: StyleSpec):
    half_points = int(round(spec.size * 2))
    rpr = el("rPr", _rfonts(profile, spec))
    if spec.bold:
        rpr.append(el("b"))
        rpr.append(el("bCs"))
    if spec.kind == "paragraph":  # a character style takes the size of the text it is applied to
        rpr.append(el("sz", val=half_points))
        rpr.append(el("szCs", val=half_points))
    if spec.superscript:
        rpr.append(el("vertAlign", val="superscript"))
    return rpr


def _tabs(spec: StyleSpec, extra=()):
    entries = []
    for pos in spec.clear_tabs:
        entries.append((pos.twips(), el("tab", val="clear", pos=pos.twips())))
    for tab in list(spec.tabs) + list(extra):
        entries.append(
            (
                tab.pos.twips(),
                el("tab", val=tab.align, leader="dot" if tab.leader == "dot" else None, pos=tab.pos.twips()),
            )
        )
    if not entries:
        return None
    return el("tabs", *[e for _, e in sorted(entries, key=lambda item: item[0])])


def _ppr(spec: StyleSpec, *, hanging: Length | None = None, extra_tabs=(),
         border_bottom: Length | None = None, at_least: bool = False):
    ppr = el("pPr")
    if spec.keep_next:
        ppr.append(el("keepNext"))
    if spec.keep_lines:
        ppr.append(el("keepLines"))
    if border_bottom is not None:
        eighths = int(round(border_bottom.pt() * 8))
        ppr.append(el("pBdr", el("bottom", val="single", sz=eighths, space=1, color="auto")))
    tabs = _tabs(spec, extra_tabs)
    if tabs is not None:
        ppr.append(tabs)
    if not spec.autospace:  # schema order: after tabs, before spacing
        ppr.append(el("autoSpaceDE", val=0))
        ppr.append(el("autoSpaceDN", val=0))
    if spec.line == "single":
        line = dict(line=240, lineRule="auto")
    elif isinstance(spec.line, LineMultiple):  # Word grows such a line for a tall formula: no "at least" needed
        line = dict(line=spec.line.line, lineRule="auto")
    else:
        line = dict(line=spec.line.twips(), lineRule="atLeast" if at_least else "exact")
    ppr.append(
        el("spacing", before=spec.before.twips(), after=spec.after.twips(), **line)
    )
    ind = {}
    if spec.first_line is not None:
        if spec.first_line.is_chars:
            ind["firstLineChars"] = int(round(spec.first_line.value * 100))
        ind["firstLine"] = spec.first_line.twips(spec.size)
    if spec.left_indent is not None:
        if spec.left_indent.is_chars:
            ind["leftChars"] = int(round(spec.left_indent.value * 100))
        ind["left"] = spec.left_indent.twips(spec.size)
    if hanging is not None:
        ind["left"] = hanging.twips()
        ind["hanging"] = hanging.twips()
    if ind:
        ppr.append(el("ind", **ind))
    ppr.append(el("jc", val=_JC[spec.align]))
    if spec.outline_level is not None:
        ppr.append(el("outlineLvl", val=spec.outline_level - 1))
    return ppr


def _style(style_id_: str, spec: StyleSpec, profile: Profile, *, default=False,
           based_on: str | None = "Normal", next_id: str | None = None,
           ppr=None, name: str | None = None):
    style = el(
        "style",
        type=spec.kind,
        styleId=style_id_,
        default="1" if default else None,
    )
    style.append(el("name", val=name or spec.name))
    if based_on:
        style.append(el("basedOn", val=based_on))
    if next_id:
        style.append(el("next", val=next_id))
    style.append(el("qFormat"))
    if spec.kind == "paragraph":
        style.append(ppr if ppr is not None else _ppr(spec))
    style.append(_rpr(profile, spec))
    return style


def build_styles(doc: Document, profile: Profile) -> None:
    """Replace the document's style sheet with the one described by ``profile``."""
    styles = doc.styles.element
    for child in list(styles):
        styles.remove(child)

    normal = profile.styles["normal"]
    latin, cjk = profile.fonts.latin, profile.fonts.cjk_body
    half = int(round(normal.size * 2))
    styles.append(
        el(
            "docDefaults",
            el(
                "rPrDefault",
                el(
                    "rPr",
                    el("rFonts", ascii=latin, hAnsi=latin, eastAsia=cjk, cs=latin),
                    el("sz", val=half),
                    el("szCs", val=half),
                    el("lang", val="en-US", eastAsia="zh-CN", bidi="ar-SA"),
                ),
            ),
            el("pPrDefault", el("pPr", el("spacing", after=0, line=240, lineRule="auto"))),
        )
    )

    # built-in defaults Word expects to find
    styles.append(
        el("style", el("name", val="Default Paragraph Font"), el("uiPriority", val=1),
           el("semiHidden"), el("unhideWhenUsed"),
           type="character", default="1", styleId="DefaultParagraphFont")
    )
    styles.append(
        el("style", el("name", val="Normal Table"), el("uiPriority", val=99),
           el("semiHidden"), el("unhideWhenUsed"),
           el("tblPr", el("tblInd", w=0, type="dxa"),
              el("tblCellMar", el("top", w=0, type="dxa"), el("left", w=108, type="dxa"),
                 el("bottom", w=0, type="dxa"), el("right", w=108, type="dxa"))),
           type="table", default="1", styleId="TableNormal")
    )
    styles.append(
        el("style", el("name", val="No List"), el("uiPriority", val=99),
           el("semiHidden"), el("unhideWhenUsed"),
           type="numbering", default="1", styleId="NoList")
    )
    # TOC entries are hyperlinks (\h); keep them looking like plain text.
    styles.append(
        el("style", el("name", val="Hyperlink"), el("basedOn", val="DefaultParagraphFont"),
           el("uiPriority", val=99), el("unhideWhenUsed"),
           type="character", styleId=HYPERLINK_ID)
    )

    body_id = STYLE_IDS["body"]
    for key, sid in profile_style_ids(profile).items():
        spec = profile.styles[key]
        if key == "normal":
            styles.append(_style(sid, spec, profile, default=True, based_on=None))
        elif key == "footnote_ref":
            styles.append(_style(sid, spec, profile, based_on="DefaultParagraphFont"))
        elif key == "header":
            ppr = _ppr(spec, border_bottom=profile.header.border)
            styles.append(_style(sid, spec, profile, ppr=ppr))
        elif key.startswith("heading_"):
            styles.append(_style(sid, spec, profile, next_id=body_id))
        else:
            styles.append(_style(sid, spec, profile))

    for key in (k for k in TEXT_KEYS if k in profile.styles):
        for (after_table, math), suffix in _VARIANT_SUFFIX.items():
            base = profile.styles[key]
            name = base.name + ("（表后）" if after_table else "") + ("（含行内公式）" if math else "")
            spec = base.model_copy(
                update={"before": profile.table.space_after if after_table else base.before, "name": name}
            )
            ppr = _ppr(spec, at_least=math)
            styles.append(_style(STYLE_IDS[key] + suffix, spec, profile, ppr=ppr))

    gap = profile.styles["equation_cell"].model_copy(
        update={"name": "公式间隔", "size": 1.0, "line": Length(1, "pt"), "before": Length(0, "pt"), "after": Length(0, "pt")}
    )
    styles.append(_style(EQUATION_GAP_ID, gap, profile))

    base = profile.styles["reference"]
    for i, tier in enumerate(profile.references.tiers):
        spec = base.model_copy(update={"name": f"{base.name}{i + 1}"})
        # explicit tab stop at the hanging indent so the tab after "[n]" lands there
        ppr = _ppr(spec, hanging=tier.indent, extra_tabs=[TabStop(pos=tier.indent)])
        styles.append(_style(reference_style_id(i), spec, profile, ppr=ppr))
