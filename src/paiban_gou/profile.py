"""School profile: pydantic models, unit conversion and YAML loading.

Units
-----
* Font sizes: Chinese size names (``小四``) or points (``12pt`` / ``12磅``).
* Lengths: ``mm``, ``cm``, ``pt`` (``磅``) and ``字符`` (characters, which depend
  on the font size of the paragraph that uses them).
"""
from __future__ import annotations

import re
import string
from dataclasses import dataclass
from pathlib import Path
from typing import Annotated, Literal, Optional, Union

import yaml
from pydantic import (
    BaseModel,
    ConfigDict,
    PlainValidator,
    ValidationError,
    model_validator,
)

# ---------------------------------------------------------------------------
# Units
# ---------------------------------------------------------------------------

#: Chinese font size names -> points. This is the complete Word/WPS table.
FONT_SIZE_PT: dict[str, float] = {
    "初号": 42.0,
    "小初": 36.0,
    "一号": 26.0,
    "小一": 24.0,
    "二号": 22.0,
    "小二": 18.0,
    "三号": 16.0,
    "小三": 15.0,
    "四号": 14.0,
    "小四": 12.0,
    "五号": 10.5,
    "小五": 9.0,
    "六号": 7.5,
    "小六": 6.5,
    "七号": 5.5,
    "八号": 5.0,
}

_LENGTH_RE = re.compile(r"^\s*(-?\d+(?:\.\d+)?)\s*(mm|cm|pt|磅|字符)\s*$")
_PT_RE = re.compile(r"^\s*(\d+(?:\.\d+)?)\s*(?:pt|磅)?\s*$")


@dataclass(frozen=True)
class Length:
    """A length with its original unit. ``char`` needs a font size to resolve."""

    value: float
    unit: str  # "mm" | "cm" | "pt" | "char"

    def pt(self, font_pt: float | None = None) -> float:
        if self.unit == "mm":
            return self.value * 72.0 / 25.4
        if self.unit == "cm":
            return self.value * 72.0 / 2.54
        if self.unit == "pt":
            return self.value
        if font_pt is None:
            raise ValueError("字符单位需要知道字号才能换算")
        return self.value * font_pt

    def twips(self, font_pt: float | None = None) -> int:
        return int(round(self.pt(font_pt) * 20))

    def mm(self) -> float:
        if self.unit == "char":
            raise ValueError("字符单位不能换算成毫米")
        return self.pt() * 25.4 / 72.0

    @property
    def is_chars(self) -> bool:
        return self.unit == "char"


def parse_length(value: object) -> Length:
    if isinstance(value, Length):
        return value
    if not isinstance(value, str):
        raise ValueError(f"长度要写成带单位的字符串，例如 '25mm'，收到 {value!r}")
    m = _LENGTH_RE.match(value)
    if not m:
        raise ValueError(f"无法识别的长度 {value!r}，可用单位：mm、cm、pt、磅、字符")
    unit = {"磅": "pt", "字符": "char"}.get(m.group(2), m.group(2))
    return Length(float(m.group(1)), unit)


def parse_font_size(value: object) -> float:
    """Return the font size in points (always a multiple of 0.5)."""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        pt = float(value)
    elif isinstance(value, str) and value.strip() in FONT_SIZE_PT:
        pt = FONT_SIZE_PT[value.strip()]
    elif isinstance(value, str) and _PT_RE.match(value):
        pt = float(_PT_RE.match(value).group(1))
    else:
        raise ValueError(
            f"无法识别的字号 {value!r}，可写号数（初号～八号、小初～小六）或 '12pt'"
        )
    if pt <= 0 or (pt * 2) % 1 != 0:
        raise ValueError(f"字号必须是 0.5 磅的整数倍，收到 {pt}")
    return pt


@dataclass(frozen=True)
class LineMultiple:
    """A line spacing of ``value`` lines ("1.25倍"): Word's "multiple", ``lineRule="auto"``, ``line = 240 × value``."""

    value: float

    @property
    def line(self) -> int:
        return int(round(self.value * 240))


_MULTIPLE_RE = re.compile(r"^\s*(\d+(?:\.\d+)?)\s*倍\s*$")


def parse_line_spacing(value: object) -> Union[Literal["single"], Length, LineMultiple]:
    if value == "single":
        return "single"
    if isinstance(value, LineMultiple):
        return value
    if isinstance(value, str) and _MULTIPLE_RE.match(value):
        multiple = float(_MULTIPLE_RE.match(value).group(1))
        if not 0.5 <= multiple <= 5:
            raise ValueError(f"倍数行距取 0.5～5 倍，收到 {value!r}")
        return "single" if multiple == 1 else LineMultiple(multiple)
    length = parse_length(value)
    if length.unit == "char":
        raise ValueError("行距不能用字符作单位")
    return length


LengthT = Annotated[Length, PlainValidator(parse_length)]
FontSizeT = Annotated[float, PlainValidator(parse_font_size)]
LineSpacingT = Annotated[
    Union[Literal["single"], Length, LineMultiple], PlainValidator(parse_line_spacing)
]


# ---------------------------------------------------------------------------
# Models
# ---------------------------------------------------------------------------


class _Model(BaseModel):
    model_config = ConfigDict(extra="forbid", arbitrary_types_allowed=True)


class Page(_Model):
    width: LengthT
    height: LengthT
    margin_top: LengthT
    margin_bottom: LengthT
    margin_left: LengthT
    margin_right: LengthT
    gutter: LengthT
    header_distance: LengthT
    footer_distance: LengthT

    @property
    def text_width(self) -> Length:
        mm = (
            self.width.mm()
            - self.margin_left.mm()
            - self.margin_right.mm()
            - self.gutter.mm()
        )
        return Length(mm, "mm")


class Fonts(_Model):
    cjk_body: str
    cjk_heading: str
    latin: str
    math: str


class HeaderCfg(_Model):
    """Two layouts. ``left_text``: that text on the left and the part's or chapter's title on the right, at the
    right tab stop ``right_tab``. ``center_text``: only that text, centred (the header style is centred)."""

    left_text: Optional[str] = None
    center_text: Optional[str] = None
    right_tab: Optional[LengthT] = None
    border: LengthT
    max_right_chars: int = 25
    #: False: the front matter (abstract .. lists) has an empty header; only the body has one
    in_front: bool = True

    @model_validator(mode="after")
    def _check(self):
        if (self.left_text is None) == (self.center_text is None):
            raise ValueError("left_text（左边固定文字、右边章名）和 center_text（只有一段居中文字）要写一个，只能写一个")
        if self.left_text is not None and self.right_tab is None:
            raise ValueError("写了 left_text 就要写 right_tab（右侧章名的右对齐制表位，等于版心宽度）")
        if self.center_text is not None and self.right_tab is not None:
            raise ValueError("center_text 的页眉没有右侧章名，不要写 right_tab")
        return self

    @property
    def centered(self) -> bool:
        return self.center_text is not None

    def text(self, right: str) -> str:
        """The header text of a section whose part or chapter title is ``right``."""
        return self.center_text if self.centered else f"{self.left_text}\t{right}"


class PageNumbers(_Model):
    front_format: Literal["upperRoman", "lowerRoman", "decimal"]
    body_format: Literal["upperRoman", "lowerRoman", "decimal"]


class PartTitles(_Model):
    title: str
    header: Optional[str] = None

    @property
    def header_text(self) -> str:
        return self.header if self.header is not None else self.title


class Labels(_Model):
    keywords: str
    keywords_en: str
    keywords_sep: str
    keywords_en_sep: str
    #: size of the bold label "关键词：" / "Keywords:" when it differs from the keywords after it; None = the same
    keywords_label_size: Optional[FontSizeT] = None


def _placeholders(fmt: str) -> set[str]:
    return {f for _, f, _, _ in string.Formatter().parse(fmt) if f}


class Numbering(_Model):
    chapter: str
    section: str
    subsection: str
    heading_separator: str
    #: figure / table / equation: one format each, with {n} (the number) and, if the school counts per chapter,
    #: {chapter}. With {chapter} ("图{chapter}-{n}") the count starts again at 1 in every chapter and appendix
    #: (图2-1, 表A-1); without it ("图{n}") the count runs through the whole thesis, an appendix continuing after the
    #: body. A format that uses {chapter} for an appendix keeps counting per appendix, as before. The two scopes are
    #: chosen per kind, by the format alone. equation: null means the school does not number formulas.
    figure: str
    table: str
    equation: Optional[str]
    equation_ref: str
    appendix: str  # "附录{letter}" (附录A) or "附录{n}" (附录1)
    caption_separator: str
    #: False: "附录A" on a line of its own, the title on the next line (appendix_title style).
    #: True: one line "附录1标题" in the heading 1 style, with appendix_title_separator in between.
    appendix_title_inline: bool = False
    appendix_title_separator: str = ""
    #: the line above the rest of a table split across pages (paiban-gou continue-tables): {label} is the whole
    #: label (表1-1), {number} the number alone (4.1), {title} the caption's title. None: the school's way is not
    #: known, the command refuses.
    table_continued: Optional[str] = None

    @model_validator(mode="after")
    def _check_placeholders(self):
        allowed = {
            "chapter": {"n"},
            "section": {"chapter", "n"},
            "subsection": {"chapter", "section", "n"},
            "figure": {"chapter", "n"},
            "table": {"chapter", "n"},
            "equation": {"chapter", "n"},
            "equation_ref": {"number"},
            "appendix": {"letter", "n"},
            "table_continued": {"label", "number", "title"},
        }
        for key, names in allowed.items():
            fmt = getattr(self, key)
            if fmt is None:
                continue
            used = {f for _, f, _, _ in string.Formatter().parse(fmt) if f}
            if not used <= names:
                raise ValueError(
                    f"numbering.{key} 里只能用占位符 {sorted(names)}，收到 {sorted(used - names)}"
                )
        for key in ("figure", "table", "equation"):
            fmt = getattr(self, key)
            if fmt is not None and "n" not in _placeholders(fmt):
                hint = "；学校不要求公式编号时写 equation: null" if key == "equation" else ""
                raise ValueError(f"numbering.{key} 里要有占位符 {{n}}（序号）{hint}")
        used = {f for _, f, _, _ in string.Formatter().parse(self.appendix) if f}
        if len(used) != 1:
            raise ValueError("numbering.appendix 要有且只有一个占位符：{letter}（附录A）或 {n}（附录1）")
        return self

    @staticmethod
    def per_chapter(fmt: Optional[str]) -> bool:
        """Does this figure / table / equation format count per chapter (it has {chapter}) or through the thesis?"""
        return fmt is not None and "chapter" in _placeholders(fmt)

    def appendix_label(self, ordinal: int) -> str:
        """The label of the ``ordinal``-th appendix (1-based): 附录A or 附录1, as the profile writes it."""
        return self.appendix.format(letter=chr(ord("A") + ordinal - 1), n=ordinal)

    @staticmethod
    def appendix_scope(ordinal: int) -> str:
        """What stands for the chapter number in the figure, table and equation numbers of an appendix: always its
        letter (表A-1, 图A.1), also when the appendix itself is numbered 附录1, so that they never repeat the numbers of
        chapter 1."""
        return chr(ord("A") + ordinal - 1)


class TabStop(_Model):
    pos: LengthT
    align: Literal["left", "center", "right"] = "left"
    leader: Literal["none", "dot"] = "none"


class StyleSpec(_Model):
    name: str
    kind: Literal["paragraph", "character"] = "paragraph"
    #: "body" / "heading": fonts.cjk_body / fonts.cjk_heading; anything else is the name of the Chinese font
    #: itself (楷体_GB2312, 华文中宋). Latin letters and digits always take fonts.latin.
    font: str = "body"
    size: FontSizeT
    bold: bool = False
    superscript: bool = False
    align: Literal["left", "center", "right", "justify"] = "left"
    line: LineSpacingT = "single"
    before: LengthT = Length(0, "pt")
    after: LengthT = Length(0, "pt")
    first_line: Optional[LengthT] = None
    left_indent: Optional[LengthT] = None
    outline_level: Optional[int] = None  # 1..3, written as w:outlineLvl 0..2
    keep_next: bool = False
    keep_lines: bool = False
    autospace: bool = True  # False writes autoSpaceDE/DN = 0 (no automatic gap between CJK and Latin/digits)
    tabs: list[TabStop] = []
    clear_tabs: list[LengthT] = []

    @model_validator(mode="after")
    def _check(self):
        if self.outline_level is not None and not 1 <= self.outline_level <= 9:
            raise ValueError("outline_level 取 1～9")
        return self


class RefTier(_Model):
    up_to: Optional[int] = None  # None = every larger number
    indent: LengthT


class References(_Model):
    label: str
    tiers: list[RefTier]

    @model_validator(mode="after")
    def _check(self):
        if not self.tiers or self.tiers[-1].up_to is not None:
            raise ValueError("最后一档的 up_to 必须留空（表示其余所有编号）")
        ups = [t.up_to for t in self.tiers[:-1]]
        if any(u is None for u in ups) or ups != sorted(ups):
            raise ValueError("up_to 必须从小到大，且只有最后一档可以留空")
        used = {f for _, f, _, _ in string.Formatter().parse(self.label) if f}
        if used != {"n"}:
            raise ValueError("references.label 必须且只能包含 {n}")
        return self

    def tier_index(self, n: int) -> int:
        for i, tier in enumerate(self.tiers):
            if tier.up_to is None or n <= tier.up_to:
                return i
        raise AssertionError("unreachable")


class TableCfg(_Model):
    top_rule: LengthT
    header_rule: LengthT
    bottom_rule: LengthT
    space_after: LengthT
    symbol_widths: list[LengthT]
    #: minimum height of every row ("at least"); None = as high as the text
    row_height: Optional[LengthT] = None
    #: a table estimated at no more than this share of the text height is kept on one page (moved whole to the next
    #: page when it does not fit); a longer one breaks where the page ends and is made into 续表 afterwards.
    #: 1 keeps every table that fits on a page together, as a school that forbids splitting such a table asks.
    keep_whole_up_to: float = 0.25
    #: "keep": a table of a Word draft keeps its own width; "text": it is made as wide as the text block (the page width
    #: less the margins and the gutter), its columns scaled in proportion, centred, no indent
    width: Literal["keep", "text"] = "keep"

    @model_validator(mode="after")
    def _check_share(self):
        if not 0 <= self.keep_whole_up_to <= 1:
            raise ValueError("keep_whole_up_to 取 0～1（占版心高度的比例）")
        return self


class EquationCfg(_Model):
    wide_threshold: LengthT
    est_char_width: LengthT
    min_number_width: LengthT  # the number columns of a wide formula's table are at least this wide

    @model_validator(mode="before")
    @classmethod
    def _table_widths_was_renamed(cls, data):
        if isinstance(data, dict) and "table_widths" in data:
            raise ValueError("equation.table_widths 已取消：三列表格的列宽现在按全文最长的公式编号自动算，"
                             "请删掉它，改用 equation.min_number_width（编号列的最小宽度，如 15mm）")
        return data


class TocCfg(_Model):
    levels: int
    placeholder: str
    list_placeholder: str
    update_fields_on_open: bool = True


class DeclTitle(_Model):
    kind: Literal["title"]
    text: str
    #: when set, a hidden TC field with this text and level 1 is written after the
    #: title, so the main TOC (``\f`` switch) lists the declaration page as one entry
    toc_entry: Optional[str] = None
    #: fallback when the application ignores TC fields: make this title an outline-level
    #: heading (the TOC then lists its own text). Not combinable with ``toc_entry``.
    in_toc: bool = False

    @model_validator(mode="after")
    def _exclusive(self):
        if self.in_toc and self.toc_entry:
            raise ValueError("in_toc 和 toc_entry 只能选一个")
        return self


class DeclPara(_Model):
    kind: Literal["para"]
    text: str


class DeclLine(_Model):
    kind: Literal["line"]
    text: str  # "\t" moves to the next tab stop
    space_before: LengthT = Length(0, "pt")
    tabs: list[TabStop] = []


class Declaration(_Model):
    fragments: list[Union[DeclTitle, DeclPara, DeclLine]]


PART_KEYS = (
    "abstract",
    "abstract_en",
    "toc",
    "figures",
    "tables",
    "symbols",
    "references",
    "acknowledgement",
    "declaration",
    "conclusion",
)
STYLE_KEYS = (
    "normal", "heading_1", "heading_2", "heading_3", "toc_title", "toc_1",
    "toc_2", "toc_3", "body", "keywords", "appendix_body", "figure",
    "figure_caption", "table_caption", "table_text", "equation",
    "equation_cell", "equation_number", "reference", "appendix_title",
    "header", "footer", "footnote_text", "footnote_ref", "decl_title",
    "decl_body", "decl_line",
)
#: styles a profile may leave out, and the style used in their place
#: optional style -> the style used in its place when the profile leaves it out (None: nothing is written instead).
#: title_spacer: an empty paragraph above every level-1 title (摘要, 目录, the chapters, 参考文献, …), for schools
#: whose template asks for a blank line there; space before a title is dropped at the top of a page, a paragraph is not.
#: table_continued: the line above the rest of a table split across pages (续表), when it does not look like a caption.
OPTIONAL_STYLES: dict[str, Optional[str]] = {"abstract_body": "body", "abstract_en_body": "abstract_body",
                                             "title_spacer": None, "table_continued": "table_caption"}
FRONT_PARTS = ("abstract", "abstract_en", "toc", "figures", "tables", "symbols")
BACK_PARTS = ("references", "appendix", "acknowledgement", "declaration")
#: may stand in front_order (as its first entry: right after the cover, without a page number) or in back_order
MOVABLE_PARTS = ("declaration",)


class Match(_Model):
    """How a user names this profile in plain words (北京印刷学院专硕, 武科大): see paiban_gou.schools."""
    names: list[str]  # the school's full name first, then short names and the English abbreviation
    degree: Literal["本科", "硕士", "博士"]
    kinds: list[Literal["学术", "专业"]] = ["学术", "专业"]  # the degree types this profile serves

    @model_validator(mode="after")
    def _check(self):
        if not self.names or not all(n.strip() for n in self.names):
            raise ValueError("names 至少写一个学校名，不能有空的")
        if not self.kinds:
            raise ValueError("kinds 至少写一个：学术、专业")
        return self


class Profile(_Model):
    school: str
    name: str
    match: Optional[Match] = None
    page: Page
    fonts: Fonts
    header: HeaderCfg
    page_numbers: PageNumbers
    parts: dict[str, PartTitles]
    front_order: list[str]
    back_order: list[str]
    labels: Labels
    numbering: Numbering
    styles: dict[str, StyleSpec]
    references: References
    table: TableCfg
    equation: EquationCfg
    toc: TocCfg
    declaration_file: str
    declaration: Optional[Declaration] = None  # filled in by load_profile

    @model_validator(mode="after")
    def _check(self):
        missing = [k for k in PART_KEYS if k not in self.parts]
        if missing:
            raise ValueError(f"parts 缺少 {missing}")
        extra = [k for k in self.parts if k not in PART_KEYS]
        if extra:
            raise ValueError(f"parts 里有不认识的键 {extra}")
        missing = [k for k in STYLE_KEYS if k not in self.styles]
        if missing:
            raise ValueError(f"styles 缺少 {missing}")
        extra = [k for k in self.styles if k not in STYLE_KEYS and k not in OPTIONAL_STYLES]
        if extra:
            raise ValueError(f"styles 里有不认识的键 {extra}")
        for order, allowed, label in (
            (self.front_order, FRONT_PARTS, "front_order"),
            (self.back_order, BACK_PARTS, "back_order"),
        ):
            core = [k for k in order if k not in MOVABLE_PARTS]
            if sorted(core) != sorted(k for k in allowed if k not in MOVABLE_PARTS):
                raise ValueError(f"{label} 必须恰好包含 {[k for k in allowed if k not in MOVABLE_PARTS]} 各一次")
        for key in MOVABLE_PARTS:
            places = self.front_order.count(key) + self.back_order.count(key)
            if places != 1:
                raise ValueError(f"{key} 要在 front_order 或 back_order 里出现一次，现在是 {places} 次")
            if key in self.front_order and self.front_order[0] != key:
                raise ValueError(f"{key} 放在 front_order 里时要排第一个（紧跟封面，不编页码）")
        limit = self.page.text_width.mm() + 0.5
        for key, style in self.styles.items():
            for tab in style.tabs:
                if tab.pos.mm() > limit:
                    raise ValueError(
                        f"styles.{key} 的制表位 {tab.pos.mm():.1f}mm 超出版心宽度 {limit - 0.5:.1f}mm"
                    )
        if self.header.right_tab is not None and self.header.right_tab.mm() > limit:
            raise ValueError("header.right_tab 超出版心宽度")
        if not 0 < self.equation.min_number_width.mm() < self.page.text_width.mm() / 3:
            raise ValueError("equation.min_number_width 必须大于 0，且小于版心宽度的三分之一")
        if len(self.table.symbol_widths) != 3:
            raise ValueError("table.symbol_widths 必须是三列（符号、含义、单位）")
        return self

    @property
    def declaration_in_front(self) -> bool:
        """The declaration page comes right after the cover, before the abstract, and has no page number."""
        return "declaration" in self.front_order

    @property
    def title_spacer(self) -> bool:
        """Whether an empty paragraph (styles.title_spacer) goes above every level-1 title."""
        return "title_spacer" in self.styles

    def style_key(self, key: str) -> str:
        """``key`` itself, or for an optional style the profile leaves out, the style used in its place."""
        while key not in self.styles and key in OPTIONAL_STYLES:
            key = OPTIONAL_STYLES[key]
        return key

    def cjk_font(self, spec: StyleSpec) -> str:
        if spec.font == "heading":
            return self.fonts.cjk_heading
        if spec.font == "body":
            return self.fonts.cjk_body
        return spec.font

    @property
    def declaration_toc_entry(self) -> Optional[str]:
        for fragment in self.declaration.fragments if self.declaration else []:
            if isinstance(fragment, DeclTitle) and fragment.toc_entry:
                return fragment.toc_entry
        return None

    # ----- helpers used by the layout code ---------------------------------
    def font_pt(self, style_key: str) -> float:
        return self.styles[style_key].size

    def twips(self, length: Length, style_key: str | None = None) -> int:
        """Convert a length to twips; character units use the style's font size."""
        font = self.styles[style_key].size if style_key else None
        return length.twips(font)

    def part_header(self, key: str) -> str:
        return self.parts[key].header_text


# ---------------------------------------------------------------------------
# Loading with key paths and line numbers in error messages
# ---------------------------------------------------------------------------


@dataclass
class ProfileIssue:
    key: str
    line: Optional[int]
    message: str


class ProfileError(Exception):
    def __init__(self, path: Path, issues: list[ProfileIssue]):
        self.path = path
        self.issues = issues
        lines = []
        for i in issues:
            where = f"{path.name}:{i.line}" if i.line else path.name
            lines.append(f"{where}: {i.key or '(根)'}: {i.message}")
        super().__init__("\n".join(lines))


def _line_of(root: yaml.Node, loc: tuple) -> Optional[int]:
    node = root
    for key in loc:
        if isinstance(node, yaml.MappingNode):
            for k, v in node.value:
                if k.value == str(key):
                    node = v
                    break
            else:
                break
        elif isinstance(node, yaml.SequenceNode) and isinstance(key, int):
            if key >= len(node.value):
                break
            node = node.value[key]
        else:
            break
    return node.start_mark.line + 1


def _validate(model, path: Path, text: str):
    try:
        data = yaml.safe_load(text)
    except yaml.YAMLError as exc:
        mark = getattr(exc, "problem_mark", None)
        raise ProfileError(
            path, [ProfileIssue("", mark.line + 1 if mark else None, f"YAML 语法错误：{exc}")]
        ) from exc
    root = yaml.compose(text)
    try:
        return model.model_validate(data)
    except ValidationError as exc:
        issues = []
        for err in exc.errors():
            loc = tuple(err["loc"])
            msg = err["msg"].removeprefix("Value error, ")
            if err["type"] == "missing":
                msg = "缺少必填项"
            elif err["type"] == "extra_forbidden":
                msg = "不认识的键"
            issues.append(
                ProfileIssue(".".join(str(p) for p in loc), _line_of(root, loc), msg)
            )
        raise ProfileError(path, issues) from exc


def schools_dir() -> Path:
    """Directory that holds ``<school>/<degree>/profile.yaml`` (degree: bachelor, master or phd).

    A wheel ships it as package data (``paiban_gou/schools``); a source
    checkout keeps it next to ``src``.
    """
    packaged = Path(__file__).resolve().parent / "schools"
    if packaged.is_dir():
        return packaged
    return Path(__file__).resolve().parents[2] / "schools"


def load_profile(school: str | Path) -> Profile:
    """Load a profile by its key (``bigc/master``, or an old one such as ``bigc``), by plain words (``北京印刷学院专硕``, see paiban_gou.schools)
    or by path to a profile.yaml."""
    candidate = Path(school)
    if candidate.suffix in (".yaml", ".yml"):
        path = candidate
        if not path.is_file():
            raise ProfileError(path, [ProfileIssue("", None, "找不到配置文件")])
    else:
        from paiban_gou.schools import resolve  # the plain-words lookup reads the shipped profiles

        path = resolve(str(school))
    profile = _validate(Profile, path, path.read_text(encoding="utf-8"))
    decl_path = path.parent / profile.declaration_file
    if not decl_path.is_file():
        raise ProfileError(path, [ProfileIssue("declaration_file", None, f"找不到 {decl_path.name}")])
    profile.declaration = _validate(Declaration, decl_path, decl_path.read_text(encoding="utf-8"))
    return profile
