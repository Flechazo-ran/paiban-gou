"""Markdown -> blocks with roles -> structure.json.

``parse_markdown`` is shared by ``analyze`` (writes structure.json) and by
``build`` (re-parses the source, then applies the roles stored in structure.json).
Block ``index`` is the 1-based line number of the block in the Markdown file; for
front matter items it is the line of the key plus the paragraph number.
"""
from __future__ import annotations

import os
import re
import urllib.parse
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

import yaml
from markdown_it import MarkdownIt
from markdown_it.token import Token
from mdit_py_plugins.attrs import attrs_plugin
from mdit_py_plugins.dollarmath import dollarmath_plugin
from mdit_py_plugins.footnote import footnote_plugin
from mdit_py_plugins.front_matter import front_matter_plugin

from paiban_gou.errors import MarkdownError, refuse_overwrite
from paiban_gou.layout.citations import CITATION_RE
from paiban_gou.structure import Block, Options, Structure, StructureError, save_structure, sha256_of

ID = r"[A-Za-z0-9_-]+"
_ID_RULE = "id 只能用字母、数字、下划线、连字符"
XREF_RE = re.compile(rf"\[@(fig|tbl|eq):({ID})\]")
_CAPTION_RE = re.compile(rf"^Table:\s*(?P<cap>.*?)\s*(?:\{{#tbl:(?P<id>{ID})(?P<attrs>[^}}]*)\}})?\s*$")
_EQ_TAIL_RE = re.compile(rf"^\s*(?:\{{#eq:(?P<id>{ID})\}})?\s*$")
APPENDIX_RE = re.compile(r"^附录\s*([A-Z]|[1-9]\d?)(?:\s+(.*\S))?\s*$")  # 附录A 标题, 附录1 标题
_REF_LABEL_RE = re.compile(r"^\[(\d+)\]\s*")
_PLACEHOLDER = "THESISEQ{}END"
_PLACEHOLDER_RE = re.compile(r"THESISEQ(\d+)END")
_FOOTNOTE_LEFTOVER_RE = re.compile(r"\[\^[^\]]+\]")
_XREF_LEFTOVER_RE = re.compile(r"\[@[^\]]*\]?")
_IMAGE_LEFTOVER_RE = re.compile(r"!\[[^\]]*\]\(")


@dataclass
class MdCell:
    tokens: list[Token]
    text: str
    colspan: int = 1
    vmerge: Optional[str] = None  # "restart" | "continue"


@dataclass
class MdBlock:
    index: int
    kind: str  # paragraph | table | figure | equation
    role: str
    text: str
    level: int = 0  # list nesting depth (0 = outermost)
    number: int = 0  # list item number / explicit [n] of a reference
    tokens: list[Token] = field(default_factory=list)  # inline children
    in_list: bool = False  # written inside a list (a later paragraph of an item is a "body" that stays in it)
    # figure
    src: Optional[Path] = None
    ident: Optional[str] = None
    # table
    rows: list[list[MdCell]] = field(default_factory=list)
    header_rows: int = 1
    # equation
    latex: str = ""
    # table caption
    caption: str = ""


@dataclass
class ParsedMarkdown:
    path: Path
    lists: list[str]
    blocks: list[MdBlock]
    footnotes: dict[str, list[Token]]  # label -> inline tokens
    unreferenced_footnotes: list[str] = field(default_factory=list)  # defined, but no "[^label]" anywhere


def make_parser() -> MarkdownIt:
    return (
        MarkdownIt("commonmark", {"html": False})
        .enable("table")
        .use(front_matter_plugin)
        .use(footnote_plugin)
        .use(dollarmath_plugin, allow_space=False, double_inline=False)
        .use(attrs_plugin, spans=False, allowed=["id"])
    )


def _short(text: str, limit: int = 40) -> str:
    text = " ".join(text.split())
    return text if len(text) <= limit else text[: limit - 1] + "…"


# ----- display equations ($$ ... $$ {#eq:id}) ---------------------------------

def _extract_equations(lines: list[str]) -> tuple[list[str], list[tuple[int, str, Optional[str]]]]:
    """Replace each display equation with a one-line placeholder (same line count)."""
    out = list(lines)
    found: list[tuple[int, str, Optional[str]]] = []
    in_fence = False
    i = 0
    while i < len(lines):
        stripped = lines[i].strip()
        if stripped.startswith("```"):
            in_fence = not in_fence
        if in_fence or not stripped.startswith("$$"):
            i += 1
            continue
        first = stripped[2:]
        chunks, end = [], i
        if "$$" in first:
            head, tail = first.split("$$", 1)
            chunks.append(head)
        else:
            chunks.append(first)
            end = i + 1
            while end < len(lines) and "$$" not in lines[end]:
                chunks.append(lines[end])
                end += 1
            if end >= len(lines):
                raise MarkdownError(i + 1, "公式的结束符 $$ 没有找到")
            head, tail = lines[end].split("$$", 1)
            chunks.append(head)
        match = _EQ_TAIL_RE.match(tail)
        if not match:
            raise MarkdownError(end + 1, f"公式结束符 $$ 后面只能写 {{#eq:标识}}；{_ID_RULE}")
        found.append((i + 1, "\n".join(chunks).strip(), match.group("id")))
        out[i] = _PLACEHOLDER.format(len(found) - 1)
        for k in range(i + 1, end + 1):
            out[k] = ""
        i = end + 1
    return out, found


# ----- front matter ------------------------------------------------------------

_FM_KEYS = (("abstract", "abstract"), ("keywords", "keywords"),
            ("abstract_en", "abstract_en"), ("keywords_en", "keywords_en"))


def _key_line(content_lines: list[str], key: str, offset: int) -> int:
    for i, line in enumerate(content_lines):
        if re.match(rf"^{key}\s*:", line):
            return offset + i + 1
    return offset + 1


def _paragraph_lines(content_lines: list[str], key: str, offset: int) -> list[int]:
    """Physical file line of the first line of each paragraph of the value of ``key``."""
    start = next((i for i, line in enumerate(content_lines) if re.match(rf"^{key}\s*:", line)), None)
    if start is None:
        return []
    end = next((j for j in range(start + 1, len(content_lines)) if re.match(r"^[^\s#]", content_lines[j])),
               len(content_lines))
    first = content_lines[start].split(":", 1)[1].strip()
    inline = bool(first) and not re.fullmatch(r"[|>][+-]?\d*", first)  # text on the key line itself
    lines = [offset + start + 1] if inline else []
    after_blank = not inline
    for idx in range(start + 1, end):
        if not content_lines[idx].strip():
            after_blank = True
        elif after_blank:
            lines.append(offset + idx + 1)
            after_blank = False
    return lines


def _front_matter_blocks(parser: MarkdownIt, token: Token) -> tuple[list[MdBlock], list[str]]:
    offset = token.map[0] + 1  # 1-based file line of the first content line, minus one
    content = token.content
    try:
        meta = yaml.safe_load(content) or {}
    except yaml.YAMLError as exc:
        mark = getattr(exc, "problem_mark", None)
        raise MarkdownError(offset + (mark.line if mark else 0) + 1, f"文件开头的元数据区不是合法的 YAML：{exc}") from exc
    if not isinstance(meta, dict):
        raise MarkdownError(offset + 1, "文件开头的元数据区必须是键值对")
    unknown = sorted(set(meta) - {k for k, _ in _FM_KEYS} - {"lists", "title"})
    if unknown:
        raise MarkdownError(offset + 1, f"元数据区里有不认识的键：{unknown}")
    content_lines = content.split("\n")
    blocks: list[MdBlock] = []
    for key, role in _FM_KEYS:
        if not meta.get(key):
            continue  # a missing abstract or keywords line is allowed: the build writes a placeholder for it
        line = _key_line(content_lines, key, offset)
        value = meta[key]
        if role.startswith("keywords"):
            if isinstance(value, str):
                words = re.split(r"[;；]", value)
            elif isinstance(value, list) and all(isinstance(w, (str, int, float)) for w in value):
                words = [str(w) for w in value]
            else:
                raise MarkdownError(line, f"{key} 要写成一行文字（用分号分隔）或一个列表")
            words = [w.strip() for w in words if w.strip()]
            if not words:
                raise MarkdownError(line, f"{key} 不能为空")
            blocks.append(MdBlock(line, "paragraph", role, "；".join(words), tokens=[_plain(w) for w in words]))
        else:
            if not isinstance(value, str):
                raise MarkdownError(line, f"{key} 要写成文字；分多段时用 | 的多行写法，段与段之间空一行")
            paragraphs = [p.strip() for p in re.split(r"\n\s*\n", value) if p.strip()]
            starts = _paragraph_lines(content_lines, key, offset)
            if len(starts) != len(paragraphs):
                raise MarkdownError(line, f"{key} 的写法太特殊，没法确定每一段在第几行：请改用 {key}: | 加缩进的多行写法")
            for n, para in enumerate(paragraphs):
                children = parser.parseInline(" ".join(para.split("\n")))[0].children
                para_line = starts[n]
                blocks.append(MdBlock(para_line, "paragraph", role, _short(para), tokens=children))
    lists = meta.get("lists")
    lists = [] if lists is None else lists  # an empty value is fine; 0, false and "" are type errors
    allowed = ("figures", "tables", "symbols")
    if not isinstance(lists, list) or any(not isinstance(x, str) or x not in allowed for x in lists):
        raise MarkdownError(_key_line(content_lines, "lists", offset), "lists 要写成列表，只能取 figures、tables、symbols，例如 lists: [figures, tables]")
    return blocks, list(lists)


def _plain(text: str) -> Token:
    token = Token("text", "", 0)
    token.content = text
    return token


# ----- body --------------------------------------------------------------------

class _Walker:
    """Turn markdown-it block tokens into :class:`MdBlock` objects."""

    def __init__(self, parser: MarkdownIt, tokens: list[Token], equations, base_dir: Path,
                 lines: list[str]):
        self.parser = parser
        self.lines = lines  # the source lines, to count the cells a table row really has
        self.tokens = tokens
        self.equations = equations
        self.base_dir = base_dir
        self.blocks: list[MdBlock] = []
        self.footnotes: dict[str, list[Token]] = {}
        self.section = "chapter"  # chapter | references | appendix | acknowledgement | symbols
        self.have_chapter = False
        self.pending_caption: Optional[MdBlock] = None
        self.symbols_heading: Optional[int] = None  # line of an "# 主要符号说明" still waiting for its table

    # -- helpers
    @staticmethod
    def _line(token: Token) -> int:
        return token.map[0] + 1

    def _check_inline(self, inline: Token, line: int, *, heading: bool = False,
                      allow_image: bool = False) -> list[Token]:
        children = inline.children or []
        child_line = line  # the physical line of the child: soft and hard breaks start a new one
        for child in children:
            if child.type in ("softbreak", "hardbreak"):
                child_line += 1
            # only plain text: "$a[1]$" (formula) and "`arr[1]`" (code) are not citations
            if heading and child.type == "text" and CITATION_RE.search(child.content):
                raise MarkdownError(line, "各级标题里不能有引用标注")
            if child.type == "text" and _IMAGE_LEFTOVER_RE.search(child.content):
                raise MarkdownError(child_line, "这里的 ![…](…) 没有被识别成图片：路径含空格请用 <路径> 包起来，"
                                                "例如 ![图题](<图 片/a.png>){#fig:标识}")
            if child.type == "text":
                leftover = _XREF_LEFTOVER_RE.search(XREF_RE.sub("", child.content))
                if leftover:
                    raise MarkdownError(child_line, f"交叉引用 {leftover.group(0)} 写法不对：要写成 [@fig:标识]、[@tbl:标识] 或 "
                                                    "[@eq:标识]，标识只能用字母、数字、下划线、连字符")
            if child.type == "text":
                note = _FOOTNOTE_LEFTOVER_RE.search(child.content)
                if note:
                    raise MarkdownError(child_line, f"脚注标记 {note.group(0)} 没有对应的脚注定义")
            if child.type == "image" and not allow_image:
                raise MarkdownError(line, "图片必须单独成段，不能写在文字中间")
        return children

    def _add(self, block: MdBlock) -> MdBlock:
        self.blocks.append(block)
        return block

    # -- entry
    def run(self) -> None:
        tokens, i = self.tokens, 0
        while i < len(tokens):
            tok = tokens[i]
            if tok.type == "front_matter":
                i += 1
            elif tok.type == "heading_open":
                self._heading(tokens[i + 1], int(tok.tag[1]), self._line(tok))
                i += 3
            elif tok.type == "paragraph_open":
                i = self._paragraph(i)
            elif tok.type == "table_open":
                i = self._table(i)
            elif tok.type in ("bullet_list_open", "ordered_list_open"):
                i = self._list(i, 0)
            elif tok.type == "footnote_block_open":
                i = self._footnotes(i)
            else:
                what = {"fence": "代码块", "code_block": "代码块", "blockquote_open": "引用块",
                        "hr": "分隔线", "html_block": "HTML"}.get(tok.type, tok.type)
                raise MarkdownError(self._line(tok) if tok.map else None, f"暂不支持 {what}")
        self._close_symbols()
        if self.pending_caption is not None:
            raise MarkdownError(self.pending_caption.index, "表题（Table: …）后面必须紧跟一张表格")

    def _close_symbols(self) -> None:
        if self.symbols_heading is not None:
            raise MarkdownError(self.symbols_heading, "「# 主要符号说明」下面必须有一张三列表格（符号、含义、单位）；不需要这张表就把标题删掉")

    # -- headings
    # "3 种方法" is a title that starts with a count, not a hand-written number: a measure word follows
    _HAND_NUMBERED = re.compile(r"^(?:第\s*[\d一二三四五六七八九十]+\s*章|\d+(?:\.\d+)*(?:\s(?!\s*[种个类项步次条级阶维层组位])|、|\.\s))")

    def _heading(self, inline: Token, level: int, line: int) -> None:
        self._close_symbols()
        text = inline.content.strip()
        children = self._check_inline(inline, line, heading=True)
        if level > 3:
            raise MarkdownError(line, "只支持到三级标题（###）")
        if level == 1:
            role = self._level1_role(text, line)
        else:
            if self.section != "chapter":
                raise MarkdownError(line, "参考文献、附录、致谢、主要符号说明下面不能再分二级、三级标题")
            if not self.have_chapter:
                raise MarkdownError(line, "二级标题之前必须先有一级标题（#）")
            role = f"heading_{level}"
        if role in ("heading_1", "heading_2", "heading_3") and self._HAND_NUMBERED.match(text):
            raise MarkdownError(line, f"标题「{text}」不要手写编号，程序会自动编号")
        self._add(MdBlock(line, "paragraph", role, text, level=level, tokens=children))

    def _level1_role(self, text: str, line: int) -> str:
        if text in ("摘要", "ABSTRACT", "目录"):
            raise MarkdownError(line, f"「{text}」不用写成标题：摘要和 ABSTRACT 写在文件开头的元数据区，目录由程序生成")
        appendix = APPENDIX_RE.match(text)
        table = {
            "结论": ("conclusion", "chapter"),
            "结论与展望": ("conclusion", "chapter"),
            "总结与展望": ("conclusion", "chapter"),
            "参考文献": ("references_heading", "references"),
            "致谢": ("acknowledgement", "acknowledgement"),
            "主要符号说明": ("heading_1", "symbols"),
        }
        if text in table:
            role, self.section = table[text]
            if text == "主要符号说明":
                self.symbols_heading = line
        elif appendix:
            role, self.section = "appendix_heading", "appendix"
        else:
            role, self.section = "heading_1", "chapter"
        if self.section == "chapter":
            self.have_chapter = True
        return role

    # -- paragraphs
    def _paragraph(self, i: int) -> int:
        tokens = self.tokens
        inline = tokens[i + 1]
        line = self._line(tokens[i])
        text = inline.content.strip()
        children = self._check_inline(inline, line, allow_image=True)
        found = _PLACEHOLDER_RE.search(text)
        if found:
            if text != found.group(0):
                raise MarkdownError(line, "公式前后各空一行，公式所在的行里不能夹带文字")
            eq_line, latex, ident = self.equations[int(found.group(1))]
            if not latex:
                raise MarkdownError(eq_line, "公式是空的")
            self._add(MdBlock(eq_line, "equation", "equation", _short(latex), latex=latex, ident=ident))
            return i + 3
        if any(c.type == "image" for c in children):
            self._figure(children, line)
            return i + 3
        if text.startswith("Table:"):
            self._table_caption(text, children, line, tokens[i + 3] if i + 3 < len(tokens) else None)
            return i + 3
        self._require_chapter(line)
        if self.section == "symbols":
            raise MarkdownError(line, "「主要符号说明」下面只能放一张表格")
        if self.section == "references":
            self._reference_entries(children, line)
        else:
            self._add(MdBlock(line, "paragraph", "body", _short(text), tokens=children))
        return i + 3

    def _reference_entries(self, children: list[Token], line: int) -> None:
        """One paragraph may hold several "[n] ..." lines; every soft break starts a new entry."""
        groups: list[list[Token]] = [[]]
        for child in children:
            if child.type == "softbreak":
                groups.append([])
            else:
                groups[-1].append(child)
        for n, group in enumerate(groups):
            if not group:
                continue
            number = 0
            if group[0].type == "text":
                label = _REF_LABEL_RE.match(group[0].content)
                if label:
                    number = int(label.group(1))
                    group[0].content = group[0].content[label.end():]
            text = "".join(t.content for t in group if t.type == "text")
            self._add(MdBlock(line + n, "paragraph", "reference_item", _short(text), number=number, tokens=group))

    def _require_chapter(self, line: int) -> None:
        if self.section == "chapter" and not self.have_chapter:
            raise MarkdownError(line, "正文必须写在某个一级标题（#）下面")

    def _figure(self, children: list[Token], line: int) -> None:
        if len(children) == 2 and children[1].type == "text" and re.fullmatch(r"\{[^{}]*\}", children[1].content.strip()):
            parts = children[1].content.strip()[1:-1].split()
            names = [x.split("=")[0] for x in parts if not x.startswith("#")] or parts
            raise MarkdownError(line, f"图片不支持的属性 {'、'.join(names)}：花括号里目前只能写 {{#fig:标识}}")
        if len(children) != 1:
            raise MarkdownError(line, "图片必须单独成段：![图题](路径){#fig:标识}")
        img = children[0]
        self._require_chapter(line)
        if self.section in ("symbols", "references"):
            raise MarkdownError(line, "这里不能放图")
        alt = img.content.strip()
        if not alt:
            raise MarkdownError(line, "图缺少图题，写在 ![ ] 里面")
        # markdown-it percent-encodes the path ("中文.png" -> "%E4%B8%AD..."); undo it for the file system
        src = urllib.parse.unquote(str(img.attrGet("src") or ""))
        if re.match(r"^[a-z]+://", src):
            raise MarkdownError(line, "图片路径必须是本地文件，相对于 Markdown 文件所在目录")
        path = (self.base_dir / src).resolve()
        if not path.is_file():
            raise MarkdownError(line, f"找不到图片 {src}")
        ident = img.attrGet("id")
        if ident is not None:
            if not re.fullmatch(rf"fig:{ID}", str(ident)):
                raise MarkdownError(line, f"图的标识要写成 {{#fig:名称}}；{_ID_RULE}")
            ident = str(ident)[4:]
        self._add(MdBlock(line, "figure", "figure", alt, src=path, ident=ident, caption=alt, tokens=list(img.children or [])))

    @staticmethod
    def _caption_tokens(children: list[Token]) -> list[Token]:
        """The caption's inline tokens without the leading "Table:" and the trailing "{#tbl:…}"."""
        tokens = list(children)
        if tokens and tokens[0].type == "text":
            tokens[0].content = re.sub(r"^Table:\s*", "", tokens[0].content)
        if tokens and tokens[-1].type == "text":
            tokens[-1].content = re.sub(r"\s*\{#tbl:[^}]*\}\s*$", "", tokens[-1].content)
            if not tokens[-1].content:
                tokens.pop()
        return tokens

    def _table_caption(self, text: str, children: list[Token], line: int, following: Optional[Token]) -> None:
        match = _CAPTION_RE.match(text)
        if not match or not match.group("cap"):
            raise MarkdownError(line, "表题要写成：Table: 表题 {#tbl:标识}")
        if re.search(r"\{#tbl:", match.group("cap")):  # an id the pattern above could not take
            raise MarkdownError(line, f"表的标识要写成 {{#tbl:名称}}；{_ID_RULE}")
        if following is None or following.type != "table_open":
            raise MarkdownError(line, "表题（Table: …）后面必须紧跟一张表格")
        attrs = match.group("attrs") or ""
        header = re.search(r"\bheader=(\d+)", attrs)
        rest = re.sub(r"\bheader=\d+", "", attrs).strip()
        if rest:
            raise MarkdownError(line, f"表题花括号里不认识的内容：{rest}")
        block = MdBlock(
            line, "paragraph", "table_caption", match.group("cap"),
            ident=match.group("id"), caption=match.group("cap"), tokens=self._caption_tokens(children),
            header_rows=int(header.group(1)) if header else 1,
        )
        self._require_chapter(line)
        self.pending_caption = self._add(block)

    # -- tables
    def _table(self, i: int) -> int:
        tokens = self.tokens
        line = self._line(tokens[i])
        j = i
        rows: list[list[MdCell]] = []
        row_lines: list[int] = []
        while tokens[j].type != "table_close":
            tok = tokens[j]
            if tok.type == "tr_open":
                rows.append([])
                row_line = self._line(tok)
                row_lines.append(row_line)
            elif tok.type in ("th_open", "td_open"):
                inline = tokens[j + 1]
                self._check_inline(inline, row_line)
                rows[-1].append(MdCell(inline.children or [], inline.content.strip()))
            j += 1
        self._check_row_widths(row_lines)
        caption = self.pending_caption
        self.pending_caption = None
        if self.section == "symbols":
            if caption is not None:
                raise MarkdownError(line, "主要符号说明表不需要表题")
            if any(b.role == "symbol_table" for b in self.blocks):
                raise MarkdownError(line, "主要符号说明下只能放一张表格")
            if len(rows[0]) != 3:
                raise MarkdownError(line, "主要符号说明表必须是三列：符号、含义、单位")
            self.symbols_heading = None
            self._add(MdBlock(line, "table", "symbol_table", _short(" ".join(c.text for c in rows[0])), rows=rows))
            return j + 1
        if caption is None:
            raise MarkdownError(line, "表格上方必须有一行表题：Table: 表题 {#tbl:标识}")
        if not 1 <= caption.header_rows < len(rows):
            raise MarkdownError(caption.index, f"header={caption.header_rows} 超出范围：表头行数要至少 1 行，并且小于总行数 {len(rows)}")
        self._merge_header_cells(rows, caption.header_rows, line)
        self._add(MdBlock(line, "table", "table", _short(caption.caption), rows=rows, header_rows=caption.header_rows))
        return j + 1

    _UNESCAPED_PIPE = re.compile(r"(?<!\\)\|")

    def _cells_in_source(self, line: int) -> int:
        text = self.lines[line - 1].strip()
        text = text[1:] if text.startswith("|") else text
        text = text[:-1] if text.endswith("|") and not text.endswith("\\|") else text
        return len(self._UNESCAPED_PIPE.split(text))

    def _check_row_widths(self, row_lines: list[int]) -> None:
        """markdown-it silently drops the cells a row has beyond the header; count them in the source."""
        expected = self._cells_in_source(row_lines[0])
        for line in row_lines[1:]:
            found = self._cells_in_source(line)
            if found != expected:
                raise MarkdownError(line, f"这一行有 {found} 个单元格，表头是 {expected} 列：每一行都要有 {expected} 个单元格")

    @staticmethod
    def _merge_header_cells(rows: list[list[MdCell]], header_rows: int, line: int) -> None:
        """In header rows, a cell "<" joins the cell on its left and "^" the cell above."""
        for r in range(header_rows):
            merged: list[MdCell] = []
            for cell in rows[r]:
                if cell.text == "<":
                    if not merged:
                        raise MarkdownError(line, "表头第一列的单元格不能写 <")
                    merged[-1].colspan += 1
                else:
                    merged.append(cell)
            rows[r] = merged
        for r in range(1, header_rows):
            above, col = {}, 0
            for cell in rows[r - 1]:
                above[col] = cell
                col += cell.colspan
            col = 0
            for cell in rows[r]:
                if cell.text == "^":
                    origin = above.get(col)
                    if origin is None or origin.colspan != cell.colspan:
                        raise MarkdownError(line, "表头里的 ^ 必须和正上方的单元格宽度一致")
                    if origin.vmerge is None:
                        origin.vmerge = "restart"
                    cell.vmerge = "continue"
                col += cell.colspan
        widths = {sum(c.colspan for c in row) for row in rows}
        if len(widths) != 1:
            raise MarkdownError(line, "表头合并后，各行的列数不一致")

    # -- lists
    def _list(self, i: int, depth: int) -> int:
        tokens = self.tokens
        i += 1
        number = 0
        while tokens[i].type not in ("bullet_list_close", "ordered_list_close"):
            if tokens[i].type != "list_item_open":
                raise MarkdownError(self._line(tokens[i]) if tokens[i].map else None, "列表里有暂不支持的内容")
            number += 1
            i += 1
            first = True
            while tokens[i].type != "list_item_close":
                tok = tokens[i]
                if tok.type == "paragraph_open":
                    inline, line = tokens[i + 1], self._line(tok)
                    children = self._check_inline(inline, line)
                    self._require_chapter(line)
                    if self.section == "symbols":
                        raise MarkdownError(line, "「主要符号说明」下面只能放一张表格")
                    if self.section == "references":
                        # "- [1] ..." works like a "[1] ..." line: the label is removed and checked
                        self._reference_entries(children, line)
                    else:
                        role = "list_item" if first else "body"
                        self._add(MdBlock(line, "paragraph", role, _short(inline.content), level=depth,
                                          number=number if role == "list_item" else 0, tokens=children,
                                          in_list=True))
                    first = False
                    i += 3
                elif tok.type in ("bullet_list_open", "ordered_list_open"):
                    i = self._list(i, depth + 1)
                else:
                    raise MarkdownError(self._line(tok) if tok.map else None, "列表里有暂不支持的内容")
            i += 1
        return i + 1

    # -- footnotes
    def _footnotes(self, i: int) -> int:
        tokens = self.tokens
        j, label, parts = i + 1, "", []
        while tokens[j].type != "footnote_block_close":
            tok = tokens[j]
            if tok.type == "footnote_open":
                label, parts = tok.meta["label"], []
            elif tok.type == "inline":
                line = tok.map[0] + 1 if tok.map else None
                children = self._check_inline(tok, line or 0)
                if any(c.type == "footnote_ref" for c in children):
                    raise MarkdownError(line, "脚注里不能再放脚注")
                if parts:
                    parts.append(_plain(" "))  # several paragraphs of one footnote are joined by a space
                parts.extend(children)
            elif tok.type == "footnote_close":
                self.footnotes[label] = parts
            j += 1
        return j + 1


# ----- whole document --------------------------------------------------------------

def parse_markdown(path: Path) -> ParsedMarkdown:
    try:
        text = path.read_text(encoding="utf-8-sig").replace("\r\n", "\n")  # -sig: tolerate a BOM
    except UnicodeDecodeError as exc:
        raise MarkdownError(None, f"文件不是 UTF-8 编码，请另存为 UTF-8（{path.name}）") from exc
    lines, equations = _extract_equations(text.split("\n"))
    parser = make_parser()
    env: dict = {}
    tokens = parser.parse("\n".join(lines), env)
    if not tokens or tokens[0].type != "front_matter":
        raise MarkdownError(1, "文件开头缺少元数据区：用 --- 包起来的 YAML，写 abstract、keywords、abstract_en、keywords_en（缺哪项，排版时补哪项的占位）")
    front, lists = _front_matter_blocks(parser, tokens[0])
    walker = _Walker(parser, tokens, equations, path.parent, lines)
    walker.run()
    blocks = front + walker.blocks
    has_symbols = any(b.role == "symbol_table" for b in blocks)
    if "symbols" in lists and not has_symbols:
        raise MarkdownError(1, "lists 里写了 symbols，但正文里没有「# 主要符号说明」表格")
    if has_symbols and "symbols" not in lists:
        lists.append("symbols")
    # markdown-it leaves a definition nobody references out of the token stream; its ref index stays -1
    unreferenced = [key[1:] for key, n in env.get("footnotes", {}).get("refs", {}).items() if n == -1]
    parsed = ParsedMarkdown(path, lists, blocks, walker.footnotes, unreferenced)
    validate(parsed)
    return parsed


def _xref_uses(block: MdBlock) -> list[tuple[str, str]]:
    texts: list[str] = [t.content for t in block.tokens if t.type == "text"]
    texts.append(block.caption)
    for row in block.rows:
        for cell in row:
            texts.extend(t.content for t in cell.tokens if t.type == "text")
    return [(m.group(1), m.group(2)) for t in texts for m in XREF_RE.finditer(t)]


def validate(parsed: ParsedMarkdown) -> None:
    """Cross-reference ids must exist and be unique; [n] labels must be in order."""
    defined: dict[tuple[str, str], int] = {}
    equations = [b for b in parsed.blocks if b.kind == "equation"]
    for b in parsed.blocks:
        kind = {"figure": "fig", "table_caption": "tbl", "equation": "eq"}.get(b.role)
        if kind and b.ident:
            if (kind, b.ident) in defined:
                raise MarkdownError(b.index, f"标识 {kind}:{b.ident} 重复（第 {defined[(kind, b.ident)]} 行已经用过）")
            defined[(kind, b.ident)] = b.index
    for b in parsed.blocks:
        for kind, ident in _xref_uses(b):
            if (kind, ident) not in defined:
                raise MarkdownError(b.index, f"引用了不存在的 {kind}:{ident}")
            if kind == "eq" and len(equations) < 2:
                raise MarkdownError(b.index, "全文只有一个公式时公式不编号，不能用 [@eq:…] 引用")
    position = 0
    for b in parsed.blocks:
        if b.role == "reference_item":
            position += 1
            if b.number and b.number != position:
                raise MarkdownError(b.index, f"参考文献编号应为 [{position}]，这里写的是 [{b.number}]")


def _block_to_structure(block_id: int, b: MdBlock) -> Block:
    return Block(id=block_id, kind=b.kind, index=b.index, role=b.role, text=b.text)


def analyze_markdown(source: Path, output: Path) -> Structure:
    refuse_overwrite(output, source)
    parsed = parse_markdown(source)
    output.parent.mkdir(parents=True, exist_ok=True)
    structure = Structure(
        source=Path(os.path.relpath(source.resolve(), output.resolve().parent)).as_posix(),
        sha256=sha256_of(source),
        options=Options(lists=parsed.lists),
        blocks=[_block_to_structure(n, b) for n, b in enumerate(parsed.blocks, start=1)],
    )
    save_structure(structure, output)
    return structure


_PARAGRAPH_ROLES = {"body", "list_item", "reference_item"}
_HEADING_ROLES = {"heading_1", "heading_2", "heading_3"}


def apply_structure(parsed: ParsedMarkdown, structure: Structure) -> list[MdBlock]:
    """Apply the (possibly edited) roles of ``structure`` and drop discarded blocks."""
    by_index = {b.index: b for b in structure.blocks}
    if len(by_index) != len(structure.blocks) or set(by_index) != {b.index for b in parsed.blocks}:
        raise StructureError("structure.json 的块和 Markdown 对不上，请重新运行 analyze")
    kept: list[MdBlock] = []
    for block in parsed.blocks:
        role = by_index[block.index].role
        if role != block.role:
            allowed = {block.role, "discard"}
            if block.role in _PARAGRAPH_ROLES:
                allowed |= _PARAGRAPH_ROLES
            if block.role in _HEADING_ROLES:
                allowed |= _HEADING_ROLES
            if role not in allowed:
                raise StructureError(f"第 {block.index} 行：不能把 {block.role} 改成 {role}")
            block.role = role
        if block.role != "discard":
            kept.append(block)
    _renumber_list_items(kept)
    return kept


def _renumber_list_items(blocks: list[MdBlock]) -> None:
    """Number every run of consecutive list items again, from 1.

    Roles may have been edited (a body turned into a list item, an item discarded), so the
    numbers the parser wrote are not trusted. ``blocks`` no longer holds discarded blocks,
    so they take no number. Any block that is not a list item ends the run, except a further
    paragraph of a list item, which belongs to the item.
    """
    counters: dict[int, int] = {}
    for block in blocks:
        if block.role != "list_item":
            if not (block.in_list and block.role == "body"):
                counters = {}
            continue
        block.number = counters.get(block.level, 0) + 1
        counters[block.level] = block.number
        for deeper in [d for d in counters if d > block.level]:
            del counters[deeper]
