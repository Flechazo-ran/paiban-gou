"""Render markdown-it inline tokens into runs.

Direct run formatting is limited to what carries meaning: bold, italic,
superscript (citations, footnote marks), red (failed LaTeX) and a monospace
font for inline code.
"""
from __future__ import annotations

from dataclasses import dataclass, field

from lxml import etree
from markdown_it.token import Token

from thesis_format.analyze.markdown_analyzer import XREF_RE
from thesis_format.errors import MarkdownError
from thesis_format.layout.citations import split_citations
from thesis_format.layout.equations import math_nodes
from thesis_format.layout.footnotes import FootnoteCollector
from thesis_format.layout.xmlutil import el, text_run
from thesis_format.report import BuildWarning

CODE_FONT = "Courier New"


@dataclass
class InlineContext:
    refs: dict[str, str]          # "fig:id" -> "图1-1"
    footnote_tokens: dict[str, list[Token]]  # markdown label -> inline tokens of the footnote
    collector: FootnoteCollector
    warnings: list[BuildWarning]
    source_name: str = ""
    used_footnotes: set[str] = field(default_factory=set)  # labels of the footnotes that were referenced

    def where(self, line: int) -> str:
        return f"{self.source_name}:{line}" if self.source_name else f"第 {line} 行"


@dataclass
class _Marks:
    bold: int = 0
    italic: int = 0


def _text(p: etree._Element, text: str, marks: _Marks, ctx: InlineContext, line: int,
          *, citations: bool) -> None:
    """Plain text with ``[@kind:id]`` cross references and (optionally) citation marks."""
    pos = 0
    for match in XREF_RE.finditer(text):
        _plain(p, text[pos:match.start()], marks, citations)
        key = f"{match.group(1)}:{match.group(2)}"
        if key not in ctx.refs:
            raise MarkdownError(line, f"引用了没有编号的 {key}")
        p.append(text_run(ctx.refs[key], bold=bool(marks.bold), italic=bool(marks.italic)))
        pos = match.end()
    _plain(p, text[pos:], marks, citations)


def _plain(p: etree._Element, text: str, marks: _Marks, citations: bool) -> None:
    if not text:
        return
    pieces = split_citations(text) if citations else [(text, False)]
    for piece, is_citation in pieces:
        p.append(text_run(piece, bold=bool(marks.bold), italic=bool(marks.italic), superscript=is_citation))


def render_inline(p: etree._Element, tokens: list[Token], ctx: InlineContext, line: int,
                  *, citations: bool = True) -> None:
    """Append the runs for ``tokens`` to paragraph ``p``."""
    marks = _Marks()
    last_char = ""
    for tok in tokens:
        kind = tok.type
        if kind == "text":
            _text(p, tok.content, marks, ctx, line, citations=citations)
            last_char = tok.content[-1:] or last_char
        elif kind == "softbreak":
            # a line break inside a paragraph: Chinese text needs no space, Latin text does
            if last_char and last_char.isascii() and not last_char.isspace():
                p.append(text_run(" "))
        elif kind == "hardbreak":
            p.append(el("r", el("br")))
        elif kind == "strong_open":
            marks.bold += 1
        elif kind == "strong_close":
            marks.bold -= 1
        elif kind == "em_open":
            marks.italic += 1
        elif kind == "em_close":
            marks.italic -= 1
        elif kind == "code_inline":
            p.append(text_run(tok.content, font=CODE_FONT))
        elif kind in ("link_open", "link_close"):
            continue
        elif kind == "math_inline":
            nodes, _ = math_nodes(tok.content, display=False, location=ctx.where(line), warnings=ctx.warnings)
            for node in nodes:
                p.append(node)
        elif kind == "footnote_ref":
            label = tok.meta["label"]
            ctx.used_footnotes.add(label)
            if label not in ctx.footnote_tokens:
                raise MarkdownError(line, f"脚注 [^{label}] 没有定义")
            body = el("p")  # footnotes keep bold, italic, inline formulas and the same citation rule
            render_inline(body, ctx.footnote_tokens[label], ctx, line, citations=True)
            p.append(ctx.collector.reference_run(ctx.collector.add(list(body))))
        else:
            raise MarkdownError(line, f"行内内容暂不支持：{kind}")


def plain_text(tokens: list[Token]) -> str:
    """The text a reader sees, without Markdown marks: no ``**``, ``*`` or backticks.

    A formula keeps its LaTeX source (without the ``$``); a soft break becomes a space
    only between Latin characters, like in :func:`render_inline`.
    """
    out = ""
    for tok in tokens:
        if tok.type in ("text", "code_inline", "math_inline"):
            out += tok.content
        elif tok.type == "softbreak" and out[-1:].isascii() and not out[-1:].isspace():
            out += " "
    return out.strip()
