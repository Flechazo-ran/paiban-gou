"""Numbering check (spec 8, 3.3 rule 34): figure, table and formula numbers, references to them, hints before them."""
from __future__ import annotations

import re
import string

from paiban_gou.build.docx_renumber import normalize_label
from paiban_gou.refs import REF_RE, mask_placeholders, placeholders, ref_parts
from paiban_gou.check.context import Block, Context
from paiban_gou.check.report import ERROR, MANUAL, WARNING

_REFERENCING = {"body", "list_item", "abstract", "abstract_en"}  # "the text": a hint has to stand here
_SCANNED = _REFERENCING | {"figure_caption", "table_caption", "table", "symbol_table"}
_LOOSE_EQUATION = re.compile(r"[（(]\s*(?P<chapter>[A-Z]|\d+)\s*[-.－–—]\s*(?P<n>\d+)\s*[)）]")
#: a number written in other brackets, when the school counts formulas through the whole thesis: it stands at the end
#: of the block, so that "f(1)" inside a formula is not taken for one
_LOOSE_PLAIN_EQUATION = re.compile(r"[（(]\s*(?P<n>\d+)\s*[)）]\s*$")
#: any formula number at the end of a block, per chapter or plain: for a school that does not number formulas
_ANY_EQUATION_NUMBER = re.compile(r"[（(]\s*(?:[A-Z]\s*[-.－–—]\s*)?\d+(?:\s*[-.－–—]\s*\d+)?\s*[)）]\s*$")


def describe(fmt: str) -> tuple[str, str]:
    """A numbering format in words and with an example: ``（{chapter}-{n}）`` -> ("（章号-序号）", "（2-1）"),
    ``（{n}）`` -> ("（序号）", "（1）")."""
    return fmt.format(chapter="章号", n="序号", letter="字母"), fmt.format(chapter=2, n=1, letter="A")


def label_regex(fmt: str) -> re.Pattern:
    """A regular expression for a numbering format such as ``图{chapter}-{n}`` (groups ``chapter``, ``n``, ``letter``)."""
    parts = []
    for literal, name, _, _ in string.Formatter().parse(fmt):
        parts.append(re.escape(literal))
        if name == "chapter":
            parts.append(r"(?P<chapter>[A-Z]|\d+)")
        elif name == "n":
            parts.append(r"(?P<n>\d+)(?!\d)")
        elif name == "letter":
            parts.append(r"(?P<letter>[A-Z])")
    return re.compile("".join(parts))


class _Numbers:
    """Defined labels and the last number of each chapter (of the whole thesis, for a format without {chapter}), for one pass
    over the document."""

    def __init__(self, ctx: Context):
        n = ctx.profile.numbering
        self.ctx, self.n = ctx, n
        self.chapter_rx, self.appendix_rx = label_regex(n.chapter), label_regex(n.appendix)
        self.defined: set[str] = set()  # "图:3-1", "表:A-1", "式:2-1"
        self.last: dict[tuple[str, str], int] = {}
        self.captions: list[tuple[str, str, Block]] = []  # (kind character, label, block)

    def scope(self, block: Block, current: str | None) -> str | None:
        text = block.text.strip()
        if block.role in ("heading_1", "conclusion"):
            match = self.chapter_rx.match(text)
            return match.group("n") if match else current
        if block.role == "appendix_heading":  # 附录A -> "A"; 附录1 -> "A" too (its figures are 图A-1, see appendix_scope)
            match = self.appendix_rx.match(text)
            if not match:
                return current
            return match.groupdict().get("letter") or self.n.appendix_scope(int(match.group("n")))
        return current

    def take(self, block: Block, kind: str, fmt: str, label: str, chapter: str | None, number: int, scope: str | None) -> None:
        """Record one numbered object and report a wrong chapter, a duplicate, a gap.

        ``chapter`` is None for a format that counts through the whole thesis: there is no chapter to compare, and the
        numbers run on from the body into the appendices."""
        report = self.ctx.report
        counts = chapter if chapter is not None else ""
        key = f"{kind}:{normalize_label(label[len(kind):] if label.startswith(kind) else label)}"
        if chapter is not None and scope is not None and chapter != scope:
            report.add(ERROR, "numbering.wrong_chapter", f"{label} 出现在第 {scope} 章里，编号里的章号应为 {scope}", block.where)
        previous = self.last.get((kind, counts), 0)
        if key in self.defined:
            report.add(ERROR, "numbering.duplicate", f"{label} 重复出现", block.where)
        elif number != previous + 1:
            wanted = fmt.format(chapter=counts, n=previous + 1)
            code = "numbering.gap" if number > previous + 1 else "numbering.order"
            report.add(ERROR, code, f"{label} 的编号不连续：前面缺 {wanted}" if number > previous + 1
                       else f"{label} 的编号比前面的小，应按出现的顺序递增", block.where)
        self.defined.add(key)
        self.last[(kind, counts)] = max(previous, number)


def check_numbering(ctx: Context) -> None:
    if not ctx.has_roles:
        return
    state = _Numbers(ctx)
    n, report = ctx.profile.numbering, ctx.report
    captions = {"figure_caption": ("图", n.figure), "table_caption": ("表", n.table)}
    equation_rx = label_regex(n.equation) if n.equation is not None else None
    equations = [b for b in ctx.blocks if b.role == "equation"]
    scope = None
    label_end: dict[int, int] = {}  # block index -> where the caption's label ends
    for block in ctx.blocks:
        scope = state.scope(block, scope)
        if block.role in captions:
            kind, fmt = captions[block.role]
            _caption(ctx, state, block, kind, fmt, scope, label_end)
        elif block.role == "equation":
            _equation(ctx, state, block, equation_rx, scope, len(equations))
    _references(ctx, state, label_end)


def _caption(ctx: Context, state: _Numbers, block: Block, kind: str, fmt: str, scope, label_end: dict) -> None:
    report = ctx.report
    text = block.text.strip()
    match = label_regex(fmt).match(text)
    if not match:
        report.add(ERROR, "numbering.caption_format", f"{kind}题没有按「{describe(fmt)[0]}」的写法编号，如「{describe(fmt)[1]}」", block.where)
        return
    label_end[block.index] = match.end()
    state.take(block, kind, fmt, match.group(0), match.groupdict().get("chapter"), int(match.group("n")), scope)
    state.captions.append((kind, match.group(0), block))
    separator = ctx.profile.numbering.caption_separator
    rest = text[match.end():]
    if rest and not (rest.startswith(separator) and not rest[len(separator):].startswith((" ", "　"))):
        report.add(ERROR, "numbering.caption_separator", f"{kind}题的编号和题目之间应是 {len(separator)} 个空格", block.where)


def _equation(ctx: Context, state: _Numbers, block: Block, rx: re.Pattern | None, scope, total: int) -> None:
    report, fmt = ctx.report, ctx.profile.numbering.equation
    if fmt is None:  # the school does not number formulas: a number the draft has stays, and is pointed out
        found = _ANY_EQUATION_NUMBER.search(block.text)
        if found:
            state.defined.add(f"式:{normalize_label(found.group(0))}")  # the text may still cite it ("式(1)")
            report.add(MANUAL, "manual.equation_number_unrequired",
                       f"学校不要求公式编号，初稿里{block.where}写了编号{found.group(0).strip()}，请核对（程序没有删它，正文里对它的引用也没有改）",
                       block.where)
        return
    by_chapter = ctx.profile.numbering.per_chapter(fmt)
    if not by_chapter:  # one count through the thesis: the number stands at the end of the block
        rx = re.compile(rx.pattern + r"\s*$")
    match = rx.search(block.text)
    if match:
        chapter = match.group("chapter") if by_chapter else None
        state.take(block, "式", fmt, match.group(0).strip(), chapter, int(match.group("n")), scope)
        return
    loose = (_LOOSE_EQUATION if by_chapter else _LOOSE_PLAIN_EQUATION).search(block.text)
    if loose:  # the number is there but written wrongly: it still exists for the references
        report.add(ERROR, "numbering.equation_format",
                   f"公式编号 {loose.group(0).strip()} 的写法不对，应为「{describe(fmt)[0]}」（{'全角' if '（' in fmt else '半角'}括号），如「{describe(fmt)[1]}」", block.where)
        state.take(block, "式", fmt, loose.group(0).strip(), loose.group("chapter") if by_chapter else None, int(loose.group("n")), scope)
    elif total >= 2:
        report.add(ERROR, "numbering.equation_missing", f"公式没有编号（全文有 {total} 个公式，两个以上的公式都要编号）", block.where)
    else:  # the only display formula: the program does not number it for the user, it says so
        report.add(MANUAL, "manual.equation_number",
                   "全文只有一个公式，没有编号。学位论文的显示公式一般要编号；需要的话，"
                   f"请在初稿里加「(1)」这样的编号后重新排版，程序会改成学校的格式（{describe(fmt)[1]}）", block.where)


def _references(ctx: Context, state: _Numbers, label_end: dict[int, int]) -> None:
    report = ctx.report
    first: dict[str, int] = {}  # label key -> first block of the text that mentions it
    for block in ctx.blocks:
        if block.role not in _SCANNED:
            continue
        # the label at the start of a caption is the caption itself, not a reference
        text = block.text.strip()[label_end[block.index]:] if block.index in label_end else block.text
        for kind, label in placeholders(text):  # "图1占位：…": the picture is still to come, and it is not a reference
            what = "图" if kind == "图" else "表"
            report.add(ERROR, f"placeholder.{'figure' if kind == '图' else 'table'}",
                       f"{label} 还是占位说明，放上{what}和题注后重新排版", block.where)
        for match in REF_RE.finditer(mask_placeholders(text)):
            kind, raw, _ = ref_parts(match)
            key = f"{kind}:{normalize_label(raw)}"
            if block.role in _REFERENCING:
                first.setdefault(key, block.index)
            if key not in state.defined:
                report.add(ERROR, "numbering.missing_target", f"正文里引用了「{match.group(0)}」，文档里没有这个编号", block.where)
    for kind, label, block in state.captions:
        key = f"{kind}:{normalize_label(label[len(kind):])}"
        limit = block.index - 1 if kind == "图" else block.index  # the picture stands just above its caption
        if first.get(key, limit) >= limit:
            phrase = f"如{label}所示" if kind == "图" else f"见{label}"
            report.add(WARNING, "numbering.no_hint", f"{label} 出现之前，正文里没有提到它（例如「{phrase}」）", block.where)
