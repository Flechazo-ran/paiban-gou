"""Format check: the effective format of every paragraph against the profile (spec section 8)."""
from __future__ import annotations

import re
from typing import Optional

from paiban_gou.analyze import docx_patterns as pat
from paiban_gou.analyze.docx_reader import M, W, norm, runs_of
from paiban_gou.build.front_matter import blank_pages_of, is_copied_style
from paiban_gou.check.context import Block, Context
from paiban_gou.check.report import ERROR, MANUAL, WARNING
from paiban_gou.check.resolve import ParaFormat
from paiban_gou.layout.styles import HYPERLINK_ID, STYLE_IDS
from paiban_gou.placeholders import PLACEHOLDER_COLOR, contains_placeholder
from paiban_gou.profile import FONT_SIZE_PT, Length, LineMultiple, StyleSpec

#: role -> (profile style key, what the messages call it)
_ROLE_STYLE = {
    "heading_1": ("heading_1", "一级标题"), "conclusion": ("heading_1", "结论标题"),
    "references_heading": ("heading_1", "参考文献标题"), "acknowledgement": ("heading_1", "致谢标题"),
    "appendix_heading": ("heading_1", "附录标题行"), "heading_2": ("heading_2", "二级标题"),
    "heading_3": ("heading_3", "三级标题"), "appendix_title": ("appendix_title", "附录标题"),
    "abstract": ("body", "摘要正文"), "abstract_en": ("body", "英文摘要正文"),
    "keywords": ("keywords", "关键词"), "keywords_en": ("keywords", "英文关键词"),
    "body": ("body", "正文"), "list_item": ("body", "正文"), "figure": ("figure", "图"),
    "figure_caption": ("figure_caption", "图题"), "table_caption": ("table_caption", "表题"),
    "reference_item": ("reference", "参考文献条目"), "equation": ("equation", "公式"),
}
_DECLARATION_STYLE = {"title": "decl_title", "para": "decl_body", "line": "decl_line"}
_JC = {"left": "left", "center": "center", "right": "right", "justify": "both"}
_ALIGN_NAME = {"left": "左对齐", "center": "居中", "right": "右对齐", "both": "两端对齐", "distribute": "分散对齐"}
_SIZE_NAME = {pt: name for name, pt in FONT_SIZE_PT.items()}
_CANON = {"simsun": "宋体", "simhei": "黑体"}  # the English names of the two school fonts
_CJK = re.compile(r"[\u2e80-\u9fff\uff00-\uffef]")  # CJK letters, CJK punctuation and full-width forms
_LATIN = re.compile(r"[A-Za-z0-9]")
_CM = 72 / 2.54  # points per centimetre
_LATEX_RED = "FF0000"  # the colour of a LaTeX formula that could not be converted (layout/equations.py)


def size_name(pt: float) -> str:
    name = _SIZE_NAME.get(pt)
    return f"{name}（{pt:g} 磅）" if name else f"{pt:g} 磅"


def same_font(actual: Optional[str], expected: str) -> bool:
    def canon(name: str) -> str:
        return _CANON.get(name.strip().lower(), name.strip().lower())

    return actual is not None and canon(actual) == canon(expected)


class _Emit:
    """Adds the problems of one block; a problem the block has twice is reported once."""

    def __init__(self, ctx: Context, block: Block):
        self.ctx, self.block, self._seen = ctx, block, set()

    def __call__(self, code: str, message: str) -> None:
        if (code, message) in self._seen:
            return
        self._seen.add((code, message))
        if self.block.low_confidence:  # the role is a guess: the format problem may be a misread role
            self.ctx.report.add(WARNING, code, message + "（段落角色未确认）", self.block.where)
        else:
            self.ctx.report.add(ERROR, code, message, self.block.where)

    def undetermined(self, prop: str) -> None:
        self.ctx.report.mark_undetermined(prop)


def _line_text(rule: str, line: int) -> str:
    if rule == "auto":
        return "单倍行距" if line == 240 else f"{line / 240:g} 倍行距"
    return ("固定值" if rule == "exact" else "最小值") + f" {line / 20:g} 磅"


def _length_text(length: Optional[Length]) -> str:
    if length is None:
        return "无"
    return f"{length.value:g} 字符" if length.is_chars else f"{length.pt() / _CM:.2f} 厘米"


def _actual_indent(chars: Optional[float], pts: Optional[float]) -> str:
    if chars:
        return f"{chars:g} 字符"
    return f"{pts / _CM:.2f} 厘米" if pts else "无"


def _same_indent(expected: Optional[Length], chars: Optional[float], pts: Optional[float], font_pt: float) -> bool:
    if expected is None:
        return not chars and not pts
    if expected.is_chars:
        if chars is not None:
            return abs(chars - expected.value) <= 0.05
        return abs((pts or 0) - expected.value * font_pt) <= 0.6
    if pts is not None:
        return abs(pts - expected.pt()) <= 0.6
    return abs((chars or 0) * font_pt - expected.pt()) <= 0.6


def _copied(ctx: Context, block: Block) -> bool:
    """A paragraph of the school's own cover or declaration (in the thesis since it was built on their file, or copied from
    the draft or the template): it keeps its format."""
    blank = blank_pages_of(ctx.doc)
    if blank is not None and block.section in blank.merged:
        return True
    ref = block.element.find(f"{W}pPr/{W}pStyle")
    sid = ref.get(W + "val") if ref is not None else None
    if sid is None:
        return False
    style = ctx.doc.styles.element.find(f'{W}style[@{W}styleId="{sid}"]')
    name = style.find(W + "name").get(W + "val") if style is not None and style.find(W + "name") is not None else None
    return is_copied_style(sid, name)


def _target(ctx: Context, block: Block, declaration: dict[str, str]) -> Optional[tuple[str, str]]:
    """``(style key, label)`` a paragraph has to follow, or None when it is not checked."""
    if block.role in ("body", "list_item") and block.in_appendix:
        return "appendix_body", "附录正文"
    if block.role in ("abstract", "abstract_en"):  # the abstract's own style when the profile has one
        return ctx.profile.style_key(f"{block.role}_body"), _ROLE_STYLE[block.role][1]
    if block.role in _ROLE_STYLE:
        return _ROLE_STYLE[block.role]
    if block.role == "discard":  # analyze discards these because build writes them again; their format still counts
        text = norm(block.text).lower()
        parts = ctx.profile.parts
        if text == norm(parts["toc"].title).lower():
            return "toc_title", "目录标题"
        if text in {norm(parts[k].title).lower() for k in ("abstract", "abstract_en", "figures", "tables", "symbols")}:
            return "heading_1", "部分标题"
        if norm(block.text) in declaration and not _copied(ctx, block):
            return declaration[norm(block.text)], "声明页"
    return None


def check_format(ctx: Context) -> None:
    if not ctx.has_roles:
        return
    declaration, space_before = {}, {}
    for fragment in ctx.profile.declaration.fragments if ctx.profile.declaration else []:
        declaration[norm(fragment.text)] = _DECLARATION_STYLE[fragment.kind]
        if fragment.kind == "line":  # a signature line carries its own space above
            space_before[norm(fragment.text)] = fragment.space_before.pt()
    for pos, block in enumerate(ctx.blocks):
        if block.is_table:
            if block.role in ("table", "symbol_table"):
                _check_table_text(ctx, block)
            continue
        target = _target(ctx, block, declaration)
        if target is not None:
            previous = ctx.blocks[pos - 1] if pos else None
            _check_paragraph(ctx, block, target[0], target[1], previous, space_before.get(norm(block.text)))


def _check_paragraph(ctx: Context, block: Block, key: str, label: str, previous: Optional[Block],
                     space_before: Optional[float] = None) -> None:
    spec = ctx.profile.styles[key]
    fmt = ctx.resolver.paragraph_format(block.element)
    emit = _Emit(ctx, block)
    if "style_chain" in fmt.unresolved:
        emit.undetermined("样式继承链有环")
        return
    _paragraph_rules(ctx, block, key, spec, fmt, label, previous, emit, space_before)
    if _shaded(block.element.find(f"{W}pPr/{W}shd")):
        emit("format.shading", f"{label}有底纹，应为没有")
    _run_rules(ctx, block, block.element, spec, label, emit, {spec.size})


def _paragraph_rules(ctx, block, key, spec: StyleSpec, fmt: ParaFormat, label, previous, emit,
                     space_before: Optional[float] = None) -> None:
    unresolved = fmt.unresolved
    if "align" in unresolved:
        emit.undetermined("对齐方式")
    elif fmt.align != _JC[spec.align]:
        emit("format.align", f"{label}对齐方式是{_ALIGN_NAME.get(fmt.align, fmt.align)}，应为{_ALIGN_NAME[_JC[spec.align]]}")
    if "line" in unresolved:
        emit.undetermined("行距")
    else:
        has_math = next(block.element.iter(M + "oMath"), None) is not None
        if spec.line == "single":
            ok = fmt.line_rule == "auto" and fmt.line == 240
            want = "单倍行距"
        elif isinstance(spec.line, LineMultiple):
            ok = fmt.line_rule == "auto" and abs(fmt.line - spec.line.line) <= 1
            want = f"{spec.line.value:g} 倍行距"
        else:
            twips = round(spec.line.pt() * 20)
            ok = abs(fmt.line - twips) <= 1 and (
                fmt.line_rule == "exact" or (has_math and key in ("body", "appendix_body") and fmt.line_rule == "atLeast"))
            want = f"固定值 {spec.line.pt():g} 磅"
        if not ok:
            emit("format.line", f"{label}行距是{_line_text(fmt.line_rule, fmt.line)}，应为{want}")
    before = [spec.before.pt() if space_before is None else space_before]
    if previous is not None and previous.is_table and key in ("body", "appendix_body"):
        before.append(ctx.profile.table.space_after.pt())  # the text after a table keeps a blank line
    for prop, name, actual, allowed in (("before", "段前", fmt.before_pt, before), ("after", "段后", fmt.after_pt, [spec.after.pt()])):
        if prop in unresolved:
            emit.undetermined(name)
        elif not any(abs(actual - a) <= 0.5 for a in allowed):
            emit(f"format.{prop}", f"{label}{name}是 {actual:g} 磅，应为 {allowed[0]:g} 磅")
    if "indent" in unresolved:
        emit.undetermined("缩进")
    elif key == "reference":
        _reference_indent(ctx, block, fmt, emit)
    else:
        if not _same_indent(spec.first_line, fmt.first_chars, fmt.first_pt, spec.size):
            emit("format.first_line", f"{label}首行缩进是{_actual_indent(fmt.first_chars, fmt.first_pt)}，应为{_length_text(spec.first_line)}")
        if not _same_indent(spec.left_indent, fmt.left_chars, fmt.left_pt, spec.size):
            emit("format.left_indent", f"{label}左缩进是{_actual_indent(fmt.left_chars, fmt.left_pt)}，应为{_length_text(spec.left_indent)}")


def _reference_indent(ctx: Context, block: Block, fmt: ParaFormat, emit) -> None:
    match = pat.REFERENCE_LABEL_RE.match(block.text)
    if not match:
        emit("format.reference_label", "参考文献条目没有 [n] 编号")
        return
    n = int(match.group(1))
    want = ctx.profile.references.tiers[ctx.profile.references.tier_index(n)].indent.pt()
    if fmt.left_pt is None or fmt.first_pt is None or abs(fmt.left_pt - want) > 0.6 or abs(fmt.first_pt + want) > 0.6:
        emit("format.hanging", f"参考文献条目 [{n}] 的悬挂缩进不对，应为 {want / _CM:.2f} 厘米")
    if not re.match(r"\s*\[\d+\]\t", block.text):
        emit("format.reference_tab", "参考文献条目的编号后面应该是制表符，不是空格")


def _shaded(shd) -> bool:
    """A ``w:shd`` that paints something (a fill other than automatic or white)."""
    return shd is not None and shd.get(W + "val") != "nil" and (shd.get(W + "fill") or "auto").lower() not in ("auto", "ffffff")


def _run_rules(ctx: Context, block: Block, paragraph, spec: StyleSpec, label: str, emit, sizes_ok: set) -> set:
    """What the template keeps of a run, and nothing else: the two fonts, the size, no bold, no underline, no strike,
    no colour, no highlight, no shading, no character style. Returns the sizes found.

    The program's own red is not reported here: the red of a placeholder is the job of the placeholder check, and a
    red LaTeX formula that could not be converted is listed for a person ("manual.latex_formula").
    """
    profile = ctx.profile
    fonts = profile.fonts
    cjk = profile.cjk_font(spec)
    label_size = profile.labels.keywords_label_size
    allowed_styles = {HYPERLINK_ID} | {STYLE_IDS[k] for k, v in profile.styles.items() if v.kind == "character"}
    sizes, total, italic, latex = set(), 0, 0, False
    for run in runs_of(paragraph):
        text = "".join(t.text or "" for t in run.iter(W + "t"))
        if not text.strip():
            continue
        fmt = ctx.resolver.run_format(run, paragraph)
        un = fmt.unresolved
        if "style_chain" in un:
            emit.undetermined("样式继承链有环")
            continue
        total += len(text)
        italic += len(text) if fmt.italic else 0
        if _CJK.search(text):
            if fmt.east_asia is None or "font" in un:
                emit.undetermined("中文字体")
            elif not same_font(fmt.east_asia, cjk):
                emit("format.font_cjk", f"{label}的中文字体是{fmt.east_asia}，应为{cjk}")
        if _LATIN.search(text):
            for actual in (fmt.ascii, fmt.hansi):
                if actual is None or "font" in un:
                    emit.undetermined("西文字体")
                elif not same_font(actual, fonts.latin):
                    emit("format.font_latin", f"{label}的西文字体是{actual}，应为{fonts.latin}")
        lead = text.strip()  # the bold "关键词：" or "Keywords:" in front of the keywords
        is_label = block.role in ("keywords", "keywords_en") and len(lead) <= 12 and bool(
            pat.KEYWORDS_RE.match(lead) or pat.KEYWORDS_EN_RE.match(lead))
        ok_here = {label_size} if is_label and label_size is not None else sizes_ok
        if fmt.size_pt is None or "size" in un:
            emit.undetermined("字号")
        else:
            sizes.add(fmt.size_pt)
            if not any(abs(fmt.size_pt - ok) < 0.01 for ok in ok_here):
                emit("format.size", f"{label}{'的标签' if ok_here is not sizes_ok else ''}字号是{size_name(fmt.size_pt)}，"
                     f"应为{' 或 '.join(size_name(s) for s in sorted(ok_here, reverse=True))}")
        if fmt.bold is None:
            emit.undetermined("加粗")
        elif fmt.bold and not spec.bold and not is_label:
            emit("format.bold", f"{label}里有加粗文字，应为不加粗")
        elif spec.bold and not fmt.bold:
            emit("format.bold", f"{label}应为加粗")
        if fmt.strike is None:
            emit.undetermined("删除线")
        elif fmt.strike:
            emit("format.strike", f"{label}里有删除线，应为没有")
        if fmt.underline and "underline" not in un:
            emit("format.underline", f"{label}里有下划线，应为没有")
        if fmt.highlight and "highlight" not in un:
            emit("format.highlight", f"{label}里有荧光笔标记，应为没有")
        if fmt.shaded and "shading" not in un:
            emit("format.shading", f"{label}里的文字有底纹，应为没有")
        color = (fmt.color or "auto").upper()
        if color not in ("AUTO", "000000") and "color" not in un:
            if color == PLACEHOLDER_COLOR and contains_placeholder(text):
                pass  # the red of a placeholder: the placeholder check reports it
            elif color == _LATEX_RED and lead.startswith("$"):
                latex = True
            else:
                emit("format.color", f"{label}里的文字有颜色 {color}，应为自动（黑色）")
        if fmt.char_style is not None and fmt.char_style not in allowed_styles:
            emit("format.char_style", f"{label}里的文字用了字符样式「{fmt.char_style}」，字符样式要清掉")
    if latex:
        ctx.report.add(MANUAL, "manual.latex_formula", "这里有程序没有转成公式的 LaTeX 原文（红字），要在 WPS 里手动输入", block.where)
    if total and italic == total:
        ctx.report.add(WARNING, "format.italic", f"{label}整段是斜体（只有物理量符号才用局部斜体）", block.where)
    return sizes


def _check_table_text(ctx: Context, block: Block) -> None:
    """Cell text: the fonts, 五号 or 小五 (the same size in the whole table), single line spacing, no shading.

    A conditional table style makes only the properties it sets unresolved; everything else is checked as usual.
    """
    spec = ctx.profile.styles["table_text"]
    allowed = {spec.size, FONT_SIZE_PT["小五"]}
    emit = _Emit(ctx, block)
    sizes: set = set()
    if _shaded(block.element.find(f"{W}tblPr/{W}shd")) or any(_shaded(c) for c in block.element.iter(W + "shd")):
        emit("format.shading", "表格里有底纹，应为没有")
    for paragraph in block.paragraphs():
        fmt = ctx.resolver.paragraph_format(paragraph)
        if "style_chain" in fmt.unresolved:
            emit.undetermined("样式继承链有环")
            continue
        if "line" in fmt.unresolved:
            emit.undetermined("行距")
        elif fmt.line_rule != "auto" or fmt.line != 240:
            emit("format.line", f"表内文字行距是{_line_text(fmt.line_rule, fmt.line)}，应为单倍行距")
        sizes |= _run_rules(ctx, block, paragraph, spec, "表内文字", emit, allowed)
    if len(sizes) > 1:
        ctx.report.add(WARNING, "format.table_size_mixed", "同一张表内的字号不统一", block.where)
