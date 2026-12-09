"""Left-over placeholders, the declaration page, the fonts of this machine, and what only a person can judge."""
from __future__ import annotations

import difflib
import subprocess
import sys
from pathlib import Path
from typing import Callable, Optional

from paiban_gou.analyze import docx_patterns as pat
from paiban_gou.analyze.docx_preflight import find_textboxes
from paiban_gou.analyze.docx_reader import W, is_formula_object, norm
from paiban_gou.check.context import Context
from paiban_gou.check.fontnames import scan_font_families
from paiban_gou.layout.tables import SHORT_TABLE_SHARE, estimated_height_pt
from paiban_gou.check.report import ERROR, MANUAL, WARNING
from paiban_gou.placeholders import DECLARATION_PLACEHOLDER_RE, PLACEHOLDERS

#: a table with this many rows or more may break across pages; the number is an estimate, not a rule of the school
LONG_TABLE_ROWS = 12  # listed whatever the estimate says
_ENGLISH_NAME = {"宋体": "SimSun", "黑体": "SimHei"}


def check_placeholders(ctx: Context) -> None:
    """The red placeholders build writes for a missing part must be gone (spec 3.3 rule 38)."""
    for block in ctx.blocks:
        for text in dict.fromkeys(PLACEHOLDERS.values()):
            if text in block.text:
                ctx.report.add(ERROR, "placeholder.left", f"还留着占位文字 {text}，补写内容后重新排版", block.where)
        for found in DECLARATION_PLACEHOLDER_RE.findall(block.text):
            ctx.report.add(ERROR, "placeholder.left",
                           f"声明页还留着占位文字 {found}，请从学校模板复制原文填进自己的 declaration.yaml（见 README）后重新排版", block.where)


def _first_difference(got: str, wanted: str) -> str:
    matcher = difflib.SequenceMatcher(None, got, wanted, autojunk=False)
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag != "equal":
            return f"实际是「…{got[max(0, i1 - 4):i2 + 4]}…」，原文是「…{wanted[max(0, j1 - 4):j2 + 4]}…」"
    return ""


def check_declaration(ctx: Context) -> None:
    """The two declarations word for word (blanks ignored). That they share a page is only visible in a rendering."""
    declaration = ctx.profile.declaration
    if declaration is None:
        return
    wanted = [norm(f.text) for f in declaration.fragments]
    paragraphs = [b for b in ctx.blocks if not b.is_table]
    start = next((i for i, b in enumerate(paragraphs) if norm(b.text) == wanted[0]), None)
    if start is None:
        ctx.report.add(ERROR, "declaration.missing", f"没有找到声明页（以「{declaration.fragments[0].text}」为标题的段落）")
        return
    actual = [(b, norm(b.text)) for b in paragraphs[start:] if norm(b.text)]
    if ctx.profile.declaration_in_front:  # right after the cover: the abstract follows it
        actual = actual[:len(wanted)]
    elif len(actual) > len(wanted):  # the page is the last one: what comes after it is not part of it
        ctx.report.add(WARNING, "declaration.extra", f"声明页后面还有 {len(actual) - len(wanted)} 段内容，声明页应该是文档的最后一部分",
                       actual[len(wanted)][0].where)
    for k, text in enumerate(wanted, start=1):
        if k > len(actual):
            ctx.report.add(ERROR, "declaration.missing_part", f"声明页缺少第 {k} 段：「{text[:12]}…」")
            continue
        block, got = actual[k - 1]
        if got != text:
            ctx.report.add(ERROR, "declaration.mismatch",
                           f"声明页第 {k} 段和学校原文不一致：{_first_difference(got, text)}", block.where)


#: where macOS keeps fonts: the system, all users, this user (the system fonts are in /System/Library/Fonts/Supplemental too)
MAC_FONT_FOLDERS = (Path("/System/Library/Fonts"), Path("/Library/Fonts"), Path.home() / "Library" / "Fonts")


def installed_fonts(run: Callable = subprocess.run, platform: str = sys.platform) -> Optional[str]:
    """Text that lists the installed font families, one family (or comma separated names) per line; None when this
    machine cannot be asked. macOS: read the font folders (fast, no process); elsewhere ``fc-list``."""
    if platform == "darwin":
        families = scan_font_families(MAC_FONT_FOLDERS)
        return "\n".join(sorted(families)) if families else None
    try:
        done = run(["fc-list", ":", "family"], capture_output=True, text=True, timeout=20)
    except (OSError, subprocess.SubprocessError):
        return None
    return done.stdout if done.returncode == 0 and done.stdout.strip() else None


def check_environment(ctx: Context, probe: Callable[[], Optional[str]]) -> None:
    listing = probe()
    if listing is None:
        ctx.report.add(WARNING, "env.unknown", "读不出本机装了哪些字体，没有核对宋体、黑体")
        return
    # whole family names only: "宋体-简" and "华文黑体" are other fonts
    families = {name.strip().lower() for line in listing.splitlines() for name in line.split(",") if name.strip()}
    profile = ctx.profile
    fonts = profile.fonts
    named = [profile.cjk_font(spec) for spec in profile.styles.values()]  # 楷体_GB2312 of a header, 华文中宋 …
    for name in dict.fromkeys((fonts.cjk_body, fonts.cjk_heading, *named)):
        if not {name.lower(), _ENGLISH_NAME.get(name, name).lower()} & families:
            ctx.report.add(WARNING, "env.font_missing", f"本机没有{name}：在本机导出的 PDF 会用替代字体，docx 本身不受影响")


def add_manual_items(ctx: Context) -> None:
    """What the program cannot judge reliably; listed so that a person looks (spec 3.2 last row, 8)."""
    report, blocks = ctx.report, ctx.blocks
    page = ctx.profile.page
    text_height = page.height.pt() - page.margin_top.pt() - page.margin_bottom.pt()
    continued = [not b.is_table and bool(pat.CONTINUED_RE.match(norm(b.text))) for b in blocks]
    for n, block in enumerate(blocks):
        if not (block.is_table and block.role == "table"):
            continue
        # a part of a table already split into 续表 (a continuation line right before or after it): its break was made
        if (n > 0 and continued[n - 1]) or (n + 1 < len(blocks) and continued[n + 1]):
            continue
        rows = len(block.element.findall(W + "tr"))
        # the same estimate as the build: a table it did not keep on one page may break where the page ends
        if estimated_height_pt(block.element, ctx.profile) > SHORT_TABLE_SHARE * text_height or rows >= LONG_TABLE_ROWS:
            report.add(MANUAL, "manual.continued_table",
                       f"表格有 {rows} 行，可能跨页。跨页的表要做成续表：在 WPS 里更新后输出为 PDF，"
                       "再运行 paiban-gou continue-tables 拆开（见 README「表格跨页」）", block.where)
    objects = sum(1 for b in blocks for r in b.element.iter(W + "r") if r.find(W + "object") is not None and is_formula_object(r))
    if objects:
        report.add(MANUAL, "manual.mathtype", f"有 {objects} 处公式是 MathType 等公式对象，程序量不出宽度，宽公式的编号位置要在 WPS 里看一下")
    for index in find_textboxes(ctx.doc):
        report.add(MANUAL, "manual.textbox", "这里有文本框或形状，里面的文字不会套用格式，要手动检查", blocks[index - 1].where)
    placeholder = ctx.profile.toc.placeholder
    if any(placeholder in b.text for b in blocks):
        report.add(MANUAL, "manual.toc", "目录域还没有更新（还是占位文字）：在 WPS 或 Word 里全选后按 F9，目录和图表清单选「更新整个目录」")
    else:
        report.add(MANUAL, "manual.toc", "更新目录后，核对页码、层级、缩进和字体")
    report.add(MANUAL, "manual.italic", "物理量符号是否用斜体、单位是否用正体（程序不判断）")
    report.add(MANUAL, "manual.terms", "全文的术语、简称是否统一")
    if not ctx.profile.header.centered:
        report.add(MANUAL, "manual.header_wrap", "页眉右侧的章名在一行里放不放得下，要看渲染后的页面")
    report.add(MANUAL, "manual.declaration_page", "两个声明是否在同一页（只有渲染后才看得出）")
