"""Warnings collected while building (shown to the user, never raised)."""
from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class BuildWarning:
    kind: str  # "math" | "header" | "table" | ...
    message: str
    location: str = ""  # e.g. "thesis.md:42"

    def __str__(self) -> str:
        where = f"{self.location}: " if self.location else ""
        return f"[{self.kind}] {where}{self.message}"


#: what a role means, for the people who read the warnings
ROLE_NAMES = {
    "abstract": "中文摘要", "abstract_en": "英文摘要", "keywords": "关键词", "keywords_en": "英文关键词",
    "conclusion": "结论", "acknowledgement": "致谢", "heading_1": "一级标题", "heading_2": "二级标题",
    "heading_3": "三级标题", "body": "正文段落", "list_item": "列表项", "figure": "图", "figure_caption": "图题",
    "table": "表格", "table_caption": "表题", "equation": "公式", "symbol_table": "符号说明表",
    "references_heading": "参考文献标题", "reference_item": "参考文献条目", "appendix_heading": "附录标题",
    "appendix_title": "附录题名", "discard": "丢弃（不进副本）",
}


def guess_warnings(structure, where: str) -> list[BuildWarning]:
    """One warning per block whose role the program guessed (low confidence, not confirmed): the build goes on
    with the guess, and the user checks those places. ``where`` formats the block's index (第 {} 个块, 第 {} 行)."""
    return [BuildWarning("guess", f"程序没把握，按「{ROLE_NAMES.get(b.role, b.role)}」排了（置信度 {b.confidence}），"
                         f"请在排版副本里核对：{b.text}", where.format(b.index))
            for b in structure.needs_review()]
