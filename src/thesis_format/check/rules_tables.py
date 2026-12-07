"""Three-line table check (spec 3.2 and 7): top, header and bottom rule, no other line."""
from __future__ import annotations

from typing import Optional

from thesis_format.analyze.docx_reader import W
from thesis_format.build.docx_blocks import header_row_count, marked_header_rows
from thesis_format.check.context import Block, Context
from thesis_format.check.report import ERROR, WARNING
from thesis_format.check.resolve import Edge

_TABLE_SIDE = {"top": ("top", "insideH"), "bottom": ("bottom", "insideH"), "left": ("left", "insideV"),
               "right": ("right", "insideV")}
_TOLERANCE = 1  # in 1/8 pt


def _weight(edge: Optional[Edge]) -> Optional[int]:
    """Line weight in 1/8 pt; 0 for no line (a line without ``w:sz`` has Word's default of 4); None when not known."""
    if edge is None:
        return None
    value, size = edge
    return 0 if value in ("nil", "none", "") else (size or 4)


def _continues(tc) -> bool:
    """A cell that continues the vertical merge of the cell above it."""
    merge = tc.find(f"{W}tcPr/{W}vMerge")
    return merge is not None and merge.get(W + "val", "continue") != "restart"


def _boundary(cells, edge, b: int) -> Optional[int]:
    """Weight of the horizontal line above row ``b``; None when the borders of this boundary are not known (a
    conditional table style may set them) and nothing known shows a line. Inside a vertically merged cell there is no
    line, whatever the borders of its continuation cells say (the build writes the border of the whole block on each
    of them)."""
    n = len(cells)
    found = []
    if b < n:
        found += [_weight(edge(b, c, "top")) for c, tc in enumerate(cells[b]) if not _continues(tc)]
    if b > 0:
        below = cells[b] if b < n else []
        found += [_weight(edge(b - 1, c, "bottom")) for c in range(len(cells[b - 1]))
                  if not (c < len(below) and _continues(below[c]))]
    known = [w for w in found if w is not None]
    if len(known) < len(found) and not any(known):
        return None
    return max(known, default=0)


def check_tables(ctx: Context) -> None:
    if not ctx.has_roles:
        return
    for block in ctx.blocks:
        if block.is_table and block.role in ("table", "symbol_table"):
            _check_table(ctx, block)


def _check_table(ctx: Context, block: Block) -> None:
    cfg = ctx.profile.table
    tbl = block.element
    direct, styled, conditional = ctx.resolver.table_borders(tbl)
    cells = [row.findall(W + "tc") for row in tbl.findall(W + "tr")]
    n = len(cells)

    def edge(row: int, col: int, side: str) -> Optional[Edge]:
        """The border of one side of a cell: the cell's own, else the table's own, else (when the table style has no
        conditional part that could change it) the table style's; None when it is not known."""
        node = cells[row][col].find(f"{W}tcPr/{W}tcBorders/{W}{side}")
        if node is not None:
            return node.get(W + "val", "nil"), int(node.get(W + "sz") or 0)
        outer, inner = _TABLE_SIDE[side]
        at_edge = {"top": row == 0, "bottom": row == n - 1, "left": col == 0, "right": col == len(cells[row]) - 1}[side]
        key = outer if at_edge else inner
        if key in direct:
            return direct[key]
        return None if conditional else styled.get(key, ("nil", 0))

    def add(code: str, message: str) -> None:
        ctx.report.add(ERROR, code, message, block.where)

    if any(_weight(edge(r, c, side)) for r in range(n) for c in range(len(cells[r])) for side in ("left", "right")):  # None: no line
        add("table.vertical", "三线表不应有竖线（左右边线和列间竖线都不要）")
    lines = [_boundary(cells, edge, b) for b in range(n + 1)]  # weight of the boundary above row b (b = n: under the last row)
    header = min(header_row_count(tbl), n - 1) if n > 1 else None
    wanted = {0: ("top_rule", "顶线", cfg.top_rule.pt()), n: ("bottom_rule", "底线", cfg.bottom_rule.pt())}
    if header is not None:
        wanted[header] = ("header_rule", "表头线", cfg.header_rule.pt())
    for b, (code, name, pt) in wanted.items():
        if lines[b] is None:
            ctx.report.mark_undetermined("表格条件样式（边框）")
        elif abs(lines[b] - round(pt * 8)) > _TOLERANCE:
            have = "没有" if lines[b] == 0 else f"是 {lines[b] / 8:g} 磅"
            add(f"table.{code}", f"三线表{name}{have}，应为 {pt:g} 磅")
    extra = [b for b in range(1, n) if b not in wanted and lines[b]]  # None counts as no line
    if extra:
        add("table.inner_rule", "三线表的表头线以外，表体里还有横线")
    if n >= 3 and marked_header_rows(tbl) == 0:
        ctx.report.add(WARNING, "table.header_repeat", "表头行没有设为跨页重复（w:tblHeader）", block.where)
