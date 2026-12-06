"""Write a thesis whose table of contents needs more than two pages (for the manual check).

Usage: python make_long_toc.py [output.md]   (default: ./long-toc.md)
It also writes figures/ next to the output: the sample has one figure and one table so that the
figure list and the table list are built (the manual check looks at the list after the TOC).
8 chapters x 4 sections x 2 subsections = 104 headings, so the TOC has about 110 entries.
"""
import sys
from pathlib import Path

FRONT = """---
abstract: 这是一份只用来检查长目录的样例论文。
keywords: 目录；分页
abstract_en: A sample thesis that only exists to check a multi-page table of contents.
keywords_en: contents; pagination
lists: [figures, tables]
---
"""


FIGURE_AND_TABLE = """
![长目录样例的示意图](figures/fig-system.png){#fig:demo}

Table: 长目录样例的表 {#tbl:demo}

| 项目 | 数值 |
|---|---|
| 甲 | 1 |
"""


def make(chapters: int = 8, sections: int = 4, subsections: int = 2) -> str:
    out = [FRONT]
    for c in range(1, chapters + 1):
        out.append(f"\n# 长目录样例的第{c}部分\n\n本章用来占位。\n{FIGURE_AND_TABLE if c == 1 else ''}")
        for s in range(1, sections + 1):
            out.append(f"\n## 第{c}部分的第{s}节\n\n节的正文。\n")
            for t in range(1, subsections + 1):
                out.append(f"\n### 第{c}部分第{s}节的第{t}小节\n\n小节的正文。\n")
    out.append("\n# 参考文献\n\n[1] 张三. 长目录样例[J]. 样例学报, 2026, 1(1): 1-2.\n\n# 致谢\n\n感谢。\n")
    return "".join(out)


if __name__ == "__main__":
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("long-toc.md")
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(make(), encoding="utf-8")
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    import make_images

    make_images.main(target.parent / "figures")
