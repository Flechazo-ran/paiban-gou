"""Command line entry point for thesis-format."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from thesis_format import __version__
from thesis_format.analyze.markdown_analyzer import analyze_markdown
from thesis_format.errors import BuildError, MarkdownError
from thesis_format.structure import StructureError


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="thesis-format",
        description="Format Chinese degree theses in Word (docx).",
    )
    parser.add_argument(
        "--version", action="version", version=f"%(prog)s {__version__}"
    )
    sub = parser.add_subparsers(dest="command")

    analyze = sub.add_parser("analyze", help="识别每一块是什么角色，输出 structure.json")
    analyze.add_argument("input", help="Markdown 文件")
    analyze.add_argument("-o", "--output", required=True, help="structure.json 的输出路径")

    return parser


def _analyze(args) -> int:
    source = Path(args.input)
    if source.suffix.lower() in (".md", ".markdown"):
        structure = analyze_markdown(source, Path(args.output))
    elif source.suffix.lower() == ".docx":
        print("错误：Word 初稿的识别还没有实现，目前 analyze 只支持 Markdown。", file=sys.stderr)
        return 2
    else:
        print(f"错误：不支持的输入类型 {source.suffix}，目前只支持 .md", file=sys.stderr)
        return 2
    print(f"已写入 {args.output}：{len(structure.blocks)} 个块，清单：{', '.join(structure.options.lists) or '无'}")
    review = structure.needs_review()
    if review:
        print(f"有 {len(review)} 个块置信度低于 0.8，请逐个确认：")
        for block in review:
            print(f"  第 {block.index} 行 {block.role}：{block.text}")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    if args.command is None:
        parser.print_help()
        return 0
    try:
        return _analyze(args)
    except (MarkdownError, StructureError, BuildError, OSError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1
