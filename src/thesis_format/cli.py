"""Command line entry point for thesis-format."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from thesis_format import __version__
from thesis_format.analyze.markdown_analyzer import analyze_markdown
from thesis_format.build.from_markdown import build_from_markdown
from thesis_format.errors import BuildError, MarkdownError
from thesis_format.profile import ProfileError, load_profile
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

    build = sub.add_parser("build", help="按 structure.json 和学校配置生成 .docx")
    build.add_argument("structure", help="analyze 输出的 structure.json")
    build.add_argument("--school", required=True, help="学校名（如 bigc）或 profile.yaml 的路径")
    build.add_argument("-o", "--output", required=True, help="输出的 .docx")
    build.add_argument("--lists", help="覆盖 structure.json 里的清单选项，逗号分隔：figures,tables,symbols")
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


def _build(args) -> int:
    profile = load_profile(args.school)
    lists = None
    if args.lists is not None:
        lists = [x.strip() for x in args.lists.split(",") if x.strip()]
    result = build_from_markdown(Path(args.structure), profile, Path(args.output), lists)
    print(f"已生成 {result.path}：{len(result.plans)} 节")
    for warning in result.warnings:
        print(f"警告 {warning}", file=sys.stderr)
    if result.problems:
        for problem in result.problems:
            print(f"自检未通过：{problem}", file=sys.stderr)
        return 1
    print("自检通过。请在 WPS 或 Word 里打开，更新全部域（目录、图表清单的页码），再核对格式。")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    if args.command is None:
        parser.print_help()
        return 0
    try:
        return {"analyze": _analyze, "build": _build}[args.command](args)
    except (MarkdownError, StructureError, ProfileError, BuildError, OSError, UnicodeDecodeError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1
