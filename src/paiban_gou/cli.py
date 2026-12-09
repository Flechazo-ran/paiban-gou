"""Command line entry point for paiban-gou."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from paiban_gou import __version__
from paiban_gou.backup import make_backup
from paiban_gou.analyze.docx_analyzer import analyze_docx
from paiban_gou.analyze.markdown_analyzer import analyze_markdown
from paiban_gou.build.from_docx import build_from_docx
from paiban_gou.build.from_markdown import build_from_markdown
from paiban_gou.check.runner import run_check
from paiban_gou.errors import BuildError, MarkdownError, refuse_overwrite
from paiban_gou.placeholders import summary
from paiban_gou.profile import ProfileError, load_profile
from paiban_gou.schools import shipped
from paiban_gou.structure import StructureError, load_structure, resolve_source


SCHOOL_HELP = "学校和学位，直接写中文也行（如「北京印刷学院专硕」「武科大硕士」），或配置名（bigc），或 profile.yaml 的路径；有哪些见 paiban-gou schools"


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="paiban-gou",
        description="Format Chinese degree theses in Word (docx).",
    )
    parser.add_argument(
        "--version", action="version", version=f"%(prog)s {__version__}"
    )
    sub = parser.add_subparsers(dest="command")

    sub.add_parser("schools", help="列出能排的学校和学位，以及 --school 可以怎么写")

    analyze = sub.add_parser("analyze", help="识别每一块是什么角色，输出 structure.json")
    analyze.add_argument("input", help="Markdown（.md）或 Word 初稿（.docx）")
    analyze.add_argument("-o", "--output", required=True, help="structure.json 的输出路径")

    build = sub.add_parser("build", help="按 structure.json 和学校配置生成 .docx")
    build.add_argument("structure", help="analyze 输出的 structure.json")
    build.add_argument("--school", required=True, help=SCHOOL_HELP)
    build.add_argument("-o", "--output", required=True, help="输出的 .docx")
    build.add_argument("--lists", help="覆盖 structure.json 里的清单选项，逗号分隔：figures,tables,symbols")
    build.add_argument("--partial", action="store_true",
                       help="只对 Word 初稿有效：初稿只有部分章节时，缺少的部分只给警告并跳过，不补占位页（默认会补）")
    check = sub.add_parser("check", help="检查任意 .docx 的格式、引用、编号，输出 Markdown 报告（有错误时退出码为 1）")
    check.add_argument("docx", help="要检查的 .docx，不限于本工具生成的")
    check.add_argument("--school", required=True, help=SCHOOL_HELP)
    check.add_argument("--structure", help="这个文件自己的 structure.json（sha256 要对得上），给了就用它里面确认过的角色")
    check.add_argument("-o", "--output", help="报告（.md）的输出路径，不给就打印到屏幕")
    fmt = sub.add_parser("format", help="依次执行 analyze、build、check；程序没把握的块按猜测排版，在警告里列出")
    fmt.add_argument("input", help="Markdown（.md）或 Word 初稿（.docx）")
    fmt.add_argument("--school", required=True, help=SCHOOL_HELP)
    fmt.add_argument("-o", "--output", help="输出的 .docx，默认是输入文件旁边的 <输入名>_排版.docx")
    fmt.add_argument("--lists", help="清单选项，逗号分隔：figures,tables,symbols")
    fmt.add_argument("--partial", action="store_true", help="只对 Word 初稿有效：缺少的部分只给警告，不补占位页")
    return parser


def _reusable(structure_path: Path, source: Path) -> bool:
    """A structure.json next to the output that still belongs to ``source`` (same file, same bytes)."""
    if not structure_path.is_file():
        return False
    try:
        return resolve_source(load_structure(structure_path), structure_path) == source.resolve()
    except StructureError:
        return False


#: exit codes of ``format``: 0 done, 1 analyze or build failed, 2 wrong usage, 4 built, but the check found errors
#: (3 is no longer used: blocks the program is unsure of are built as guessed and listed as warnings).
#: ``check`` alone returns 1 when it finds errors (it has no other way to fail).
EXIT_CHECK_ERRORS = 4


def _keep_confirmed_blocks(structure_path: Path) -> None:
    """The structure.json is going to be written again (the source changed): keep the old one when the user had
    confirmed blocks in it, and say what has to be confirmed again."""
    if not structure_path.is_file():
        return
    try:
        confirmed = sum(1 for b in load_structure(structure_path).blocks if b.confirmed)
    except StructureError:
        return
    if confirmed:
        backup = make_backup(structure_path)
        print(f"源文件改过了，之前确认的 {confirmed} 个块需要重新确认，旧结果已备份到 {backup}")


def _format(args) -> int:
    _load(args.school)  # first: a school that cannot be found stops the run before anything is written
    source = Path(args.input)
    output = Path(args.output) if args.output else source.with_name(f"{source.stem}_排版.docx")
    structure_path = output.with_suffix(".structure.json")
    reused = _reusable(structure_path, source)
    if reused:
        print(f"沿用 {structure_path}（源文件没有变，里面确认过的角色都保留）")
    else:
        _keep_confirmed_blocks(structure_path)
        code = _analyze(argparse.Namespace(input=args.input, output=str(structure_path)))
        if code:
            return code
    code = _build(argparse.Namespace(structure=str(structure_path), school=args.school, output=str(output),
                                     lists=args.lists, partial=args.partial, say_school=False))
    if code:
        return code
    failed = _check(argparse.Namespace(docx=str(output), school=args.school, structure=None,
                                       output=str(output.with_suffix(".check.md")), say_school=False))
    return EXIT_CHECK_ERRORS if failed else 0


def _load(school: str, *, say: bool = True):
    """The profile ``school`` names; prints which one, so a wrong school or degree is seen at once."""
    profile = load_profile(school)
    if say:
        print(f"学校配置：{profile.name}（{profile.school}）")
    return profile


def _schools(args) -> int:
    schools = shipped()
    print("能排的学校和学位（--school 写配置名或后面的任一说法，加上学位，如「北京印刷学院专硕」）：")
    for school in schools:
        print(f"  {school.describe()}")
    return 0


def _check(args) -> int:
    # the report names the profile too; without -o it goes to the screen and must start with its title
    profile = _load(args.school, say=getattr(args, "say_school", True) and bool(args.output))
    docx = Path(args.docx)
    report = run_check(docx, profile, Path(args.structure) if args.structure else None)
    text = report.markdown()
    if args.output:
        output = Path(args.output)
        refuse_overwrite(output, docx)
        output.parent.mkdir(parents=True, exist_ok=True)
        output.write_text(text, encoding="utf-8")
        print(f"已写入 {output}：{report.summary()}")
    else:
        print(text)
    return 1 if report.errors else 0


def _analyze(args) -> int:
    source = Path(args.input)
    suffix = source.suffix.lower()
    word = suffix == ".docx"
    if suffix in (".md", ".markdown"):
        structure = analyze_markdown(source, Path(args.output))
        notices: list[str] = []
    elif word:
        analysis = analyze_docx(source, Path(args.output))
        structure, notices = analysis.structure, analysis.notices
    else:
        print(f"错误：不支持的输入类型 {source.suffix}，只支持 .md 和 .docx", file=sys.stderr)
        return 2
    print(f"已写入 {args.output}：{len(structure.blocks)} 个块，清单：{', '.join(structure.options.lists) or '无'}")
    for notice in notices:
        print(f"提示：{notice}")
    review = structure.needs_review()
    if review:
        print(f"有 {len(review)} 个块程序没把握（置信度低于 0.8）。build 会按下面的猜测排版，并在警告里再列一遍，请在排版副本里核对；"
              "猜错了，就改 structure.json 里这个块的 role，把 confirmed 设为 true，再运行一遍：")
        for block in review:
            where = f"第 {block.index} 个块" if word else f"第 {block.index} 行"
            print(f"  {where} {block.role}（{block.confidence}）：{block.text}")
    return 0


def _drop(backup: Path | None) -> None:
    if backup is not None:
        backup.unlink(missing_ok=True)


def _build(args) -> int:
    profile = _load(args.school, say=getattr(args, "say_school", True))
    lists = None
    if args.lists is not None:
        lists = [x.strip() for x in args.lists.split(",") if x.strip()]
    structure_path = Path(args.structure)
    word = Path(load_structure(structure_path).source).suffix.lower() == ".docx"
    if args.partial and not word:
        print("错误：--partial 只用于 Word 初稿。", file=sys.stderr)
        return 2
    output = Path(args.output)
    refuse_overwrite(output, structure_path, (structure_path.parent / load_structure(structure_path).source))
    backup = make_backup(output) if output.is_file() else None  # a copy: when the build fails the old file is still there
    try:
        if word:
            result = build_from_docx(structure_path, profile, output, lists, args.partial)
        else:
            result = build_from_markdown(structure_path, profile, output, lists)
    except BaseException:
        _drop(backup)
        raise
    written = getattr(result, "written", True)  # a Word build writes nothing when its checks fail
    if backup is not None and not written:
        _drop(backup)
        backup = None
    if written:
        print(f"已生成 {result.path}：{len(result.plans)} 节")
        if backup is not None:
            print(f"原来的 {output} 已备份到 {backup}")
    report = getattr(result, "renumber", None)
    if written and report is not None and (report.events or report.refs_left):
        print(report.summary())
        if report.events:  # the list of every change goes next to the output, so the screen stays readable
            listing = Path(args.output).with_suffix(".renumber.txt")
            listing.write_text(report.summary() + "\n" + "\n".join(report.lines()) + "\n", encoding="utf-8")
            print(f"逐条改动写在 {listing}")
    for warning in result.warnings:
        print(f"警告 {warning}", file=sys.stderr)
    if written and result.placeholders:
        print(summary(result.placeholders))
    if result.problems:
        for problem in result.problems:
            print(f"自检未通过：{problem}", file=sys.stderr)
        if not written:
            print(f"没有写出 {result.path}（原来的文件没有动）。", file=sys.stderr)
        return 1
    print("自检通过。请在 WPS 或 Word 里打开，更新全部域（目录、图表清单的页码），再核对格式。"
          "排版副本不含封面和题名页，请用学校的封面模板另做。")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    if args.command is None:
        parser.print_help()
        return 0
    try:
        return {"analyze": _analyze, "build": _build, "check": _check, "format": _format,
                "schools": _schools}[args.command](args)
    except (MarkdownError, StructureError, ProfileError, BuildError, OSError, UnicodeDecodeError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1
