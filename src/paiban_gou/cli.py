"""Command line entry point for paiban-gou."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from paiban_gou import __version__
from paiban_gou.backup import keep_aside, make_backup, work_folder
from paiban_gou.analyze.docx_analyzer import analyze_docx
from paiban_gou.analyze.markdown_analyzer import analyze_markdown
from paiban_gou.build.continued import continue_tables
from paiban_gou.build.from_docx import build_from_docx
from paiban_gou.build.from_markdown import build_from_markdown
from paiban_gou.check.runner import run_check
from paiban_gou.contents import UPDATE_HOW, update_note
from paiban_gou.errors import BuildError, MarkdownError, refuse_overwrite
from paiban_gou.placeholders import summary
from paiban_gou.profile import ProfileError, load_profile
from paiban_gou.schools import shipped
from paiban_gou.structure import StructureError, load_structure, resolve_source


SCHOOL_HELP = "学校和学位，直接写中文也行（如「北京印刷学院专硕」「武科大硕士」），或配置名（bigc/master），或 profile.yaml 的路径；有哪些见 paiban-gou schools"


TEMPLATE_HELP = ("学校的论文模板（.docx）：初稿没有封面、声明页时用模板的（初稿自己有的，用初稿的）；"
                 "论文以带封面的那份文件为底稿，封面和声明页原样留在论文里（两个文件放不进一份时，声明页放进单独的文件 "
                 "<输出>_封面和声明.docx）。.doc 请先在 WPS 里另存为 .docx")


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
    build.add_argument("--template", help=TEMPLATE_HELP)
    build.add_argument("--partial", action="store_true",
                       help="只对 Word 初稿有效：初稿只有部分章节时，缺少的部分只给警告并跳过，不补占位页（默认会补）")
    check = sub.add_parser("check", help="检查任意 .docx 的格式、引用、编号，输出 Markdown 报告（有错误时退出码为 1）")
    check.add_argument("docx", help="要检查的 .docx，不限于本工具生成的")
    check.add_argument("--school", required=True, help=SCHOOL_HELP)
    check.add_argument("--structure", help="这个文件自己的 structure.json（sha256 要对得上），给了就用它里面确认过的角色")
    check.add_argument("-o", "--output", help="报告（.md）的输出路径，不给就打印到屏幕")
    tables = sub.add_parser("continue-tables",
                            help="续表：读 WPS 导出的 PDF，把跨页的表在断开处拆成续表，直接改这个文件（旧的备份进过程文件夹）")
    tables.add_argument("docx", help="排版后的 .docx（在 WPS 里打开、更新、保存过的也行）")
    tables.add_argument("--school", required=True, help=SCHOOL_HELP)
    tables.add_argument("--pdf", help="用 WPS 或 Word 从这个 docx 导出的 PDF，默认是 docx 旁边同名的 .pdf")
    tables.add_argument("-o", "--output", help="输出的 .docx，默认就是输入的文件（先备份进 <原名>过程/ 再改）")
    fmt = sub.add_parser("format", help="依次执行 analyze、build、check；程序没把握的块按猜测排版，在警告里列出")
    fmt.add_argument("input", help="Markdown（.md）或 Word 初稿（.docx）")
    fmt.add_argument("--school", required=True, help=SCHOOL_HELP)
    fmt.add_argument("-o", "--output", help="输出的 .docx，默认是输入文件旁边的 <输入名>_排版.docx")
    fmt.add_argument("--lists", help="清单选项，逗号分隔：figures,tables,symbols")
    fmt.add_argument("--partial", action="store_true", help="只对 Word 初稿有效：缺少的部分只给警告，不补占位页")
    fmt.add_argument("--template", help=TEMPLATE_HELP)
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
    work = work_folder(output)
    structure_path = work / f"{output.stem}.structure.json"
    reused = _reusable(structure_path, source)
    if reused:
        print(f"沿用 {structure_path}（源文件没有变，里面确认过的角色都保留）")
    else:
        _keep_confirmed_blocks(structure_path)
        code = _analyze(argparse.Namespace(input=args.input, output=str(structure_path)))
        if code:
            return code
    code = _build(argparse.Namespace(structure=str(structure_path), school=args.school, output=str(output),
                                     lists=args.lists, partial=args.partial, say_school=False,
                                     template=args.template))
    if code:
        return code
    failed = _check(argparse.Namespace(docx=str(output), school=args.school, structure=None,
                                       output=str(work / f"{output.stem}.check.md"), say_school=False))
    print(f"检查报告、structure.json 和备份在 {work.name}/ 里，交稿不用管它们")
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


#: exit code of ``continue-tables`` when tables were split but more wait for a PDF of the new file
EXIT_AGAIN = 5


def _continue_tables(args) -> int:
    profile = _load(args.school)
    source = Path(args.docx)
    if not source.is_file():
        print(f"错误：找不到 {source}", file=sys.stderr)
        return 1
    pdf = Path(args.pdf) if args.pdf else source.with_suffix(".pdf")
    if not pdf.is_file():
        print(f"错误：找不到 PDF {pdf}。请用 WPS 打开 {source.name}，{UPDATE_HOW}，保存，再「输出为 PDF」存在它旁边"
              "（文件名不改），然后重新运行", file=sys.stderr)
        return 1
    output = Path(args.output) if args.output else source
    in_place = output.resolve() == source.resolve()
    if not in_place:
        refuse_overwrite(output, pdf)
    work = work_folder(output)
    backup = make_backup(source, work) if in_place else (make_backup(output, work) if output.is_file() else None)
    result = continue_tables(source, pdf, profile, output)
    for label in result.not_found:
        print(f"警告：{label} 在 PDF 里没找到，没有处理。请核对 PDF 是不是从 {source.name} 导出的", file=sys.stderr)
    if result.output is None:
        if backup is not None:
            backup.unlink(missing_ok=True)
        print(f"PDF 里没有跨页的表，不用拆，{source.name} 没有改动。")
        return 0
    # the PDF next to the file no longer matches it: out of the way of the one to hand in (one given with --pdf stays)
    used = keep_aside(pdf, work, "续表前") if args.pdf is None else None
    if backup is not None:
        print(f"原来的 {source.name if in_place else output.name} 已备份到 {backup}")
    for split in result.splits:
        print(f"已拆开 {split.label}：前 {split.rows_before} 行留在上一页，后 {split.rows_after} 行做成续表，从第 {split.page} 页开始")
    for label in result.moved:
        print(f"{label} 在页尾只放得下表头和不到 2 行：已让整张表从下一页开始，不拆开")
    print(f"已写入 {result.output}" + (f"；用过的 PDF 挪到了 {work.name}/{used.name}" if used else ""))
    _check(argparse.Namespace(docx=str(result.output), school=args.school, structure=None,
                              output=str(work / f"{result.output.stem}.check.md"), say_school=False))
    name = result.output.name
    if result.deferred:
        listing = "、".join(dict.fromkeys(result.deferred))
        print(f"还有 {len(set(result.deferred))} 张表（{listing}）要等前面的表拆好后重新算断开的位置："
              f"请用 WPS 打开 {name}，{UPDATE_HOW}，保存，再「输出为 PDF」（文件名不改），然后运行同一条命令")
        return EXIT_AGAIN
    print(f"跨页的表都拆好了。请用 WPS 打开 {name}，{UPDATE_HOW}，再「输出为 PDF」看一遍；"
          "如果还有表断在页中间，再运行一次同一条命令")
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
    template = Path(args.template) if getattr(args, "template", None) else None
    if template is not None and not template.is_file():
        print(f"错误：找不到模板 {template}", file=sys.stderr)
        return 1
    output = Path(args.output)
    refuse_overwrite(output, structure_path, (structure_path.parent / load_structure(structure_path).source),
                     *([template] if template else []))
    work = work_folder(output)
    backup = make_backup(output, work) if output.is_file() else None  # a copy: when the build fails the old one is kept
    try:
        if word:
            result = build_from_docx(structure_path, profile, output, lists, args.partial, template=template)
        else:
            result = build_from_markdown(structure_path, profile, output, lists, template=template)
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
            listing = work / f"{output.stem}.renumber.txt"
            listing.parent.mkdir(parents=True, exist_ok=True)
            listing.write_text(report.summary() + "\n" + "\n".join(report.lines()) + "\n", encoding="utf-8")
            print(f"逐条改动写在 {listing}")
    for warning in result.warnings:
        print(f"警告 {warning}", file=sys.stderr)
    if written and result.placeholders:
        print(summary(result.placeholders))
    if written:
        for reminder in result.reminders:
            print(f"提醒：{reminder}")
    if result.problems:
        for problem in result.problems:
            print(f"自检未通过：{problem}", file=sys.stderr)
        if not written:
            print(f"没有写出 {result.path}（原来的文件没有动）。", file=sys.stderr)
        return 1
    wanted = lists if lists is not None else load_structure(structure_path).options.lists
    toc = profile.toc
    print(f"自检通过。{update_note(toc.placeholder, toc.list_placeholder, lists=bool({'figures', 'tables'} & set(wanted)))}。")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    if args.command is None:
        parser.print_help()
        return 0
    try:
        return {"analyze": _analyze, "build": _build, "check": _check, "format": _format,
                "schools": _schools, "continue-tables": _continue_tables}[args.command](args)
    except (MarkdownError, StructureError, ProfileError, BuildError, OSError, UnicodeDecodeError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1
