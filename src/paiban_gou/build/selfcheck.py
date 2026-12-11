"""A minimal self-check of a generated file (the full ``check`` command comes later).

It reopens the file with python-docx and verifies the things whose absence would
make the output useless: styles, section count, page number formats, header text,
the PAGE and TOC fields and the update-fields flag. Fields and settings are read
from the XML by namespace, not by searching for text, so ordinary text such as
"PAGE" or "TOC \\o" cannot pass for a field.
"""
from __future__ import annotations

import zipfile
from dataclasses import dataclass
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from lxml import etree

from paiban_gou.build.front_matter import blank_pages_of
from paiban_gou.layout.sections import SectionPlan
from paiban_gou.layout.styles import profile_style_ids
from paiban_gou.layout.toc import LIST_STYLE_KEY, list_instruction
from paiban_gou.profile import Profile


@dataclass
class Field:
    instruction: str = ""
    separated: bool = False
    closed: bool = False


def read_fields(root: etree._Element) -> list[Field]:
    """Complex fields in document order: ``begin`` / ``instrText`` / ``separate`` / ``end``."""
    fields: list[Field] = []
    stack: list[Field] = []
    for node in root.iter(qn("w:fldChar"), qn("w:instrText")):
        if node.tag == qn("w:instrText"):
            if stack:
                stack[-1].instruction += node.text or ""
            continue
        kind = node.get(qn("w:fldCharType"))
        if kind == "begin":
            stack.append(Field())
            fields.append(stack[-1])
        elif kind == "separate" and stack:
            stack[-1].separated = True
        elif kind == "end" and stack:
            stack.pop().closed = True
    return fields


def _is_true(element: etree._Element | None) -> bool:
    """A boolean element: present without ``w:val`` means true."""
    if element is None:
        return False
    return element.get(qn("w:val"), "true").lower() in ("true", "1", "on")


def _complete(field: Field) -> bool:
    return field.separated and field.closed


def selfcheck(path: Path, profile: Profile, plans: list[SectionPlan],
              lists: tuple[str, ...] | list[str] = ()) -> list[str]:
    """Return a list of problems (empty when the file looks right).

    ``lists`` are the lists that were built; a figure or table list needs its own ``TOC \\t`` field.
    """
    problems: list[str] = []
    try:
        doc = Document(str(path))
    except Exception as exc:  # the file must at least open
        return [f"python-docx 无法重新打开生成的文件：{exc}"]

    # styles: every style present, key fonts and sizes as configured
    ids = {s.get(qn("w:styleId")) for s in doc.styles.element.findall(qn("w:style"))}
    for key, sid in profile_style_ids(profile).items():
        if sid not in ids:
            problems.append(f"缺少样式 {sid}（{key}）")
    for key, sid in (("heading_1", "Heading1"), ("body", "ThesisBody")):
        found = doc.styles.element.xpath(f'w:style[@w:styleId="{sid}"]')
        if not found:
            continue
        spec = profile.styles[key]
        cjk = profile.cjk_font(spec)
        fonts = found[0].find(qn("w:rPr")).find(qn("w:rFonts"))
        if fonts.get(qn("w:eastAsia")) != cjk:
            problems.append(f"样式 {sid} 的中文字体不是 {cjk}")
        if found[0].find(qn("w:rPr")).find(qn("w:sz")).get(qn("w:val")) != str(int(spec.size * 2)):
            problems.append(f"样式 {sid} 的字号不对")

    # sections: page number format, own header text, a complete PAGE field in the footer
    sections = doc.sections
    if len(sections) != len(plans):
        problems.append(f"节数是 {len(sections)}，应为 {len(plans)}")
    for n, (section, plan) in enumerate(zip(sections, plans), start=1):
        pg = section._sectPr.find(qn("w:pgNumType"))
        if pg is None or pg.get(qn("w:fmt")) != plan.num_fmt:
            problems.append(f"第 {n} 节的页码格式不是 {plan.num_fmt}")
        elif (pg.get(qn("w:start")) or None) != (str(plan.num_start) if plan.num_start else None):
            problems.append(f"第 {n} 节的页码起始值不对")
        if section.header.is_linked_to_previous:
            problems.append(f"第 {n} 节的页眉链接到了前一节")
        else:
            text = section.header.paragraphs[0].text
            expected = plan.header_text(profile)
            if text != expected:
                problems.append(f"第 {n} 节的页眉是 {text!r}，应为 {expected!r}")
        if section.footer.is_linked_to_previous:
            problems.append(f"第 {n} 节的页脚链接到了前一节")
        page_fields = [f for f in read_fields(section.footer._element) if f.instruction.strip() == "PAGE"]
        if plan.show_number and not any(_complete(f) for f in page_fields):
            problems.append(f"第 {n} 节的页脚没有完整的 PAGE 域（begin、separate、end）")
        elif not plan.show_number and page_fields:
            problems.append(f"第 {n} 节不该有页码，页脚里却有 PAGE 域")

    with zipfile.ZipFile(path) as z:
        document_xml = etree.fromstring(z.read("word/document.xml"))
        settings_xml = etree.fromstring(z.read("word/settings.xml"))

    # fields in the body: all closed, the main TOC complete, the declaration TC entry present
    fields = read_fields(document_xml)
    if any(not f.closed for f in fields):
        problems.append("文档里有没有结束的域（缺少 end）")
    toc = [f for f in fields if f.instruction.strip().startswith("TOC \\o")]
    if not any(_complete(f) for f in toc):
        problems.append("文档里没有完整的目录域（TOC \\o，需要 begin、separate、end）")
    for key in (k for k in lists if k in LIST_STYLE_KEY):  # figures and tables have a TOC \\t field
        wanted = list_instruction(profile, key)
        if not any(f.instruction.strip() == wanted and _complete(f) for f in fields):
            problems.append(f"启用了「{profile.parts[key].title}」，但文档里没有完整的域 {wanted}")
    entry = profile.declaration_toc_entry
    blank = blank_pages_of(doc)
    if entry and not (blank is not None and blank.declaration):  # blank pages are not in the contents
        if not any(f.instruction.strip().startswith(f'TC "{entry}"') and "\\l 1" in f.instruction for f in fields):
            problems.append(f"声明页缺少目录条目的 TC 域「{entry}」")
        if toc and not any("\\f" in f.instruction.split() for f in toc):
            problems.append("目录域没有 \\f 开关，收不到声明页的 TC 条目")

    # settings: no attached template (§7); updateFields must be switched on, not merely present
    if settings_xml.find(qn("w:attachedTemplate")) is not None:
        problems.append("settings.xml 里有 attachedTemplate")
    if profile.toc.update_fields_on_open and not _is_true(settings_xml.find(qn("w:updateFields"))):
        problems.append("settings.xml 里的 updateFields 没有打开")
    return problems
