"""Word draft samples, generated in code (no binary file is committed).

``make_compliant_draft`` builds a draft whose *content* is fine but whose format is a mess:
hand-typed numbers, direct fonts and colours, 1.5 line spacing, theme fonts, a comment,
a hyperlink, a footnote, a picture, OMML and OLE (MathType-like) formulas, a table with a
two-row header and merged cells. The ``make_*`` problem samples each add one known problem.
"""
from __future__ import annotations

import zipfile
from pathlib import Path

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Mm

NS = (
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
    'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
)
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
OLE_CT = "application/vnd.openxmlformats-officedocument.oleObject"

#: what a hand-formatted draft looks like: Arial / 楷体, red, 15 pt, theme font attributes
MESSY_RPR = (
    '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="楷体" w:cs="Arial" w:asciiTheme="majorHAnsi" '
    'w:eastAsiaTheme="majorEastAsia"/><w:color w:val="C00000"/><w:sz w:val="30"/><w:szCs w:val="30"/>'
)
MESSY_PPR = (
    '<w:keepNext/><w:spacing w:before="120" w:after="120" w:line="360" w:lineRule="auto"/>'
    '<w:ind w:firstLine="480"/><w:jc w:val="left"/>'
)


def esc(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def run(text: str, *, b=False, i=False, u=False, sup=False, sub=False, messy=True) -> str:
    """One run; ``messy`` adds direct font, colour and size (in schema order)."""
    rpr = ""
    if messy:
        rpr += '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="楷体" w:cs="Arial" w:asciiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia"/>'
    rpr += "<w:b/><w:bCs/>" if b else ""
    rpr += "<w:i/><w:iCs/>" if i else ""
    rpr += '<w:color w:val="C00000"/><w:sz w:val="30"/><w:szCs w:val="30"/>' if messy else ""
    rpr += '<w:u w:val="single"/>' if u else ""
    rpr += '<w:vertAlign w:val="superscript"/>' if sup else ""
    rpr += '<w:vertAlign w:val="subscript"/>' if sub else ""
    return f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{esc(text)}</w:t></w:r>'


def para(content, *, style: str | None = None, messy: bool = True, ppr: str = "", extra_ppr: str = "") -> str:
    """A paragraph from a text or a list of run/other XML strings."""
    runs = run(content, messy=messy) if isinstance(content, str) and content else (content or "")
    if not isinstance(runs, str):
        runs = "".join(runs)
    pstyle = f'<w:pStyle w:val="{style}"/>' if style else ""
    body = ppr or (MESSY_PPR if messy else "")
    return f"<w:p><w:pPr>{pstyle}{extra_ppr}{body}</w:pPr>{runs}</w:p>"


def bookmarked(text: str, bookmark_id: int, name: str, *, messy: bool = False) -> list[str]:
    """Runs for ``text`` surrounded by a bookmark (the target of a contents entry)."""
    return [f'<w:bookmarkStart w:id="{bookmark_id}" w:name="{name}"/>', run(text, messy=messy), f'<w:bookmarkEnd w:id="{bookmark_id}"/>']


def tab() -> str:
    return "<w:r><w:tab/></w:r>"


def omath(inner: str = "<m:r><m:t>x</m:t></m:r>") -> str:
    return f"<m:oMath>{inner}</m:oMath>"


def append_xml(doc, xml: str):
    """Parse ``xml`` (one or more elements) and add them before the body's final sectPr."""
    wrapper = parse_xml(f"<w:wrapper {NS}>{xml}</w:wrapper>")
    body = doc.element.body
    sect = body.find(qn("w:sectPr"))
    added = []
    for child in list(wrapper):
        sect.addprevious(child)
        added.append(child)
    return added


def add_footnotes_part(doc, notes: dict[int, str]) -> None:
    """footnotes.xml with the two separators and ``notes``; the settings point at the separators."""
    items = (
        '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
        '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
    )
    for fid, text in notes.items():
        items += (
            f'<w:footnote w:id="{fid}"><w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr>'
            f'<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>'
            f'{run(" " + text)}</w:p></w:footnote>'
        )
    blob = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes {NS}>{items}</w:footnotes>'.encode()
    part = Part(PackURI("/word/footnotes.xml"), "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
                blob, doc.part.package)
    doc.part.relate_to(part, RT.FOOTNOTES)
    settings = doc.settings.element
    pr = parse_xml(f'<w:footnotePr {NS}><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>')
    settings.find(qn("w:compat")).addprevious(pr)


def add_vml_part(doc) -> None:
    """A legacy VML drawing part that nothing in the body refers to (python-docx knows nothing about it)."""
    part = Part(PackURI("/word/drawings/vmlDrawing1.vml"), "application/vnd.openxmlformats-officedocument.vmlDrawing",
                b"<xml/>", doc.part.package)
    doc.part.relate_to(part, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing")


def footnote_ref(fid: int) -> str:
    return f'<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="{fid}"/></w:r>'


def add_ole_formula(doc, png: Path) -> str:
    """A MathType-like object run: a preview picture plus an embedded binary (not a real MathType object)."""
    rid_img, _ = doc.part.get_or_add_image(str(png))
    ole = Part(PackURI("/word/embeddings/oleObject1.bin"), OLE_CT, b"\xd0\xcf\x11\xe0 fake ole payload", doc.part.package)
    rid_ole = doc.part.relate_to(ole, RT.OLE_OBJECT)
    return (
        '<w:r><w:object w:dxaOrig="1200" w:dyaOrig="360"><v:shape id="_x0000_i1025" type="#_x0000_t75" '
        'style="width:60pt;height:18pt" o:ole=""><v:imagedata r:id="%s" o:title=""/></v:shape>'
        '<o:OLEObject Type="Embed" ProgID="Equation.DSMT4" ShapeID="_x0000_i1025" DrawAspect="Content" '
        'ObjectID="_1" r:id="%s"/></w:object></w:r>' % (rid_img, rid_ole)
    )


_EXTRA_STYLES = (
    '<w:style %s w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="8296"/></w:tabs></w:pPr></w:style>'
    '<w:style %s w:type="paragraph" w:styleId="TOC2"><w:name w:val="toc 2"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:ind w:left="420"/></w:pPr></w:style>'
    # Chinese Word uses ids such as "a3" for "Hyperlink": build maps styles by name, not by id
    '<w:style %s w:type="character" w:styleId="a3"><w:name w:val="Hyperlink"/>'
    '<w:rPr><w:color w:val="0000FF"/><w:u w:val="single"/></w:rPr></w:style>'
    '<w:style %s w:type="paragraph" w:customStyle="1" w:styleId="MyBody"><w:name w:val="我的正文"/>'
    '<w:basedOn w:val="Normal"/><w:rPr><w:rFonts w:ascii="Arial" w:asciiTheme="minorHAnsi"/></w:rPr></w:style>'
)


def _fresh_document():
    doc = Document()
    styles = doc.styles.element
    for style in parse_xml(f"<w:wrapper {NS}>{_EXTRA_STYLES % ((NS,) * 4)}</w:wrapper>"):
        styles.append(style)
    return doc


def _toc_entry(text: str, page: str, anchor: str, style: str, *, first=False, last=False) -> str:
    begin = (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' if first else ""
    )
    link = (
        f'<w:hyperlink w:anchor="{anchor}" w:history="1">{run(text, messy=False)}{tab()}'
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r><w:instrText xml:space="preserve"> PAGEREF {anchor} \\h </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        f'{run(page, messy=False)}<w:r><w:fldChar w:fldCharType="end"/></w:r></w:hyperlink>'
    )
    end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>' if last else ""
    return para([begin + link + end], style=style, messy=False)


def _table_xml() -> str:
    def cell(text, *, span=0, vmerge=None, width=2000):
        pr = f'<w:tcW w:w="{width}" w:type="dxa"/>'
        pr += f'<w:gridSpan w:val="{span}"/>' if span else ""
        pr += ('<w:vMerge w:val="restart"/>' if vmerge == "restart" else "<w:vMerge/>") if vmerge else ""
        pr += '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>' if vmerge or span else ""
        small = '<w:rPr><w:sz w:val="21"/></w:rPr>'
        runs = f'<w:r>{small}<w:t xml:space="preserve">{esc(text)}</w:t></w:r>' if text else ""
        return f'<w:tc><w:tcPr>{pr}</w:tcPr><w:p><w:pPr><w:jc w:val="left"/></w:pPr>{runs}</w:p></w:tc>'

    rows = [
        [cell("类别", vmerge="restart"), cell("样本数", span=2, width=4000)],
        [cell("", vmerge="continue"), cell("训练"), cell("测试")],
        [cell("划痕"), cell("1200[5]"), cell("300")],
        [cell("污点"), cell("900"), cell("225")],
    ]
    body = "".join(f"<w:tr>{''.join(r)}</w:tr>" for r in rows)
    return (
        '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/><w:tblInd w:w="108" w:type="dxa"/>'
        '<w:tblLook w:val="04A0"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/>'
        f'<w:gridCol w:w="2000"/></w:tblGrid>{body}</w:tbl>'
    )


#: variants of the compliant draft: the first ten carry one known problem; the last five are structures that must
#: not lose anything (loose bookmarks, a paragraph that only holds an anchor, a symbol list with a note and a second
#: table, a picture inside the abstract) or must be refused (a body-level ``w:altChunk``)
PROBLEMS = ("heading_citation", "revisions", "duplicate_figure", "unsupported_sdt", "no_abstract", "heading_in_appendix",
            "textbox", "wide_picture", "reference_gap", "chapter_number_mismatch",
            "body_markers", "anchor_paragraph", "alt_chunk", "symbols_with_note", "figure_in_abstract", "no_references",
            "symbols_note_first", "heading_digit_title", "no_conclusion", "no_acknowledgement", "no_keywords")

_REVISIONS = (
    '<w:p><w:r><w:t>原文</w:t></w:r><w:ins w:id="101" w:author="审阅者" w:date="2026-01-01T00:00:00Z">'
    '<w:r><w:t>新增的字</w:t></w:r></w:ins><w:del w:id="102" w:author="审阅者" w:date="2026-01-01T00:00:00Z">'
    '<w:r><w:delText>删掉的字</w:delText></w:r></w:del></w:p>'
)
_SDT = (
    '<w:sdt><w:sdtPr><w:alias w:val="控件"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>内容控件里的文字</w:t></w:r></w:p>'
    '</w:sdtContent></w:sdt>'
)
_TEXTBOX = (
    '<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" '
    'simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
    '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>'
    '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="1800000" cy="360000"/>'
    '<wp:wrapNone/><wp:docPr id="50" name="文本框"/><wp:cNvGraphicFramePr/>'
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData '
    'uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:txbx><w:txbxContent>'
    '<w:p><w:r><w:rPr><w:sz w:val="40"/></w:rPr><w:t>文本框里的字</w:t></w:r></w:p></w:txbxContent></wps:txbx>'
    '<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback>'
    '<w:pict><v:shape id="tb1"><v:textbox><w:txbxContent><w:p><w:r><w:t>文本框里的字</w:t></w:r></w:p>'
    '</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>'
)


def _small_table(*rows: list[str]) -> str:
    def cell(text):
        return f'<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>{esc(text)}</w:t></w:r></w:p></w:tc>'

    grid = "".join('<w:gridCol w:w="2000"/>' for _ in rows[0])
    body = "".join(f"<w:tr>{''.join(cell(c) for c in row)}</w:tr>" for row in rows)
    return f'<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>{grid}</w:tblGrid>{body}</w:tbl>'


def make_compliant_draft(path: Path, png: Path, *, problem: str | None = None) -> Path:
    """The "compliant but messy" draft; see the module docstring. Returns ``path``.

    ``problem`` (one of ``PROBLEMS``) adds that one known problem and nothing else.
    """
    assert problem is None or problem in PROBLEMS, problem
    doc = _fresh_document()
    sect = doc.sections[0]
    sect.header.paragraphs[0].text = "旧封面页眉"
    sect.footer.paragraphs[0].text = "旧封面页脚"

    # cover: two big centred lines, a title line, and a section break after it
    big = centre = '<w:jc w:val="center"/>'
    append_xml(doc, para("北京印刷学院", ppr=big) + para("硕士学位论文", ppr=big)
               + para("论文题目：基于深度学习的缺陷检测方法研究", ppr=big) + para("", ppr=big))
    doc.add_section()
    body_sect = doc.sections[-1]
    body_sect.header.is_linked_to_previous = False
    body_sect.header.paragraphs[0].text = "旧正文页眉"
    body_sect.footer.is_linked_to_previous = False
    body_sect.footer.paragraphs[0].text = "旧正文页脚"

    # abstract (the title has spaces inside), keywords, English abstract
    if problem != "no_abstract":
        append_xml(doc, para("摘  要", ppr=centre))
        append_xml(doc, para([run("针对工业表面缺陷检测问题，本文提出一种") + run("注意力", b=True) + run("机制", i=True)
                              + run("改进的检测网络，面积为 m") + run("2", sup=True) + run("。")]))
        append_xml(doc, para("实验表明，该方法的检测精度提升明显。"))
        if problem == "figure_in_abstract":
            inside = doc.add_paragraph()
            inside.add_run().add_picture(str(png), width=Mm(40))
            append_xml(doc, para("图1-1 摘要里的图", ppr=centre))
        if problem != "no_keywords":
            append_xml(doc, para([run("关键词：", b=True) + run("深度学习；缺陷检测；注意力机制")]))
        append_xml(doc, para("ABSTRACT", ppr=centre))
        append_xml(doc, para("This thesis studies surface defect detection."))
        append_xml(doc, para([run("Keywords: ", b=True) + run("deep learning; defect detection")]))

    # the old table of contents: a title, TOC-styled entries inside one TOC field, a page break
    append_xml(doc, para("目  录", ppr=centre))
    append_xml(doc, _toc_entry("第1章 绪论", "1", "_Toc1", "TOC1", first=True))
    append_xml(doc, _toc_entry("1.1 研究背景", "1", "_Toc2", "TOC2"))
    append_xml(doc, _toc_entry("第二章 方法设计", "5", "_Toc3", "TOC1", last=True))
    append_xml(doc, '<w:p><w:r><w:br w:type="page"/></w:r></w:p>')

    if problem == "symbols_note_first":
        append_xml(doc, para("主要符号说明", ppr=centre) + para("下表按英文字母排列。") + _small_table(["符号", "含义", "单位"], ["N", "样本数", "个"]))
    if problem == "symbols_with_note":
        append_xml(doc, para("主要符号说明", ppr=centre) + _small_table(["符号", "含义", "单位"], ["N", "样本数", "个"])
                   + para("表中单位均为国际单位。") + _small_table(["符号", "含义"], ["R", "召回率"]))

    # chapter 1
    append_xml(doc, para(bookmarked("第1章 绪论", 11, "_Toc1"), style="Heading1", messy=False))
    heading = "1.1 研究背景[1]" if problem == "heading_citation" else "1.1 研究背景"
    append_xml(doc, para(bookmarked(heading, 12, "_Toc2", messy=True), ppr=MESSY_PPR))
    if problem == "revisions":
        append_xml(doc, _REVISIONS)
    if problem == "unsupported_sdt":
        append_xml(doc, _SDT)
    if problem == "textbox":
        append_xml(doc, _TEXTBOX)
    link_rid = doc.part.relate_to("https://example.com/paper", RT.HYPERLINK, is_external=True)
    append_xml(doc, para([
        run("近年来深度学习发展迅速"), run("[1]"), run("，在工业检测领域应用广泛"),
        run("[2"), run(","), run("3]"), run("。详见"),
        f'<w:hyperlink r:id="{link_rid}"><w:r><w:rPr><w:rStyle w:val="a3"/></w:rPr><w:t>项目主页</w:t></w:r></w:hyperlink>',
        run("。")]))
    add_footnotes_part(doc, {1: "作者的补充说明[6]。"})
    add_vml_part(doc)
    append_xml(doc, para([
        run("本文的"), run("加粗", b=True), run("、"), run("斜体", i=True), run("、"), run("下划线", u=True),
        run("文字，以及 x"), run("2", sup=True), run(" 与 H"), run("2", sub=True), run("O 都要保留。"),
        footnote_ref(1)]))
    commented = append_xml(doc, para([run("这一句带批注。"), run("其中变量"), omath(), run("为输入。")]))[0]
    from docx.text.paragraph import Paragraph
    doc.add_comment(Paragraph(commented, doc._body).runs[:1], text="请补充依据", author="导师", initials="DS")
    append_xml(doc, para("研究内容", style="Heading2", messy=False,
                         extra_ppr='<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'))
    append_xml(doc, para("(1) 提出改进的检测网络；") + para("(2) 构建缺陷数据集。")
               + para("自动编号的列表项。", ppr='<w:spacing w:line="360" w:lineRule="auto"/>',
                      extra_ppr='<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>'))
    append_xml(doc, para("1.2.1 研究现状", ppr=MESSY_PPR))
    if problem == "body_markers":
        append_xml(doc, '<w:bookmarkStart w:id="20" w:name="loose"/>' + para("现有方法大致分为两类。")
                   + '<w:bookmarkEnd w:id="20"/>')
    else:
        append_xml(doc, para("现有方法大致分为两类。"))
    if problem == "heading_digit_title":  # a heading whose words begin with a digit, and a sentence that looks like one
        append_xml(doc, para("1.3 3D模型", ppr=MESSY_PPR) + para("1.5 倍提升", ppr=MESSY_PPR))
    if problem == "anchor_paragraph":
        append_xml(doc, '<w:p><w:bookmarkStart w:id="21" w:name="anchor_only"/><w:bookmarkEnd w:id="21"/></w:p>')
    if problem == "alt_chunk":
        append_xml(doc, '<w:altChunk r:id="rId99"/>')

    # picture and caption (the caption has a citation)
    pic_p = doc.add_paragraph()
    pic_p.add_run().add_picture(str(png), width=Mm(60))
    append_xml(doc, para("图1-1 整体技术路线[4]", ppr=centre))
    if problem in ("duplicate_figure", "wide_picture"):
        second = doc.add_paragraph()
        second.add_run().add_picture(str(png), width=Mm(200 if problem == "wide_picture" else 50))
        label = "图1-1 第二张图" if problem == "duplicate_figure" else "图1-2 过宽的图"
        append_xml(doc, para(label, ppr=centre))

    # table caption and table
    append_xml(doc, para("表1-1 实验统计", ppr=centre) + _table_xml())
    append_xml(doc, para("表中数据来自自建数据集。"))

    # equations: OMML with a half-width number, a display-only OMML, a MathType-like object, a full-width number
    append_xml(doc, para([tab() + omath("<m:r><m:t>E=mc</m:t></m:r><m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e>"
                                        "<m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup>") + tab() + run("(1-1)")], ppr=""))
    append_xml(doc, para([tab() + omath() + tab() + run("（1-2）", messy=False)], ppr=""))
    ole = add_ole_formula(doc, png)
    append_xml(doc, para([tab() + ole + tab() + run("(1-3)")], ppr=""))

    # chapter 2: Chinese numeral, a heading made only by font, a bold short line
    chapter_2 = "第三章 方法设计" if problem == "chapter_number_mismatch" else "第二章 方法设计"
    append_xml(doc, para(bookmarked(chapter_2, 13, "_Toc3", messy=True), ppr=MESSY_PPR))
    append_xml(doc, para("2.1 网络结构", style="Heading2", messy=False))
    append_xml(doc, para("网络由骨干、颈部和检测头三部分组成。"))
    append_xml(doc, para([run("实验设置", b=True)], ppr=centre))
    append_xml(doc, para("实验在单张显卡上完成。"))

    # conclusion, references, appendix, acknowledgement
    if problem != "no_conclusion":
        append_xml(doc, para("结论", style="Heading1", messy=False) + para("本文完成了缺陷检测方法的研究。"))
    if problem != "no_references":
        append_xml(doc, para("参考文献", style="Heading1", messy=False))
        numbers = (1, 2, 4) if problem == "reference_gap" else (1, 2, 3)
        for n, text in zip(numbers, ("张三. 深度学习综述[J]. 计算机学报, 2020, 43(1): 1-20.",
                                     "Li S. Surface defect detection[J]. IEEE TIP, 2021, 30: 100-110.",
                                     "王五, 赵六. 注意力机制研究进展[J]. 自动化学报, 2022, 48(3): 300-315.")):
            append_xml(doc, para(f"[{n}] {text}"))
    append_xml(doc, para("附录A 网络结构参数", ppr=centre) + para("表A-1 给出了各层的参数设置。"))
    if problem == "heading_in_appendix":
        append_xml(doc, para("A.1 参数说明", style="Heading2", messy=False))
    if problem != "no_acknowledgement":
        append_xml(doc, para("致  谢", style="Heading1", messy=False) + para("感谢导师的悉心指导。"))

    # an old declaration page
    append_xml(doc, para("独创性声明", ppr=centre) + para("旧稿里的声明正文第一段。")
               + para("学位论文作者签名：　　　　签字日期：") + para("学位论文授权使用声明", ppr=centre)
               + para("旧稿里的授权声明正文。"))
    doc.save(str(path))
    return path


def edit_part(src: Path, dst: Path, part: str, edit) -> Path:
    """Copy ``src`` to ``dst``, replacing the text of one part with ``edit(text)``."""
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == part:
                data = edit(data.decode("utf-8")).encode("utf-8")
            zout.writestr(item, data)
    return dst
