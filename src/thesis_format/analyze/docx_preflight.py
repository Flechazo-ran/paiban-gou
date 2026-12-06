"""Checks that run before a Word draft is analyzed or built.

Tracked changes stop the run: the program does not decide which version of the text to keep.
Comments are kept and only announced. Text boxes are listed because their text is not re-formatted.
"""
from __future__ import annotations

import zipfile
from collections import Counter
from pathlib import Path

from docx import Document
from docx.document import Document as DocumentType
from docx.opc.exceptions import PackageNotFoundError
from lxml import etree

from thesis_format.analyze.docx_reader import BLOCK_TAGS, BODY_MARKER_TAGS, MC, W, body_blocks, is_discardable_sdt
from thesis_format.errors import BuildError

#: Every tracked-change element of ECMA-376 (the types derived from CT_TrackChange, plus
#: the range markers of moves and custom XML and the grid change), with the label shown to the user.
REVISION_LABELS: dict[str, str] = {
    "ins": "插入", "del": "删除", "moveFrom": "移动", "moveTo": "移动",
    "moveFromRangeStart": "移动", "moveToRangeStart": "移动",
    "rPrChange": "文字格式修订", "pPrChange": "段落格式修订", "sectPrChange": "分节格式修订",
    "tblPrChange": "表格格式修订", "tblPrExChange": "表格格式修订", "tcPrChange": "表格格式修订",
    "trPrChange": "表格格式修订", "tblGridChange": "表格格式修订",
    "numberingChange": "编号修订", "cellIns": "单元格修订", "cellDel": "单元格修订", "cellMerge": "单元格修订",
    "customXmlInsRangeStart": "自定义标记修订", "customXmlDelRangeStart": "自定义标记修订",
    "customXmlMoveFromRangeStart": "自定义标记修订", "customXmlMoveToRangeStart": "自定义标记修订",
}
_REVISION_TAGS = {W + name: label for name, label in REVISION_LABELS.items()}


class RevisionError(BuildError):
    """The draft contains tracked changes."""


class UnsupportedDocxError(BuildError):
    """The draft uses a structure the program cannot place safely."""


class InvalidDocxError(BuildError):
    """The file is not a readable .docx."""


_OLE_MAGIC = b"\xd0\xcf\x11\xe0"  # an OLE compound file: an encrypted .docx, or a .doc given the wrong extension


def _head(source) -> bytes:
    """The first bytes of a path or of a file object (its position is kept)."""
    if hasattr(source, "read"):
        position = source.tell()
        head = source.read(4)
        source.seek(position)
        return head
    with open(source, "rb") as handle:
        return handle.read(4)


def open_docx(source) -> Document:
    """Open a .docx (path or file object); a missing, an encrypted or a broken file becomes its own Chinese error."""
    if not hasattr(source, "read"):
        if not Path(source).is_file():
            raise InvalidDocxError(f"文件不存在：{source}，请检查路径")
    if _head(source) == _OLE_MAGIC:
        raise InvalidDocxError("文件是加密的，或者是把 .doc 改了扩展名的旧版文件（OLE 复合文档），程序打不开。"
                               "加密的请先在 Word 或 WPS 里取消密码；.doc 请用 WPS 或 Word 另存为 .docx，再重新运行")
    try:
        return Document(source)
    except (PackageNotFoundError, zipfile.BadZipFile, KeyError, etree.XMLSyntaxError, ValueError) as exc:
        raise InvalidDocxError(f"不是有效的 .docx 文件，或者文件已经损坏（{type(exc).__name__}：{exc}）。"
                               ".doc 请先在 Word 或 WPS 里另存为 .docx") from exc


def _xml_parts(doc: DocumentType) -> list[tuple[str, etree._Element]]:
    """Every XML part of the package, headers and footers included: tracked changes there count as well."""
    parts = []
    for part in doc.part.package.iter_parts():
        name = str(part.partname)
        if not name.endswith(".xml"):
            continue
        try:
            parts.append((name, etree.fromstring(part.blob)))
        except etree.XMLSyntaxError as exc:
            raise InvalidDocxError(f"{name} 不是合法的 XML（{exc}），文件可能已经损坏，没法检查里面有没有修订") from exc
    return parts


def count_revisions(doc: DocumentType) -> Counter:
    """Tracked changes by label, over the whole package."""
    counts: Counter = Counter()
    for _, root in _xml_parts(doc):
        for node in root.iter():
            label = _REVISION_TAGS.get(node.tag)
            if label:
                counts[label] += 1
    return counts


def count_comments(doc: DocumentType) -> int:
    for name, root in _xml_parts(doc):
        if name == "/word/comments.xml":
            return len(root.findall(W + "comment"))
    return 0


def find_textboxes(doc: DocumentType) -> list[int]:
    """1-based block indexes of paragraphs that anchor a text box or a shape with text."""
    found = []
    for n, block in enumerate(body_blocks(doc), start=1):
        for box in block.iter(W + "txbxContent"):
            if not any(a.tag == MC + "Fallback" for a in box.iterancestors()):
                found.append(n)
                break
    return found


def check_body(doc: DocumentType) -> None:
    """Refuse what the build cannot place safely: a body child that is no block and no marker (``w:altChunk``,
    ``w:customXml``…), and a content control that is not a generated page.

    Bookmark and comment-range markers and the section properties are fine: the build carries them along.
    """
    allowed = BLOCK_TAGS + BODY_MARKER_TAGS + (W + "sectPr",)
    for n, child in enumerate(doc.element.body, start=1):
        if child.tag not in allowed:
            raise UnsupportedDocxError(
                f"正文的第 {n} 个子节点是 {etree.QName(child).localname}，程序没法安全地处理它，继续的话它里面的内容会丢。"
                "请在 Word 或 WPS 里把它的内容变成普通段落或表格，保存后重新运行。")
    for n, block in enumerate(body_blocks(doc), start=1):
        if block.tag == W + "sdt" and not is_discardable_sdt(block):
            raise UnsupportedDocxError(
                f"第 {n} 个块是内容控件（w:sdt），程序没法安全地处理它。"
                "请在 Word 或 WPS 里右键它，选「删除内容控件」（保留内容），保存后重新运行。")


def preflight(doc: DocumentType) -> list[str]:
    """Raise when the draft cannot be processed; otherwise return notices for the user.

    Order: tracked changes (anywhere in the package, headers and footers too), then structures the
    build cannot place (:func:`check_body`). Comments are only announced.
    """
    revisions = count_revisions(doc)
    if revisions:
        detail = "，".join(f"{label} {count} 处" for label, count in revisions.items())
        raise RevisionError(
            f"初稿里有修订（{detail}）。程序不替你决定保留哪个版本的文字，"
            "请先在 WPS 或 Word 里接受或拒绝全部修订，保存后再重新运行。"
        )
    check_body(doc)
    notices = []
    comments = count_comments(doc)
    if comments:
        notices.append(f"初稿里有 {comments} 条批注，批注会保留在副本里。")
    return notices
