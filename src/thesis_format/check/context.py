"""The document as the checks see it: blocks with their role, chapter and section."""
from __future__ import annotations

import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

from docx.document import Document
from lxml import etree

from thesis_format.analyze.docx_analyzer import analyze_docx
from thesis_format.analyze.docx_preflight import open_docx
from thesis_format.analyze.docx_reader import W, body_blocks, in_textbox, norm, para_text
from thesis_format.check.report import WARNING, Report
from thesis_format.check.resolve import Resolver
from thesis_format.errors import BuildError
from thesis_format.profile import Profile
from thesis_format.structure import LOW_CONFIDENCE, StructureError, load_structure, sha256_of

UNKNOWN = "unknown"
#: roles whose text starts a new chapter or part (the "chapter" shown in a report location)
_CHAPTER_ROLES = ("heading_1", "conclusion", "references_heading", "acknowledgement", "appendix_heading")
#: roles that end an appendix
_APPENDIX_ENDS = ("heading_1", "conclusion", "references_heading", "acknowledgement")


@dataclass
class Block:
    index: int  # 1-based, the same number structure.json uses
    element: etree._Element
    role: str
    confidence: float
    confirmed: bool
    text: str
    chapter: str  # text of the nearest chapter or part title above (or at) this block
    in_appendix: bool
    section: int  # 1-based section the block belongs to

    @property
    def is_table(self) -> bool:
        return self.element.tag != W + "p"

    @property
    def low_confidence(self) -> bool:
        """The role is a guess: format problems of such a block are warnings, not errors."""
        return self.confidence < LOW_CONFIDENCE and not self.confirmed

    @property
    def where(self) -> str:
        excerpt = " ".join(self.text.split())
        if len(excerpt) > 14:
            excerpt = excerpt[:14] + "…"
        place = f"第 {self.index} 块" + (f"「{excerpt}」" if excerpt else "")
        return place + (f"（{self.chapter}）" if self.chapter else "")

    def paragraphs(self) -> list[etree._Element]:
        """The paragraph itself, or every paragraph of a table or content control (text boxes excluded)."""
        if self.element.tag == W + "p":
            return [self.element]
        return [p for p in self.element.iter(W + "p") if not in_textbox(p)]


@dataclass
class Context:
    path: Path
    doc: Document
    profile: Profile
    report: Report
    blocks: list[Block]
    has_roles: bool
    resolver: Resolver
    _footnotes: Optional[dict] = field(default=None, repr=False)

    def footnote_paragraphs(self, note_id: str) -> list[etree._Element]:
        """The paragraphs of footnote ``note_id`` (empty when the document has no such footnote)."""
        if self._footnotes is None:
            self._footnotes = {}
            for part in self.doc.part.package.iter_parts():
                if str(part.partname) == "/word/footnotes.xml":
                    root = etree.fromstring(part.blob, etree.XMLParser(resolve_entities=False, no_network=True))
                    for note in root.findall(W + "footnote"):
                        self._footnotes[note.get(W + "id")] = list(note.iter(W + "p"))
        return self._footnotes.get(note_id, [])


def _read_roles(path: Path, structure_path: Optional[Path], count: int, report: Report):
    """``(roles, where they came from)``; roles is a list of ``(role, confidence, confirmed)`` or None."""
    if structure_path is not None:
        try:
            structure = load_structure(structure_path)
        except StructureError as exc:
            report.add(WARNING, "roles.structure_mismatch", f"structure.json 读不了（{exc}），改用自动识别")
        else:
            if structure.sha256 == sha256_of(path) and len(structure.blocks) == count:
                confirmed = sum(1 for b in structure.blocks if b.confirmed)
                return ([(b.role, b.confidence, b.confirmed) for b in structure.blocks],
                        f"{structure_path.name}（{confirmed} 个块已人工确认）")
            report.add(WARNING, "roles.structure_mismatch",
                       f"{structure_path.name} 对应的不是这个文件（sha256 或块数不一致），改用自动识别")
    with tempfile.TemporaryDirectory() as folder:
        try:
            analysis = analyze_docx(path, Path(folder) / "structure.json")
        except BuildError as exc:
            report.add(WARNING, "roles.unavailable", f"没法自动识别段落角色，格式、引用、编号检查已跳过：{exc}")
            return None, "无（识别失败）"
    return [(b.role, b.confidence, b.confirmed) for b in analysis.structure.blocks], "自动识别（analyze）"


def _title_set(profile: Profile) -> set[str]:
    keys = ("abstract", "abstract_en", "toc", "figures", "tables", "symbols")
    titles = {profile.parts[k].title for k in keys}
    titles |= {f.text for f in (profile.declaration.fragments if profile.declaration else []) if f.kind == "title"}
    return {norm(t).lower() for t in titles}


def build_context(path: Path, profile: Profile, structure_path: Optional[Path], report: Report) -> Context:
    doc = open_docx(str(path))
    elements = body_blocks(doc)
    roles, report.roles_from = _read_roles(path, structure_path, len(elements), report)
    titles = _title_set(profile)
    blocks: list[Block] = []
    chapter, in_appendix, section = "", False, 1
    for n, element in enumerate(elements, start=1):
        role, confidence, confirmed = roles[n - 1] if roles else (UNKNOWN, 0.0, False)
        if element.tag == W + "p":
            text = para_text(element)
        else:
            text = " ".join(para_text(p) for p in element.iter(W + "p") if not in_textbox(p))
        if role in _CHAPTER_ROLES or (role in ("discard", UNKNOWN) and norm(text).lower() in titles):
            chapter = " ".join(text.split())
        if role in _APPENDIX_ENDS:
            in_appendix = False
        elif role == "appendix_heading":
            in_appendix = True
        blocks.append(Block(n, element, role, confidence, confirmed, text, chapter, in_appendix, section))
        if element.tag == W + "p" and element.find(f"{W}pPr/{W}sectPr") is not None:
            section += 1
    return Context(path, doc, profile, report, blocks, roles is not None, Resolver(doc))
