"""Number the figures, tables and formulas of a Word draft again, the way the school wants, and make the text follow.

The school wants "图1-1", "表5-1", "（2-1）" and, in an appendix, "表A-1" (a format with ``{chapter}``), or one
count through the whole thesis, "图7", "（3）" (a format without it), or no formula numbers at all
(``numbering.equation`` null). The draft has whatever the author typed ("表1", "表 1", "表2.3"). This module

1. walks the chapters and appendices in document order and gives every figure caption, table caption and
   numbered formula its new number (``n`` counts from 1 in each chapter, per kind, when the format has
   ``{chapter}``; otherwise it never starts again, an appendix continuing after the body). A formula keeps the
   number it was typed with when the school does not number formulas;
2. keeps a table *old label -> new label* per kind (the old label is normalised: "表 1" and "表1" are the
   same label, "(1)" and "（1）" are the same formula label);
3. rewrites the caption numbers and the references in the text, footnotes and endnotes in **one scan**: a
   single regular expression finds every candidate and the table is looked up for each match, so a text
   that was just written is never looked at again ("表1" -> "表5-1" is not then taken for table 5).

What is *not* changed, and said so in a warning: a label that two captions share (the references
to it cannot be told apart); a reference that may be a range ("表1-3" is "表1 to 表3" or the new-style
number); a reference that is the result of a Word cross-reference field (updating the field gives the
caption's text again); a caption made by a SEQ / STYLEREF field (Word counts it again on every update).

Nothing is changed in headings, reference entries, code or the address of a hyperlink; abstracts are
not scanned either. The text is edited in place (:func:`docx_text.replace_range`), so bookmarks, comment ranges,
field boundaries and the format of the first run stay.

The same function runs in :mod:`docx_audit` on a fresh copy of the draft, which is how the audit knows what
the text of the output should be.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Optional

from lxml import etree

from paiban_gou.analyze import docx_patterns as pat
from paiban_gou.analyze.docx_reader import W, field_kinds, in_textbox, norm, para_text
from paiban_gou.build.docx_blocks import equation_parts, prepare_equation
from paiban_gou.build.docx_text import _has_content, replace_range, replace_text, segment_text, segments, set_text
from paiban_gou.refs import DASH, REF_RE, mask_placeholders, ref_parts  # noqa: F401  (REF_RE is used by the check)
from paiban_gou.report import BuildWarning

FIGURE, TABLE, FORMULA = "图", "表", "式"
_CAPTION_KIND = {"figure_caption": FIGURE, "table_caption": TABLE}
#: roles whose text is scanned for references
_SCAN_ROLES = ("body", "list_item", "figure_caption", "table_caption", "table", "symbol_table")
_DASH = DASH

#: the number at the start of a caption: "表1 ", "表 2.3", "图A-1"
HEAD_RE = re.compile(rf"(?P<kind>图|表)(?P<gap>[ 　]*)(?P<num>[A-Z]\s?[{_DASH}]\s?\d+|\d+(?:\s?[{_DASH}]\s?\d+)?)(?!\d)(?P<sep>[ 　]*)")
#: "表1和2": a second number without its word; the program does not guess what it belongs to
_TAIL_RE = re.compile(r"[ ]?[、和与及至到～~][ ]?[（(]?\d")

REF_FIELD_MESSAGE = "引用由 Word 交叉引用域生成，更新域后会按原题注编号刷新，请核对"
_KIND_NAME = {FIGURE: "图题", TABLE: "表题", FORMULA: "公式"}


def normalize_label(raw: str) -> str:
    """"表 1" -> "1", "2.3" -> "2-3", "A－1" -> "A-1", "（2-1）" -> "2-1": the part that tells one label from another."""
    text = re.sub(r"[\s　（）()]", "", raw)
    return re.sub(rf"[{re.escape('.－–—')}]", "-", text)


def _label_key(label: str, kind: str) -> str:
    return normalize_label(label[len(kind):] if label.startswith(kind) else label)


@dataclass
class Event:
    kind: str  # 表题 | 图题 | 公式 | 引用
    where: str
    old: str
    new: str
    context: str = ""

    def line(self) -> str:
        return f"[renumber] {self.where}: {self.old} → {self.new}（{self.kind}）" + (f" {self.context}" if self.context else "")


@dataclass
class RenumberReport:
    events: list[Event] = field(default_factory=list)
    warnings: list[BuildWarning] = field(default_factory=list)
    refs_left: int = 0  # references that were found and not changed (shared label, range, cross-reference field)

    def _count(self, kind: str) -> int:
        return sum(1 for e in self.events if e.kind == kind)

    @property
    def tables(self) -> int:
        return self._count("表题")

    @property
    def figures(self) -> int:
        return self._count("图题")

    @property
    def equations(self) -> int:
        return self._count("公式")

    @property
    def refs_changed(self) -> int:
        return self._count("引用")

    def is_empty(self) -> bool:
        return not (self.events or self.warnings or self.refs_left)

    def summary(self) -> str:
        return (f"重新编号：{self.tables} 个表题、{self.figures} 个图题、{self.equations} 个公式；"
                f"改了正文引用 {self.refs_changed} 处，未改 {self.refs_left} 处")

    def lines(self) -> list[str]:
        return [e.line() for e in self.events]


@dataclass
class _Label:
    kind: str
    old: str  # normalised old label
    new: Optional[str]  # the full new label ("表5-1", "（2-1）"); None: the caption is left as it is (SEQ field)
    block: int
    new_key: str = ""


@dataclass
class _Head:
    """The number at the start of a caption paragraph and what it is to become."""
    p: etree._Element
    segment: int
    kind_at: int
    edits: list[tuple[int, int, str]]  # (lo, hi, new text) in the text of the segment
    event: Optional[Event]


def _field_names(p: etree._Element) -> dict[etree._Element, set[str]]:
    """``w:t -> names of the fields whose result holds that text`` ("REF", "HYPERLINK"…).

    The keys are the elements themselves, not ``id()``: lxml frees a proxy nobody refers to and may give its
    address to the next one, so an ``id()`` taken here would not match the proxies found later. A dict key is a
    strong reference, so while the dict lives lxml hands out these same proxies again.
    """
    stack: list[dict] = []
    out: dict[etree._Element, set[str]] = {}
    for node in p.iter():
        if node.tag == W + "fldChar":
            kind = node.get(W + "fldCharType")
            if kind == "begin":
                stack.append({"instr": "", "result": False})
            elif kind == "separate" and stack:
                stack[-1]["result"] = True
            elif kind == "end" and stack:
                stack.pop()
        elif node.tag == W + "instrText" and stack and not stack[-1]["result"]:
            stack[-1]["instr"] += node.text or ""
        elif node.tag == W + "t":
            names = {entry["instr"].split(None, 1)[0].upper() for entry in stack if entry["result"] and entry["instr"].strip()}
            for ancestor in node.iterancestors():
                if ancestor.tag == W + "fldSimple" and ancestor.get(W + "instr", "").strip():
                    names.add(ancestor.get(W + "instr").split(None, 1)[0].upper())
            if names:
                out[node] = names
    return out


def _note_roots(doc):
    """``(part, root, tag)`` of the footnote and endnote parts of the document."""
    from docx.opc.constants import RELATIONSHIP_TYPE as RT

    for rel in doc.part.rels.values():
        if rel.is_external or rel.reltype not in (RT.FOOTNOTES, RT.ENDNOTES):
            continue
        part = rel.target_part
        root = part.element if hasattr(part, "element") else etree.fromstring(part.blob)
        yield part, root, "脚注" if rel.reltype == RT.FOOTNOTES else "尾注"


def _ids(indexes: list[int]) -> str:
    return "第 " + "、".join(str(i) for i in indexes) + " 个块"


class _Renumberer:
    def __init__(self, profile):
        self.profile = profile
        self.report = RenumberReport()
        self.old: dict[str, dict[str, list[_Label]]] = {FIGURE: {}, TABLE: {}, FORMULA: {}}
        self.heads: dict[int, _Head] = {}
        self.dup_refs: dict[tuple[str, str], list[str]] = {}
        self.seen_warnings: set[tuple] = set()

    def warn(self, message: str, where: str = "") -> None:
        self.report.warnings.append(BuildWarning("renumber", message, where))

    def warn_once(self, key: tuple, message: str, where: str) -> None:
        if key not in self.seen_warnings:
            self.seen_warnings.add(key)
            self.warn(message, where)

    # ----- step 1: the new numbers ---------------------------------------------------------------
    def assign(self, units) -> list[tuple[object, list]]:
        """Walk the chapters; returns ``(unit, items)`` of the units that were numbered."""
        chapter = appendices = 0
        scanned = []
        numbering = self.profile.numbering
        counters = {FIGURE: 0, TABLE: 0, FORMULA: 0}
        # a kind whose format has {chapter} starts again in every chapter and appendix, the others count on
        restart = [kind for kind, fmt in ((FIGURE, numbering.figure), (TABLE, numbering.table), (FORMULA, numbering.equation))
                   if numbering.per_chapter(fmt)]
        for unit in units:
            if unit.key == "chapter":
                chapter += 1
                scope: Optional[str] = str(chapter)
            elif unit.key == "appendix":  # the n-th appendix, as the profile numbers it (A or 1), not as the draft did
                appendices += 1
                scope = self.profile.numbering.appendix_scope(appendices)
            else:
                scope = None
            items = [unit.lead, *unit.items]
            scanned.append((unit, items))
            for item in items:
                if item.role == "equation":
                    self.prepare(item)
            if scope is None:
                continue
            counters.update(dict.fromkeys(restart, 0))
            for item in items:
                if item.role in _CAPTION_KIND:
                    kind = _CAPTION_KIND[item.role]
                    counters[kind] += 1
                    self.caption(item, kind, scope, counters[kind])
                elif item.role == "equation" and numbering.equation is not None:
                    found = self.equation_number(item.element)
                    if found is not None:
                        counters[FORMULA] += 1
                        self.equation(item, found, scope, counters[FORMULA])
        return scanned

    def prepare(self, item) -> None:
        """Put a formula paragraph in the shape ``formula tab number`` (see :func:`prepare_equation`), and say what was moved."""
        where = f"第 {item.index} 个块"
        for kind, number, message in prepare_equation(item.element):
            self.warn(message, where)
            if kind == "moved":
                self.report.events.append(Event("公式位置", where, f"编号{number}写在公式里面", "已移到公式外面"))

    def register(self, label: _Label) -> None:
        self.old[label.kind].setdefault(label.old, []).append(label)

    def caption(self, item, kind: str, scope: str, n: int) -> None:
        p = item.element
        where = f"第 {item.index} 个块"
        numbering = self.profile.numbering
        new = (numbering.figure if kind == FIGURE else numbering.table).format(chapter=scope, n=n)
        seq = bool(field_kinds(p) & {"SEQ", "STYLEREF"})
        segs = segments(p)
        if seq:  # the number is a field result: only read it (to know the old label), never write it
            match = HEAD_RE.match(para_text(p).lstrip())
            if match and match.group("kind") == kind:
                self.register(_Label(kind, normalize_label(match.group("num")), None, item.index, ""))
            return
        found = next(((i, segment_text(s)) for i, s in enumerate(segs) if segment_text(s).strip()), None)
        match = HEAD_RE.match(found[1], len(found[1]) - len(found[1].lstrip())) if found else None
        if match is None:
            self.warn(f"题注「{para_text(p).strip()[:20]}」开头没有认出编号，没有改，请手动写成「{new}」", where)
            return
        if match.group("kind") != kind:
            self.warn(f"题注的角色是{'图题' if kind == FIGURE else '表题'}，文字却以「{match.group('kind')}」开头，没有改", where)
            return
        index, text = found
        old_key = normalize_label(match.group("num"))
        label = _Label(kind, old_key, new, item.index, _label_key(new, kind))
        self.register(label)
        separator = numbering.caption_separator
        new_number = new[len(kind):] if new.startswith(kind) else new
        sep = match.group("sep")
        edits = [(match.start("num"), match.end("num"), new_number)]  # only the number: a bookmark around it stays around it
        if match.group("gap"):
            edits.append((match.start("gap"), match.end("gap"), ""))
        if match.end() < len(text):  # the title follows in this text: one separator
            if not sep:
                edits[0] = (edits[0][0], edits[0][1], new_number + separator)
            elif sep != separator:
                edits.append((match.start("sep"), match.end("sep"), separator))
        elif sep == "" and len(segs) > index + 1:
            self.warn_once(("sep", item.index), "编号和题名之间不是空格（制表符或换行），没有改间隔，请手动统一", where)
        if match.group("num") == new_number and len(edits) == 1 and edits[0][2] == new_number:
            edits = []  # already written the way the school wants it
        event = Event(_KIND_NAME[kind], where, match.group("kind") + match.group("num"), new) if edits else None
        self.heads[id(p)] = _Head(p, index, match.start("kind"), edits, event)

    def equation_number(self, element: etree._Element):
        """``(old key, set the number)`` of a formula block, or None when it has no number that can be read."""
        if element.tag == W + "p":
            parts = equation_parts(element)
            if parts is None or not parts.number_runs:
                return None
            match = pat.EQUATION_NUMBER_RE.match(parts.number)
            if not match:
                return None
            return normalize_label(match.group(1)), parts.number, lambda text: self._write_runs(parts.number_runs, text)
        rows = element.findall(W + "tr")
        cells = [c for row in rows for c in row.findall(W + "tc")]
        if len(rows) != 1 or not 2 <= len(cells) <= 3 or len(cells[-1].findall(W + "p")) != 1:
            return None
        p = cells[-1].find(W + "p")
        number = norm(para_text(p))
        match = pat.EQUATION_NUMBER_RE.match(number)
        if not match:
            return None
        return normalize_label(match.group(1)), number, lambda text: replace_text(p, text)

    @staticmethod
    def _write_runs(runs: list[etree._Element], text: str) -> None:
        nodes = [t for r in runs for t in r.iter(W + "t")]
        for k, t in enumerate(nodes):
            set_text(t, text if k == 0 else "")
        for r in runs:
            if r.getparent() is not None and not _has_content(r):
                r.getparent().remove(r)

    def equation(self, item, found, scope: str, n: int) -> None:
        key, shown, write = found
        new = self.profile.numbering.equation.format(chapter=scope, n=n)
        label = _Label(FORMULA, key, new, item.index, _label_key(new, FORMULA))
        self.register(label)
        # a new number, or the same one in other brackets: （2-1） for (2-1). One written with a dot, (2.1), is left as it
        # is: layout_equation warns about it.
        other_brackets = norm(shown) != norm(new) and not re.search(r"\d\s*[.]\s*\d", shown)
        if key != label.new_key or other_brackets:
            write(new)
            self.report.events.append(Event("公式", f"第 {item.index} 个块", shown, new))

    # ----- step 2: the references ----------------------------------------------------------------
    def decide(self, kind: str, raw: str, paren: bool) -> tuple[str, Optional[_Label], str]:
        """``(what to do, the label, the key)``: change | same | keep | dup | ambiguous | none."""
        key = normalize_label(raw)
        table = self.old[kind]
        parts = key.split("-")
        if (not paren and len(parts) == 2 and parts[0].isdigit() and parts[1].isdigit() and parts[0] in table
                and parts[1] in table and int(parts[0]) < int(parts[1])):
            return "ambiguous", None, key
        labels = table.get(key)
        if not labels:
            return "none", None, key
        if len(labels) > 1:
            return "dup", labels[0], key
        label = labels[0]
        if label.new is None:
            return "keep", label, key
        return ("same" if label.new_key == key else "change"), label, key

    def process(self, p: etree._Element, where: str) -> None:
        head = self.heads.get(id(p))
        fields = _field_names(p)
        edits: list[tuple[int, int, int, str]] = []
        events: list[Event] = []
        if head is not None:
            edits += [(head.segment, lo, hi, new) for lo, hi, new in head.edits]
            events += [head.event] if head.event else []
        for si, seg in enumerate(segments(p)):
            text = mask_placeholders(segment_text(seg))  # a "图1占位：…" note is not a reference
            in_field = set().union(*(fields.get(t, set()) for t in seg)) if seg else set()
            for m in REF_RE.finditer(text):
                if head is not None and si == head.segment and m.start() == head.kind_at:
                    continue
                self.candidate(m, text, si, where, in_field, edits, events)
        for si, lo, hi, new in sorted(edits, key=lambda e: (e[0], e[1]), reverse=True):
            replace_range(p, si, lo, hi, new)
        self.report.events.extend(events)

    def candidate(self, m, text: str, si: int, where: str, in_field: set[str], edits: list, events: list) -> None:
        kind, raw, paren = ref_parts(m)
        status, label, key = self.decide(kind, raw, paren)
        shown = m.group(0)
        if status == "ambiguous":
            self.report.refs_left += 1
            self.warn_once(("amb", where, shown),
                           f"「{shown}」可能是新式编号，也可能表示{kind}{key.split('-')[0]}到{kind}{key.split('-')[1]}，没有改，请手动核对", where)
            return
        if status == "none":
            return
        if m.end() < len(text) and _TAIL_RE.match(text[m.end():]):
            self.warn_once(("tail", where, shown), f"「{shown}」后面接着省略了「{kind}」字的编号，程序认不出它指哪一个，请手动核对", where)
        if status == "dup":
            self.report.refs_left += 1
            self.dup_refs.setdefault((kind, key), []).append(where)
            return
        if in_field:
            if status != "same" and ("REF" in in_field or "NOTEREF" in in_field):
                if status == "change":
                    self.report.refs_left += 1
                note = REF_FIELD_MESSAGE + ("；题注是 SEQ 域，题注编号没有改，更新域后 Word 会按 SEQ 重新算编号" if status == "keep" else "")
                self.warn_once(("ref", where, status), note, where)
            return
        if status == "keep":
            return
        if kind == FORMULA:
            lo, new = m.start("egap"), label.new
            new_shown = (m.group("word") or m.group("word2")) + new
        else:
            lo, new = m.start("gap"), label.new[len(kind):]
            new_shown = kind + new
        if text[lo:m.end()] == new:  # already written the way the school wants it
            return
        edits.append((si, lo, m.end(), new))
        a = max(0, m.start() - 10)
        context = f"{text[a:m.start()]}【{shown}】{text[m.end():m.end() + 10]}"
        events.append(Event("引用", where, shown, new_shown, context))

    def finish(self) -> None:
        for kind, table in self.old.items():
            for key, labels in table.items():
                if len(labels) < 2:
                    continue
                refs = self.dup_refs.get((kind, key), [])
                word = {FIGURE: "图", TABLE: "表", FORMULA: "式"}[kind]
                shown = f"{word}{key}" if kind != FORMULA else f"式（{key}）"
                where_refs = f"，正文里对它的引用都没有改（{'、'.join(dict.fromkeys(refs))}）" if refs else "，正文里没有找到对它的引用"
                self.warn(f"「{shown}」被两个以上的{'公式' if kind == FORMULA else '题注'}使用（{_ids([l.block for l in labels])}）"
                          f"{where_refs}，请手动核对每处引用指哪一个", _ids([l.block for l in labels]))


def renumber(doc, units, profile) -> RenumberReport:
    """Number the captions and formulas of ``units`` and follow the references. ``doc`` is changed in place."""
    work = _Renumberer(profile)
    scanned = work.assign(units)
    for _, items in scanned:
        for item in items:
            if item.role not in _SCAN_ROLES:
                continue
            element = item.element
            paragraphs = [element] if element.tag == W + "p" else [p for p in element.iter(W + "p") if not in_textbox(p)]
            for p in paragraphs:
                work.process(p, f"第 {item.index} 个块")
    for part, root, name in _note_roots(doc):
        for p in root.iter(W + "p"):
            note = next((a for a in p.iterancestors() if a.tag in (W + "footnote", W + "endnote")), None)
            work.process(p, f"{name} {note.get(W + 'id')}" if note is not None else name)
        if not hasattr(part, "element"):
            part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    work.finish()
    return work.report
