"""The thesis goes into the file the cover is in.

When the user gives a school's template, or a draft that has its own cover (and declaration), the thesis is built as
always, with a blank page where the cover and the declaration go; then it is moved into the file the cover is in:

* that file stays the base: its ``styles.xml``, ``settings.xml``, theme, font table and the sections of its cover and
  declaration are not touched, so those pages lay out as they do in their own file (a cover's characters per line
  depend on the default font size, the character grid and the compatibility options of the file). Only the
  references to the headers and footers of those sections change: they get an empty header and footer (no header, no
  page number), as the blank pages had. The sample text of the template goes, and so do the template's instructions
  (red text, "（黑体一号加粗居中）"): only for a template, a draft's cover is left as the user wrote it.
* the blocks of the thesis come in with the styles they use. Every style of the thesis is written out in full (the
  thesis's own document defaults and Normal are folded into it, nothing is based on Normal, no indent in characters, the
  properties that decide where a line breaks are written out), so it does not depend on the base file's defaults; and it gets a name of its own (``PG_`` before the id, ``论文·`` before
  the name), so no style of the base file is overwritten or shadowed.
* The names the program depends on keep their built-in names: heading 1-3 (``TOC \\o`` collects the built-in heading
  styles, and WPS's "标题 1" finds them by name) and toc 1-3 (an updated table of contents puts its entries into the
  built-in toc N). The base file's own style of such a name goes out of the way when the cover or the declaration uses it
  (directly, or through ``basedOn`` / ``link``): it is renamed in place to ``TPL_<name>`` / ``模板·<name>``, its
  definition stays as it was (so does every style based on it), the references of the cover and the declaration follow,
  and its outline level is dropped, so the page is not collected into the contents. A style of such a name the cover
  does not use is replaced by ours. The other built-in names (header, footer, footnote text, footnote reference,
  Hyperlink) are not needed to make the thesis work: the thesis refers to its own styles by id, and WPS does not put
  its contents entries into Hyperlink. They are left to the base file, and the thesis's styles of those kinds are named
  like the others.
* the outline level of every style of the base file that the cover or the declaration uses is dropped too (the BIGC
  declaration titles are in a style with outline level 1: they would be listed in the contents).

The rule looks at the base file, not at a school.
"""
from __future__ import annotations

import copy
import json
import re
from dataclasses import asdict, dataclass, field, replace
from pathlib import Path
from typing import Optional

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.section import Section
from lxml import etree

from paiban_gou.analyze.docx_preflight import open_docx
from paiban_gou.analyze.docx_reader import W
from paiban_gou.build import front_matter as fm
from paiban_gou.build.docx_package import drop_unreferenced_relationships
from paiban_gou.layout.fields import tc_field
from paiban_gou.layout.styles import STYLE_IDS
from paiban_gou.layout.xmlutil import el

#: the styles whose built-in names the program depends on (see the module text)
NAMED_STYLES = frozenset({"heading 1", "heading 2", "heading 3", "toc 1", "toc 2", "toc 3"})


#: the paragraph properties that decide where a Chinese line may break (East Asian line-breaking rules, punctuation that hangs
#: past the margin, space between Latin and Chinese text, the right indent with a document grid). Absent they take the values of
#: the application's defaults or of the file's document defaults; the thesis's styles say them (all "on", which is what
#: ECMA-376 says an absent element means, and what the thesis had before it was built on another file).
TYPOGRAPHY = ("kinsoku", "overflowPunct", "autoSpaceDE", "autoSpaceDN", "adjustRightInd", "snapToGrid")


class NotInBase(Exception):
    """The cover and the declaration cannot stay where they are in their file; ``str(exc)`` says why."""


THESIS_BASE_NAME = "论文正文基准"


_STYLE_REFS = ("pStyle", "rStyle", "tblStyle", "basedOn", "next", "link")


_ABS = {"firstLineChars": "firstLine", "hangingChars": "hanging", "leftChars": "left", "rightChars": "right",
        "startChars": "start", "endChars": "end"}


_MERGE_ATTRS = ("spacing", "ind", "rFonts", "lang")  # elements whose attributes combine; the rest replace


_SECT_ORDER = ["footnotePr", "endnotePr", "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType",
               "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid",
               "printerSettings", "sectPrChange"]


def _parts(doc):
    """(part, root) of every XML part of the thesis that holds paragraphs: body, headers, footers, notes, numbering."""
    out = [(doc.part, doc.element)]
    seen = {id(doc.part)}
    for rel in doc.part.rels.values():
        if rel.is_external or rel.reltype not in (RT.HEADER, RT.FOOTER, RT.FOOTNOTES, RT.ENDNOTES, RT.NUMBERING):
            continue
        part = rel.target_part
        if id(part) in seen:
            continue
        seen.add(id(part))
        root = part.element if hasattr(part, "element") else etree.fromstring(part.blob)
        out.append((part, root))
    return out


def _commit(part, root) -> None:
    if not hasattr(part, "element"):
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _style_by_id(styles: etree._Element) -> dict[str, etree._Element]:
    return {s.get(W + "styleId"): s for s in styles.findall(W + "style")}


def _name_of(style: etree._Element) -> str:
    name = style.find(W + "name")
    return name.get(W + "val") if name is not None else ""


def _combine(base: Optional[etree._Element], over: Optional[etree._Element], tag: str) -> etree._Element:
    out = copy.deepcopy(base) if base is not None else el(tag)
    if over is None:
        return out
    for child in over:
        old = out.find(child.tag)
        if old is not None and etree.QName(child).localname in _MERGE_ATTRS:
            for key, value in child.attrib.items():
                old.set(key, value)
            continue
        if old is not None:
            out.remove(old)
        out.append(copy.deepcopy(child))
    return out


def _remap_ids(doc, mapping: dict[str, str]) -> None:
    """Style ids renamed in the thesis: every reference follows."""
    if not mapping:
        return
    for part, root in _parts(doc) + [(None, doc.styles.element)]:
        for tag in _STYLE_REFS:
            for ref in root.iter(W + tag):
                if ref.get(W + "val") in mapping:
                    ref.set(W + "val", mapping[ref.get(W + "val")])
        if part is not None:
            _commit(part, root)
    for style in doc.styles.element.findall(W + "style"):
        if style.get(W + "styleId") in mapping:
            style.set(W + "styleId", mapping[style.get(W + "styleId")])


def _absolutize(root: etree._Element, size_pt: Optional[float] = None) -> int:
    """Indents in characters and spacings in lines go to their absolute value: drop the *Chars / *Lines attribute where
    the twips one is beside it; a *Chars alone is converted with ``size_pt`` (the size of the style), when given."""
    n = 0
    for ind in root.iter(W + "ind"):
        for chars, absolute in _ABS.items():
            value = ind.get(W + chars)
            if value is None:
                continue
            if ind.get(W + absolute) is None and size_pt:
                ind.set(W + absolute, str(int(round(int(value) / 100 * size_pt * 20))))
            if ind.get(W + absolute) is not None:
                del ind.attrib[W + chars]
                n += 1
    for spacing in root.iter(W + "spacing"):
        for lines, absolute in (("beforeLines", "before"), ("afterLines", "after")):
            if spacing.get(W + lines) is not None and spacing.get(W + absolute) is not None:
                del spacing.attrib[W + lines]
                n += 1
    return n


def _name_paragraphs(root: etree._Element, base_id: str) -> None:
    for p in root.iter(W + "p"):
        ppr = p.find(W + "pPr")
        if ppr is None:
            ppr = el("pPr")
            p.insert(0, ppr)
        if ppr.find(W + "pStyle") is None:
            ppr.insert(0, el("pStyle", val=base_id))


def _freeze_thesis(doc) -> str:
    """Fold docDefaults and Normal into every paragraph style; Normal stays under its id, but is no longer the
    default style. Returns the id of the base style (the thesis's Normal)."""
    styles = doc.styles.element
    by_id = _style_by_id(styles)
    defaults = styles.find(W + "docDefaults")
    d_rpr = defaults.find(f"{W}rPrDefault/{W}rPr") if defaults is not None else None
    d_ppr = defaults.find(f"{W}pPrDefault/{W}pPr") if defaults is not None else None
    default_id = next((sid for sid, s in by_id.items()
                       if s.get(W + "type") == "paragraph" and s.get(W + "default") in ("1", "true", "on")), None)

    def chain(style) -> list[etree._Element]:
        out, seen = [], set()
        while style is not None and style.get(W + "styleId") not in seen:
            seen.add(style.get(W + "styleId"))
            out.append(style)
            based = style.find(W + "basedOn")
            style = by_id.get(based.get(W + "val")) if based is not None else None
        return out[::-1]

    frozen: dict[str, tuple[etree._Element, etree._Element]] = {}
    for sid, style in by_id.items():
        if style.get(W + "type") != "paragraph":
            continue
        ppr, rpr = d_ppr, d_rpr
        steps = chain(style)
        # a style that does not reach the default style through basedOn still gets it underneath
        if default_id and steps and steps[0].get(W + "styleId") != default_id and default_id in by_id:
            steps = [by_id[default_id]] + steps
        for step in steps:
            ppr = _combine(ppr, step.find(W + "pPr"), "pPr")
            rpr = _combine(rpr, step.find(W + "rPr"), "rPr")
        frozen[sid] = (ppr, rpr)
    for sid, (ppr, rpr) in frozen.items():
        style = by_id[sid]
        for tag in ("basedOn", "pPr", "rPr"):
            for old in style.findall(W + tag):
                style.remove(old)
        size = rpr.find(W + "sz")
        size_pt = int(size.get(W + "val")) / 2 if size is not None else None
        if rpr.find(W + "sz") is None:
            rpr.append(el("sz", val=20))
            rpr.append(el("szCs", val=20))
            size_pt = 10.0
        _absolutize(ppr, size_pt)
        for tag in TYPOGRAPHY:  # what decides where a line breaks is written out, not left to the defaults of the file
            if ppr.find(W + tag) is None:
                ppr.append(el(tag))
        fm._sort(ppr, fm._PPR_ORDER)
        fm._sort(rpr, fm._RPR_ORDER)
        style.append(ppr)
        style.append(rpr)
        fm._sort(style, fm._STYLE_ORDER)
    base_id = default_id or "Normal"
    base = by_id.get(base_id)
    if base is not None:
        base.attrib.pop(W + "default", None)
        name = base.find(W + "name")
        if name is not None:
            taken = {_name_of(x).lower() for x in by_id.values() if x is not base}
            title = THESIS_BASE_NAME
            while title.lower() in taken:
                title += "'"
            name.set(W + "val", title)
    # every paragraph names its style; indents and spacings are absolute everywhere in the thesis
    for part, root in _parts(doc):
        _name_paragraphs(root, base_id)
        _absolutize(root)
        _commit(part, root)
    return base_id


def _sections(doc) -> list[tuple[list[etree._Element], etree._Element]]:
    out, cur = [], []
    for child in doc.element.body:
        if child.tag == W + "sectPr":
            out.append((cur, child))
            cur = []
            continue
        cur.append(child)
        sect = child.find(f"{W}pPr/{W}sectPr") if child.tag == W + "p" else None
        if sect is not None:
            out.append((cur, sect))
            cur = []
    return out


PREFIX_ID = "PG_"


PREFIX_NAME = "论文·"


_BLOCKS = (W + "p", W + "tbl", W + "sdt")


def _rename_in_fields(T, mapping_names: dict[str, str]) -> None:
    """``TOC \\t "图题,1"``: the style name in the instruction is the renamed one."""
    for part, root in _parts(T):
        for node in root.iter(W + "instrText"):
            if node.text and "\\t" in node.text:
                node.text = re.sub(r'\\t "([^",;]+)([,;])', lambda m: f'\\t "{mapping_names.get(m.group(1), m.group(1))}{m.group(2)}', node.text)
        _commit(part, root)


def _empty_header_footer(S, sect: etree._Element) -> None:
    for tag in ("headerReference", "footerReference", "titlePg"):
        for old in sect.findall(W + tag):
            sect.remove(old)
    section = Section(sect, S.part)
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    for part in (section.header, section.footer):  # the new part names a style the base file does not have
        for ref in part._element.iter(W + "pStyle"):
            ref.set(W + "val", PREFIX_ID + "Normal")
    for ref in [c for c in sect if etree.QName(c).localname in ("headerReference", "footerReference")]:
        sect.remove(ref)
        sect.insert(0, ref)


def _stash_refs(node: etree._Element) -> dict[int, list[tuple[str, str, str]]]:
    out = {}
    for sect in node.iter(W + "sectPr"):
        refs = []
        for ref in list(sect):
            if etree.QName(ref).localname in ("headerReference", "footerReference"):
                refs.append((etree.QName(ref).localname, ref.get(W + "type"), ref.get(fm.R_NS and "{%s}id" % fm.R_NS)))
                sect.remove(ref)
        out[id(sect)] = (sect, refs)
    return out


def _restore_refs(S, T, stash, cache: dict[str, str]) -> None:
    copier_parts = cache
    for sect, refs in stash.values():
        new = []
        for tag, kind, rid in refs:
            if rid is None:
                continue
            key = rid
            if key not in cache:
                part = T.part.rels[rid].target_part
                reltype = T.part.rels[rid].reltype
                copy_ = fm.Part(S.part.package.next_partname("/word/pg%d.xml"), part.content_type, part.blob, S.part.package)
                for r2, rel in part.rels.items():  # a header with a picture
                    if rel.is_external:
                        copy_.rels.add_relationship(rel.reltype, rel.target_ref, r2, is_external=True)
                cache[key] = S.part.relate_to(copy_, reltype)
            node = el(tag, type=kind)
            node.set("{%s}id" % fm.R_NS, cache[key])
            new.append(node)
        for node in reversed(new):
            sect.insert(0, node)


def drop_unused_header_footer(S) -> int:
    """The base file's own header and footer parts that no section refers to any more (the sections of its sample text
    are gone, the cover's sections got empty ones) leave the package."""
    used = {v for e in S.element.iter() for a, v in e.attrib.items() if a == "{%s}id" % fm.R_NS}
    doomed = [rid for rid, rel in S.part.rels.items() if rel.reltype in (RT.HEADER, RT.FOOTER) and rid not in used]
    for rid in doomed:
        S.part.rels.pop(rid)
    return len(doomed)


TPL_ID = "TPL_"


TPL_NAME = "模板·"


def _name(style: etree._Element) -> str:
    n = style.find(W + "name")
    return n.get(W + "val") if n is not None else ""


def _used_ids(S, blocks) -> dict[str, set[str]]:
    """Styles the blocks use: id -> how ("直接", "经 <样式> 的 basedOn/link", "默认样式"). The default styles count: every
    paragraph, run and table without a style uses them."""
    st = {s.get(W + "styleId"): s for s in S.styles.element.findall(W + "style")}
    out: dict[str, set[str]] = {}

    def walk(start: str, label_of) -> None:
        seen: set[str] = set()
        stack = [start]
        while stack:
            cur = stack.pop()
            if cur in seen or cur not in st:
                continue
            seen.add(cur)
            out.setdefault(cur, set()).add(label_of(cur))
            for tag in ("basedOn", "link"):
                e = st[cur].find(W + tag)
                if e is not None:
                    stack.append(e.get(W + "val"))

    direct = {e.get(W + "val") for b in blocks for tag in ("pStyle", "rStyle", "tblStyle") for e in b.iter(W + tag)}
    for sid in sorted(direct):
        walk(sid, lambda cur, sid=sid: "直接" if cur == sid else f"经 {_name(st[sid])} 的 basedOn/link")
    for sid in (i for i, x in st.items() if x.get(W + "default") in ("1", "true", "on")):
        walk(sid, lambda cur, sid=sid: "默认样式" if cur == sid else f"经默认样式 {_name(st[sid])} 的 basedOn/link")
    return out


def _unique(base: str, taken: set[str]) -> str:
    new = base
    while new in taken:
        new += "_"
    taken.add(new)
    return new


def _tpl_id(style: etree._Element, sid: str, taken: set[str]) -> str:
    name = _name(style)
    slug = re.sub(r"[^A-Za-z0-9]", "", name) if name.isascii() else ""
    return _unique(TPL_ID + (slug or sid), taken)


def move_template_styles(S, blocks, keep_names: set[str]) -> dict:
    """The base file's styles with the names we need: used by ``blocks`` -> renamed in place (``TPL_``), their references
    in ``blocks`` repointed; not used -> removed (ours take the name). Returns a log."""
    root = S.styles.element
    st = {s.get(W + "styleId"): s for s in root.findall(W + "style")}
    taken = set(st)
    used = _used_ids(S, blocks)
    outline_before = {sid: st[sid].find(f"{W}pPr/{W}outlineLvl") is not None for sid in st}
    log: dict = {"moved": [], "replaced": [], "outline_removed": [], "refs": []}
    collide = [sid for sid, s in st.items() if _name(s).lower() in keep_names and s.get(W + "default") not in ("1", "true", "on")]
    # a style of such a name that other template styles are based on is moved too, not replaced: they keep their format
    replaced_set = {sid for sid in collide if sid not in used}
    changed = True
    while changed:
        changed = False
        for sid, style in st.items():
            if sid in replaced_set:
                continue
            base = style.find(W + "basedOn")
            if base is not None and base.get(W + "val") in replaced_set:
                replaced_set.discard(base.get(W + "val"))
                changed = True
    ren: dict[str, str] = {}
    for sid in collide:
        if sid in replaced_set:
            continue
        style = st[sid]
        new = _tpl_id(style, sid, taken)
        ren[sid] = new
        style.set(W + "styleId", new)
        style.find(W + "name").set(W + "val", TPL_NAME + _name(style))
        for tag in ("autoRedefine", "locked"):
            for node in style.findall(W + tag):
                style.remove(node)
        log["moved"].append({"id": sid, "name": _name(style)[len(TPL_NAME):], "new_id": new,
                             "how": sorted(used[sid]) if sid in used else ["封面没有用到，但别的模板样式 basedOn 它，所以也挪开，免得那些样式的格式变"]})
    gone: dict[str, str] = {}
    for sid in collide:
        if sid not in replaced_set:
            continue
        gone[sid] = _name(st[sid])
        root.remove(st[sid])
        log["replaced"].append({"id": sid, "name": gone[sid]})
    # every reference to the moved / replaced ids: styles (basedOn, next, link), numbering, the blocks
    for style in root.findall(W + "style"):
        for tag in ("basedOn", "next", "link"):
            e = style.find(W + tag)
            if e is None:
                continue
            old = e.get(W + "val")
            if old in ren:
                e.set(W + "val", ren[old])
            elif old in gone:
                style.remove(e)
    try:
        numbering = S.part.numbering_part.element
    except Exception:
        numbering = None
    if numbering is not None:
        for ref in list(numbering.iter(W + "pStyle")):
            old = ref.get(W + "val")
            if old in ren:
                ref.set(W + "val", ren[old])
            elif old in gone:
                ref.getparent().remove(ref)
    for i, b in enumerate(blocks, 1):
        for tag in ("pStyle", "rStyle", "tblStyle"):
            for e in b.iter(W + tag):
                old = e.get(W + "val")
                if old in ren:
                    e.set(W + "val", ren[old])
                    holder = e.getparent().getparent()
                    log["refs"].append({"block": i, "element": tag, "old": old, "new": ren[old],
                                        "text": "".join(t.text or "" for t in b.iter(W + "t"))[:20]})
    # outline levels of the styles the pages use (a moved style and the template's own title styles): the pages must
    # not be collected into the table of contents
    final_used = _used_ids(S, blocks)
    for sid in final_used:
        style = next((s for s in root.findall(W + "style") if s.get(W + "styleId") == sid), None)
        if style is None:
            continue
        level = style.find(f"{W}pPr/{W}outlineLvl")
        if level is not None and int(level.get(W + "val")) < 9:
            level.getparent().remove(level)
            log["outline_removed"].append({"id": sid, "name": _name(style)})
    return log


def keep_ids(T) -> dict[str, str]:
    """The styles of the thesis that keep their built-in names (NAMED_STYLES): style id -> name."""
    profile_ids = set(STYLE_IDS.values())
    return {s.get(W + "styleId"): _name(s) for s in T.styles.element.findall(W + "style")
            if s.get(W + "styleId") in profile_ids and _name(s).lower() in NAMED_STYLES}


def rename_thesis_styles(T, S, keep: dict[str, str]) -> tuple[dict[str, str], dict[str, str]]:
    t_root, s_root = T.styles.element, S.styles.element
    s_default = {s.get(W + "type"): s.get(W + "styleId") for s in s_root.findall(W + "style")
                 if s.get(W + "default") in ("1", "true", "on")}
    taken = {s.get(W + "styleId") for s in s_root.findall(W + "style")}
    mapping: dict[str, str] = {}
    for style in list(t_root.findall(W + "style")):
        sid, kind = style.get(W + "styleId"), style.get(W + "type")
        if style.get(W + "default") in ("1", "true", "on") and kind != "paragraph" and kind in s_default:
            mapping[sid] = s_default[kind]
            t_root.remove(style)
        elif sid in keep:
            mapping[sid] = _unique(sid, taken) if sid in taken else (taken.add(sid) or sid)
        else:
            mapping[sid] = _unique(PREFIX_ID + sid, taken)
    _remap_ids(T, {k: v for k, v in mapping.items() if k != v})
    renamed: dict[str, str] = {}
    inverse = {v: k for k, v in mapping.items()}
    for style in t_root.findall(W + "style"):
        name = style.find(W + "name")
        old_id = inverse.get(style.get(W + "styleId"))
        if name is not None and old_id not in keep:
            renamed[name.get(W + "val")] = PREFIX_NAME + name.get(W + "val")
            name.set(W + "val", PREFIX_NAME + name.get(W + "val"))
        style.attrib.pop(W + "default", None)
    return mapping, renamed


def _needed(T, keep_new_ids: set[str], blocks, parts) -> set[str]:
    """The styles of the thesis that go into the base file: the profile's keep-name styles (Word needs them even where
    the thesis does not use them yet: a table of contents has not been made), and every style the copied content uses."""
    t_by = {s.get(W + "styleId"): s for s in T.styles.element.findall(W + "style")}
    need = set(keep_new_ids)
    for root in list(blocks) + [p for p in parts]:
        for tag in ("pStyle", "rStyle", "tblStyle"):
            need |= {e.get(W + "val") for e in root.iter(W + tag)}
    more = True
    while more:
        more = False
        for sid in list(need):
            style = t_by.get(sid)
            if style is None:
                continue
            for tag in ("next", "link", "basedOn"):
                e = style.find(W + tag)
                if e is not None and e.get(W + "val") not in need:
                    need.add(e.get(W + "val"))
                    more = True
    return {n for n in need if n in t_by}


# -- the job ----------------------------------------------------------------------------------------------------------

@dataclass
class BaseJob:
    """What goes where: ``source`` is the file the cover is in; ``found`` its cover and declaration (fm.locate);
    ``fill_declaration``: the declaration is in the same file and goes into the thesis as well."""
    source: Path
    label: str  # 初稿 or 模板
    found: "fm.FrontMatter"
    fill_declaration: bool
    toc_entry: Optional[str] = None  # the school's contents has a line for the declaration page: a TC field gives it


@dataclass
class BaseResult:
    removed: list[str] = field(default_factory=list)  # template instructions taken out
    moved: list[dict] = field(default_factory=list)
    replaced: list[dict] = field(default_factory=list)
    outline_removed: list[dict] = field(default_factory=list)
    refs: list[dict] = field(default_factory=list)
    sections: list[int] = field(default_factory=list)  # 1-based sections that hold the school's pages
    declaration_filled: bool = False
    cover_blocks: int = 0
    declaration_blocks: int = 0
    info: Optional["fm.BlankPages"] = None  # what went into the file's settings for check


_NOTE_PARTS = ((RT.FOOTNOTES, "脚注"), (RT.ENDNOTES, "尾注"), (RT.NUMBERING, "自动编号"))


_NOTE_MARKS = {RT.FOOTNOTES: "footnoteReference", RT.ENDNOTES: "endnoteReference", RT.NUMBERING: "numPr"}


def _used_part(thesis, reltype):
    """The thesis's footnotes, endnotes or numbering part, when the thesis uses it (a draft keeps its numbering part
    whether or not a list is left in it)."""
    part = _part_of(thesis, reltype)
    if part is None:
        return None
    tag = W + _NOTE_MARKS[reltype]
    roots = [thesis.element] + ([thesis.styles.element] if reltype == RT.NUMBERING else [])
    return part if any(next(root.iter(tag), None) is not None for root in roots) else None


def _part_of(doc, reltype):
    rel = next((r for r in doc.part.rels.values() if not r.is_external and r.reltype == reltype), None)
    return rel.target_part if rel is not None else None


def _front_blocks(found: "fm.FrontMatter", fill_declaration: bool):
    """The blocks of the source file that stay: ``(front, back)``; NotInBase when a page is cut inside a block."""
    body = found.doc.element.body
    blocks = [c for c in body if c.tag in _BLOCKS]
    follows = fill_declaration and found.declaration_follows_cover and found.declaration_range is not None
    end = found.declaration_range[1] if follows else found.cover_end
    if end is None or end.inside:
        raise NotInBase("封面（或声明页）在一个块的中间结束，不能原样留在文件里")
    front = blocks[:end.index]
    back: list[etree._Element] = []
    if fill_declaration and not follows:
        start, stop = found.declaration_range
        if start.inside or stop.index != len(blocks):
            raise NotInBase("声明页不在文件的最后，也不紧跟封面，不能原样留在文件里")
        back = blocks[start.index:stop.index]
    return front, back


def plan_base(pages: "fm.Pages", thesis, toc_entry: Optional[str] = None) -> tuple[Optional[BaseJob], Optional[str]]:
    """Can the cover (and the declaration) stay in their file? ``thesis`` is the thesis document (python-docx) as built, with
    blank pages; ``toc_entry``: the profile's line of the contents for the declaration page (None: the school has none).
    Returns ``(job, None)`` or ``(None, reason)``; ``(None, None)`` when there is no cover."""
    if pages.cover is None:
        return None, None
    label, found = pages.cover
    fill = pages.declaration is not None and pages.declaration[1] is found
    job = BaseJob(found.source, label, found, fill, toc_entry if fill else None)
    try:
        front, back = _front_blocks(found, fill)
        if job.toc_entry:
            _declaration_paragraph(found)  # NotInBase when there is no paragraph to put the field into
        settings = found.doc.settings.element
        if settings.find(W + "evenAndOddHeaders") is not None:
            raise NotInBase("文件设了奇偶页不同的页眉页脚，论文的页眉页脚只有一种")
        kept = front + back
        for reltype, name in _NOTE_PARTS:
            theirs, ours = _part_of(found.doc, reltype), _used_part(thesis, reltype)
            if ours is None or theirs is None:
                continue
            # the file has a part of its own, and so has the thesis: the thesis's replaces it, which is all right when the
            # pages that stay do not refer to the file's (the sample text that used it goes)
            if any(next(b.iter(W + _NOTE_MARKS[reltype]), None) is not None for b in kept):
                raise NotInBase(f"封面或声明页里用了{name}，没法和论文里的{name}合在一起")
            if reltype == RT.NUMBERING:
                styles = {s.get(W + "styleId"): s for s in found.doc.styles.element.findall(W + "style")}
                if any(styles[sid].find(f"{W}pPr/{W}numPr") is not None for sid in _used_ids(found.doc, kept) if sid in styles):
                    raise NotInBase("封面或声明页用的样式带自动编号，没法和论文里的自动编号合在一起")
    except NotInBase as exc:
        return None, str(exc)
    return job, None


def _declaration_paragraph(found: "fm.FrontMatter") -> etree._Element:
    """The first paragraph of the declaration in the base file (the one a TC field goes into)."""
    start = found.declaration_range[0]
    blocks = [c for c in found.doc.element.body if c.tag in _BLOCKS]
    if start.inside or start.index >= len(blocks):
        raise NotInBase("声明页从一个块的中间开始，目录项域没处放")
    first = blocks[start.index]
    paragraph = first if first.tag == W + "p" else next(first.iter(W + "p"), None)
    if paragraph is None:
        raise NotInBase("声明页的第一块里没有段落，目录项域没处放")
    return paragraph


def _put_toc_entry(paragraph: etree._Element, entry: str) -> None:
    """A TC field (``TC "<entry>" \\l 1``, hidden, no result) at the start of ``paragraph``: the contents field (``TOC … \\f``)
    collects it into a line of the contents. Nothing else of the paragraph changes: its properties, its text, its runs."""
    ppr = paragraph.find(W + "pPr")
    at = list(paragraph).index(ppr) + 1 if ppr is not None else 0
    for run in reversed(tc_field(entry, 1)):
        paragraph.insert(at, run)


def _bring_parts(S, T, job: BaseJob) -> None:
    """Footnotes, endnotes and list numbering of the thesis go into the base file: a part it does not have is added; its
    own (the draft the thesis was made from) is replaced by the thesis's."""
    package = S.part.package
    for reltype, _ in _NOTE_PARTS:
        mine = _used_part(T, reltype)
        if mine is None:
            continue
        theirs = _part_of(S, reltype)
        blob = mine.blob
        if theirs is None:
            stem = reltype.rsplit("/", 1)[1]
            taken = {str(part.partname) for part in package.iter_parts()}
            name = f"/word/{stem}.xml" if f"/word/{stem}.xml" not in taken else package.next_partname(f"/word/{stem}%d.xml")
            new = fm.Part(PackURI(str(name)), mine.content_type, blob, package)
            for rid, rel in mine.rels.items():
                if rel.is_external:
                    new.rels.add_relationship(rel.reltype, rel.target_ref, rid, is_external=True)
            S.part.relate_to(new, reltype)
        elif hasattr(theirs, "_blob"):
            theirs._blob = blob
        else:  # a part python-docx reads as XML
            theirs._element = etree.fromstring(blob)
    # footnotes need the separators declared in settings.xml
    settings, mine = S.settings.element, T.settings.element
    for tag in ("footnotePr", "endnotePr"):
        wanted = mine.find(W + tag)
        if wanted is not None and settings.find(W + tag) is None:
            anchor = settings.find(W + "compat")
            if anchor is not None:
                anchor.addprevious(copy.deepcopy(wanted))
            else:
                settings.append(copy.deepcopy(wanted))


def _drop_unpaired_bookmarks(body: etree._Element) -> None:
    """A bookmark whose start or whose end is not in the body any more (the other half was in the sample text that went)."""
    starts = {b.get(W + "id"): b for b in body.iter(W + "bookmarkStart")}
    ends = {b.get(W + "id"): b for b in body.iter(W + "bookmarkEnd")}
    for key in starts.keys() ^ ends.keys():
        for mark in (starts.get(key), ends.get(key)):
            if mark is not None:
                mark.getparent().remove(mark)


def put_thesis_into_base(thesis: Path, job: BaseJob, out: Path) -> BaseResult:
    """Write ``out``: the file the cover is in, with the thesis (``thesis``, a build with blank pages) in it."""
    T = open_docx(thesis)
    found = job.found
    S = found.doc
    blank = fm.blank_pages_of(T) or fm.BlankPages()
    front, back = _front_blocks(found, job.fill_declaration)
    toc_paragraph = _declaration_paragraph(found) if job.toc_entry else None  # before the sample text goes: it is found by position
    kept = set(map(id, front + back))
    result = BaseResult(declaration_filled=job.fill_declaration)
    if job.label == "模板":
        for block in front + back:
            result.removed += fm.strip_instructions(block)
    # -- the thesis: styles written out in full; the names we need are the built-in ones; the others are ours
    _freeze_thesis(T)
    keep = keep_ids(T)
    log = move_template_styles(S, front + back, {n.lower() for n in keep.values()})
    result.moved, result.replaced, result.outline_removed, result.refs = log["moved"], log["replaced"], log["outline_removed"], log["refs"]
    mapping, renamed = rename_thesis_styles(T, S, keep)
    _rename_in_fields(T, renamed)
    t_sections = _sections(T)
    skip = {0}  # the blank cover page
    if job.fill_declaration and blank.declaration:
        skip.add(1 if blank.at == "front" else len(t_sections) - 1)
    middle: list[etree._Element] = []
    final_t: Optional[etree._Element] = None
    for i, (elems, sect) in enumerate(t_sections):
        if i in skip:
            continue
        middle += elems
        if sect.getparent() is not None and sect.getparent().tag == W + "body":
            final_t = sect
    other_roots = [root for part, root in _parts(T) if part is not T.part]  # headers, footers, notes
    need = _needed(T, {mapping[k] for k in keep}, middle, other_roots)
    s_styles = S.styles.element
    for style in T.styles.element.findall(W + "style"):
        if style.get(W + "styleId") in need:
            s_styles.append(copy.deepcopy(style))
    # -- the body of the base file: front, thesis, back
    body = S.element.body
    final_s = body.find(W + "sectPr")
    for child in list(body):
        if child.tag in _BLOCKS and id(child) not in kept:
            body.remove(child)
    bookmark_offset = 1 + max([int(b.get(W + "id")) for b in body.iter(W + "bookmarkStart") if (b.get(W + "id") or "").isdigit()] + [0])
    copier = fm.Copier(S, T, "论文")
    cache: dict[str, str] = {}
    anchor = back[0] if back else final_s
    for block in middle:
        node = copy.deepcopy(block)
        for tag in ("bookmarkStart", "bookmarkEnd"):
            for b in node.iter(W + tag):
                if (b.get(W + "id") or "").isdigit():
                    b.set(W + "id", str(int(b.get(W + "id")) + bookmark_offset))
        for element in node.iter():
            for attr in (fm.W14 + "paraId", fm.W14 + "textId"):
                element.attrib.pop(attr, None)
        stash = _stash_refs(node)
        copier._relink(node)
        copier._unique_ids(node)
        _restore_refs(S, T, stash, cache)
        anchor.addprevious(node)
    for block in front:
        for sect in block.iter(W + "sectPr"):
            _empty_header_footer(S, sect)
    if back:  # the declaration is the last section: it has the thesis's header and page number, as the blank page had
        t_last = t_sections[-1][1]
        _stash_refs(final_s)
        refs_t = [(etree.QName(r).localname, r.get(W + "type"), r.get("{%s}id" % fm.R_NS)) for r in t_last
                  if etree.QName(r).localname in ("headerReference", "footerReference")]
        _restore_refs(S, T, {id(final_s): (final_s, refs_t)}, cache)
        pg = t_last.find(W + "pgNumType")
        for old in final_s.findall(W + "pgNumType"):
            final_s.remove(old)
        if pg is not None:
            final_s.append(copy.deepcopy(pg))
        for old in final_s.findall(W + "titlePg"):
            final_s.remove(old)
    else:
        body.remove(final_s)
        new = copy.deepcopy(final_t)
        stash = _stash_refs(new)
        copier._relink(new)
        _restore_refs(S, T, stash, cache)
        body.append(new)
    for sect in body.iter(W + "sectPr"):  # the sections of the thesis have no docGrid, as they had before: not even a line pitch
        fm._sort(sect, _SECT_ORDER)
    if job.toc_entry:
        _put_toc_entry(toc_paragraph, job.toc_entry)
    _drop_unpaired_bookmarks(body)  # the template's sample text is gone: the bookmarks of its headings lost their other end
    _bring_parts(S, T, job)
    # -- what check reads
    secs = _sections(S)
    n_front = max(sum(1 for _, s in secs if any(s is x for b in front for x in b.iter(W + "sectPr"))), 1)
    merged = list(range(1, n_front + 1)) + ([len(secs)] if back else [])
    info = replace(blank, cover=False, merged=merged, merged_back=len(secs) if back else 0, source=job.label,
                   source_name=Path(job.source).name)
    if job.toc_entry:
        info.toc_entry = job.toc_entry
    if job.fill_declaration:
        info.declaration = max(fm.page_count(found.declaration), 1)
        info.counted = True
        info.at = "back" if back else "front"
    result.sections = merged
    result.info = info
    result.cover_blocks, result.declaration_blocks = len(found.cover), len(found.declaration) if job.fill_declaration else 0
    settings = S.settings.element
    vars_ = settings.find(W + "docVars")
    if vars_ is None:
        vars_ = el("docVars")
        anchor_ = settings.find(W + "compat")
        if anchor_ is not None:
            anchor_.addnext(vars_)
        else:
            settings.append(vars_)
    for old in [v for v in vars_ if v.get(W + "name") in (fm.BLANK_VAR, fm.FRONT_FILE_VAR)]:
        vars_.remove(old)
    if info.file:
        vars_.append(el("docVar", name=fm.FRONT_FILE_VAR, val=info.file))
    vars_.append(el("docVar", name=fm.BLANK_VAR, val=json.dumps(asdict(info), ensure_ascii=False)))
    drop_unused_header_footer(S)
    drop_unreferenced_relationships(S.part, S.element)
    out.parent.mkdir(parents=True, exist_ok=True)
    S.save(str(out))
    return result


def check_result(path: Path, toc_entry: Optional[str] = None) -> list[str]:
    """What can go wrong in a file put together from two (the base file keeps its own parts): styles that are named twice
    or not at all, a section that refers to a header or footer that is not there, a thesis without its contents."""
    import zipfile

    problems: list[str] = []
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        styles = etree.fromstring(z.read("word/styles.xml"))
        rels = {r.get("Id") for r in etree.fromstring(z.read("word/_rels/document.xml.rels"))}
        ids: dict[str, int] = {}
        titles: dict[str, int] = {}
        for style in styles.findall(W + "style"):
            ids[style.get(W + "styleId")] = ids.get(style.get(W + "styleId"), 0) + 1
            title = _name(style).lower()
            titles[title] = titles.get(title, 0) + 1
        problems += [f"样式 id {k} 出现了 {v} 次" for k, v in ids.items() if v > 1]
        problems += [f"样式名「{k}」出现了 {v} 次" for k, v in titles.items() if v > 1 and k]
        for style in styles.findall(W + "style"):
            for tag in ("basedOn", "next", "link"):
                ref = style.find(W + tag)
                if ref is not None and ref.get(W + "val") not in ids:
                    problems.append(f"样式 {style.get(W + 'styleId')} 的 {tag} 指向不存在的样式 {ref.get(W + 'val')}")
        for part in sorted(n for n in names if re.fullmatch(r"word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml", n)):
            root = etree.fromstring(z.read(part))
            for tag in ("pStyle", "rStyle", "tblStyle"):
                for ref in root.iter(W + tag):
                    if ref.get(W + "val") not in ids:
                        problems.append(f"{part} 用了不存在的样式 {ref.get(W + 'val')}")
                        break
        document = etree.fromstring(z.read("word/document.xml"))
        for sect in document.iter(W + "sectPr"):
            for ref in sect:
                if etree.QName(ref).localname in ("headerReference", "footerReference") and ref.get("{%s}id" % fm.R_NS) not in rels:
                    problems.append("有一节引用了不存在的页眉或页脚")
        instructions = [(t.text or "").strip() for t in document.iter(W + "instrText")]
        if not any(i.startswith("TOC \\o") for i in instructions):
            problems.append("文档里没有目录域")
        if toc_entry:  # the declaration is in the thesis: its line of the contents is a TC field, collected by TOC \\f
            found = [i for i in instructions if i.startswith(f'TC "{toc_entry}"') and "\\l 1" in i]
            if len(found) != 1:
                problems.append(f"声明页应该有一个目录项域「{toc_entry}」，实际有 {len(found)} 个")
            if not any(i.startswith("TOC \\o") and "\\f" in i.split() for i in instructions):
                problems.append("目录域没有 \\f 开关，收不到声明页的目录项域")
    return problems
