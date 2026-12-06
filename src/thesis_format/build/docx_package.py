"""Package-level work on a Word draft copy: drop the old header/footer parts, drop unused relationships,
and check that every relationship id still resolves."""
from __future__ import annotations

import posixpath
import zipfile
from pathlib import Path

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.part import Part
from lxml import etree

STYLES_WITH_EFFECTS = "http://schemas.microsoft.com/office/2007/relationships/stylesWithEffects"
ATTACHED_TEMPLATE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate"
#: relationship types that are dropped when nothing in the part refers to them any more
_DROPPABLE = {RT.IMAGE, RT.HYPERLINK, RT.OLE_OBJECT, RT.PACKAGE, RT.CHART, ATTACHED_TEMPLATE}
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
O_NS = "urn:schemas-microsoft-com:office:office"
_PKG = "{http://schemas.openxmlformats.org/package/2006/relationships}"
_CT = "{http://schemas.openxmlformats.org/package/2006/content-types}"


def drop_relationships(part: Part, reltypes: set[str]) -> int:
    """Remove the relationships of the given types; the target parts then fall out of the saved package."""
    doomed = [rid for rid, rel in part.rels.items() if rel.reltype in reltypes]
    for rid in doomed:
        part.rels.pop(rid)
    return len(doomed)


def referenced_ids(root: etree._Element) -> set[str]:
    return {value for node in root.iter() for value in node.attrib.values()}


def drop_unreferenced_relationships(part: Part, root: etree._Element) -> int:
    """Drop picture, link, object and template relationships that the (rewritten) part no longer uses."""
    used = referenced_ids(root)
    doomed = [rid for rid, rel in part.rels.items() if rel.reltype in _DROPPABLE and rid not in used]
    for rid in doomed:
        part.rels.pop(rid)
    return len(doomed)


def drop_old_parts(doc) -> None:
    """Headers, footers and the stale ``stylesWithEffects`` copy of the old style sheet."""
    drop_relationships(doc.part, {RT.HEADER, RT.FOOTER, STYLES_WITH_EFFECTS})


def _owner_of(rels_name: str) -> str:
    """"word/_rels/document.xml.rels" -> "word/document.xml"; the root "_rels/.rels" -> "" (the package itself)."""
    folder, base = posixpath.split(posixpath.dirname(rels_name))  # ("word", "_rels")
    owner = base[: -len(".rels")] if base.endswith(".rels") else base
    return posixpath.join(folder, owner) if owner else ""


def _read_relationships(z: zipfile.ZipFile, names: set[str], problems: list[str]) -> dict[str, dict[str, tuple[str, str, bool]]]:
    """Every ``.rels`` file of the package (the root one and the ones of VML and other parts included)."""
    found: dict[str, dict[str, tuple[str, str, bool]]] = {}
    for rels_name in sorted(n for n in names if n.endswith(".rels")):
        owner = posixpath.join(posixpath.dirname(posixpath.dirname(rels_name)), posixpath.basename(rels_name)[: -len(".rels")])
        owner = owner.lstrip("/") if rels_name != "_rels/.rels" else ""
        if owner and owner not in names:
            problems.append(f"{rels_name} 的主部件 {owner} 不存在")
        folder = posixpath.dirname(owner)
        out = {}
        try:
            root = etree.fromstring(z.read(rels_name))
        except etree.XMLSyntaxError:
            problems.append(f"{rels_name} 不是合法的 XML")
            continue
        for rel in root.findall(_PKG + "Relationship"):
            external = rel.get("TargetMode") == "External"
            target = rel.get("Target", "")
            if not external:
                target = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
                if target not in names:
                    problems.append(f"{rels_name} 的关系 {rel.get('Id')} 指向不存在的部件 {target}")
            out[rel.get("Id")] = (rel.get("Type"), target, external)
        found[owner] = out
    if "_rels/.rels" not in names or not any(t.endswith("/officeDocument") for t, _, _ in found.get("", {}).values()):
        problems.append("根关系 _rels/.rels 里没有指向主文档的 officeDocument 关系")
    return found


def _check_anchors(roots: dict[str, etree._Element], problems: list[str]) -> None:
    """Bookmarks come in pairs, a hyperlink's anchor exists, comment and note ids point at real comments and notes."""
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    for name, root in roots.items():
        starts = [b.get(W + "id") for b in root.iter(W + "bookmarkStart")]
        ends = [b.get(W + "id") for b in root.iter(W + "bookmarkEnd")]
        for bookmark_id in sorted(set(starts) ^ set(ends)):
            problems.append(f"{name} 里的书签 {bookmark_id} 只有开始或只有结束")
        if len(starts) != len(set(starts)):
            problems.append(f"{name} 里有重复的书签 id")
    document = roots.get("word/document.xml")
    if document is None:
        return
    names = {b.get(W + "name") for b in document.iter(W + "bookmarkStart")}
    for link in document.iter(W + "hyperlink"):
        anchor = link.get(W + "anchor")
        if anchor and anchor not in names:
            problems.append(f"超链接指向的书签 {anchor} 不存在")
    comments = roots.get("word/comments.xml")
    comment_ids = {c.get(W + "id") for c in comments.iter(W + "comment")} if comments is not None else set()
    note_ids = {}
    for part, kind in (("word/footnotes.xml", "footnote"), ("word/endnotes.xml", "endnote")):
        notes = roots.get(part)
        note_ids[kind] = {n.get(W + "id") for n in notes} if notes is not None else set()
    # the references are looked for in every Word part: the body, the notes, the headers and the footers
    for name, root in roots.items():
        used = {tag: {n.get(W + "id") for n in root.iter(W + tag)} for tag in ("commentRangeStart", "commentRangeEnd", "commentReference")}
        for tag, ids in used.items():
            for missing in sorted(ids - comment_ids):
                problems.append(f"{name} 里的 {tag} {missing} 在 comments.xml 里没有对应的批注")
        if name != "word/comments.xml":
            for start_only in sorted(used["commentRangeStart"] ^ used["commentRangeEnd"]):
                problems.append(f"{name} 里批注 {start_only} 的范围只有开始或只有结束")
        for kind in ("footnote", "endnote"):
            refs = {n.get(W + "id") for n in root.iter(W + kind + "Reference")}
            for missing in sorted(refs - note_ids[kind]):
                problems.append(f"{name} 里的 {kind}Reference {missing} 在 word/{kind}s.xml 里没有对应的注释")


def verify_package(path: Path) -> list[str]:
    """Problems of a saved package (empty when it is consistent).

    All relationship files are read, the root one and those of VML and other parts included: every
    internal target exists, every ``r:id`` / ``r:embed`` / ``o:relid`` used in a part has a relationship
    in *that* part's file, every Word part has its own content type, and every override names a
    part that exists. Then the anchors: bookmarks in pairs, hyperlink targets, comment and note ids.
    """
    problems: list[str] = []
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        if "[Content_Types].xml" not in names:
            return ["缺少 [Content_Types].xml"]
        relationships = _read_relationships(z, names, problems)
        roots: dict[str, etree._Element] = {}
        for name in sorted(names):
            if name.endswith(".rels") or name.startswith("[") or not name.endswith((".xml", ".vml")):
                continue
            try:
                root = etree.fromstring(z.read(name))
            except etree.XMLSyntaxError:
                if name.endswith(".xml"):
                    problems.append(f"{name} 不是合法的 XML")
                continue
            roots[name] = root
            rels = relationships.get(name, {})
            for node in root.iter():
                for key, value in node.attrib.items():
                    ns = etree.QName(key).namespace
                    if ns == R_NS or (ns == O_NS and etree.QName(key).localname == "relid"):
                        if value not in rels:
                            problems.append(f"{name} 里的 {etree.QName(key).localname}={value} 没有对应的关系")
        _check_anchors({n: r for n, r in roots.items() if n.startswith("word/")}, problems)
        content = etree.fromstring(z.read("[Content_Types].xml"))
        defaults = {d.get("Extension").lower() for d in content.findall(_CT + "Default")}
        overrides = {o.get("PartName") for o in content.findall(_CT + "Override")}
        for name in sorted(names - {"[Content_Types].xml"}):
            extension = name.rsplit(".", 1)[-1].lower()
            generic_xml = extension == "xml" and name.startswith("word/")  # a Word part needs its own content type
            if "/" + name not in overrides and (generic_xml or extension not in defaults):
                problems.append(f"{name} 没有内容类型")
        for part_name in overrides:
            if part_name.lstrip("/") not in names:
                problems.append(f"内容类型里列了不存在的部件 {part_name}")
    return problems
