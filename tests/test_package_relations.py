"""Every relationship id used in the document must point at a real part of the right type."""
import posixpath
import zipfile

from lxml import etree

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"


def load_rels(z, part):
    folder, name = posixpath.split(part)
    rels_name = posixpath.join(folder, "_rels", name + ".rels")
    root = etree.fromstring(z.read(rels_name))
    out = {}
    for rel in root.findall(f"{{{PKG_NS}}}Relationship"):
        target = posixpath.normpath(posixpath.join(folder, rel.get("Target")))
        out[rel.get("Id")] = (rel.get("Type"), target)
    return out


def used_ids(root):
    ids = []
    for element in root.iter():
        for key, value in element.attrib.items():
            if key.startswith(f"{{{R_NS}}}"):
                ids.append((etree.QName(element).localname, etree.QName(key).localname, value))
    return ids


def test_every_r_id_resolves_to_an_existing_part_of_the_right_type(built_sample):
    work, _, _ = built_sample
    expected_type = {"headerReference": "header", "footerReference": "footer", "blip": "image"}
    with zipfile.ZipFile(work / "thesis.docx") as z:
        names = set(z.namelist())
        rels = load_rels(z, "word/document.xml")
        used = used_ids(etree.fromstring(z.read("word/document.xml")))
        kinds = {tag for tag, _, _ in used}
        assert {"headerReference", "footerReference", "blip"} <= kinds  # the sample really uses all three
        for tag, attr, rid in used:
            assert rid in rels, f"dangling r:{attr}={rid} on <{tag}>"
            rel_type, target = rels[rid]
            assert rel_type == TYPE + expected_type[tag], (tag, rid, rel_type)
            assert target in names, f"{target} is referenced but missing"
        # 15 sections (the blank cover page is one): one header and one footer each; two figures
        counts = {t: sum(1 for tag, _, _ in used if tag == t) for t in expected_type}
        assert counts == {"headerReference": 15, "footerReference": 15, "blip": 2}
        # the footnotes part is related and every part has a content type
        assert any(t == TYPE + "footnotes" for t, _ in rels.values())
        content = etree.fromstring(z.read("[Content_Types].xml"))
        defaults = {d.get("Extension") for d in content.findall(f"{{{CT_NS}}}Default")}
        overrides = {o.get("PartName") for o in content.findall(f"{{{CT_NS}}}Override")}
        for name in names - {"[Content_Types].xml"}:
            assert "/" + name in overrides or name.rsplit(".", 1)[-1] in defaults, name


def test_unused_relationships_do_not_point_at_missing_parts(built_sample):
    work, _, _ = built_sample
    with zipfile.ZipFile(work / "thesis.docx") as z:
        names = set(z.namelist())
        for part in [n for n in names if n.endswith(".rels") and n.startswith("word/_rels/")]:
            owner = posixpath.join("word", posixpath.basename(part)[: -len(".rels")])
            for rid, (_, target) in load_rels(z, owner).items():
                assert target in names, (part, rid, target)
