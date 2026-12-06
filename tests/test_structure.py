import pytest

from thesis_format.structure import (
    Block,
    Structure,
    StructureError,
    load_structure,
    resolve_source,
    save_structure,
    sha256_of,
)


def make(tmp_path):
    src = tmp_path / "thesis.md"
    src.write_text("# 引言\n", encoding="utf-8")
    structure = Structure(
        source="thesis.md",
        sha256=sha256_of(src),
        options={"lists": ["figures"]},
        blocks=[Block(id=1, kind="paragraph", index=1, role="heading_1", text="引言")],
    )
    path = tmp_path / "structure.json"
    save_structure(structure, path)
    return src, path


def test_roundtrip(tmp_path):
    _, path = make(tmp_path)
    loaded = load_structure(path)
    assert loaded.blocks[0].role == "heading_1"
    assert loaded.options.lists == ["figures"]
    assert '"confirmed": false' in path.read_text(encoding="utf-8")


def test_source_change_is_detected(tmp_path):
    src, path = make(tmp_path)
    assert resolve_source(load_structure(path), path) == src.resolve()
    src.write_text("# 引言\n\n新增\n", encoding="utf-8")
    with pytest.raises(StructureError, match="sha256"):
        resolve_source(load_structure(path), path)


def test_unknown_role_names_the_field(tmp_path):
    _, path = make(tmp_path)
    path.write_text(path.read_text(encoding="utf-8").replace("heading_1", "heading_9"), encoding="utf-8")
    with pytest.raises(StructureError, match="blocks.0.role"):
        load_structure(path)


def test_low_confidence_blocks_need_review():
    s = Structure(
        source="a.md",
        sha256="x",
        blocks=[
            Block(id=1, kind="paragraph", index=1, role="body", text="a", confidence=0.5),
            Block(id=2, kind="paragraph", index=2, role="body", text="b", confidence=0.5, confirmed=True),
            Block(id=3, kind="paragraph", index=3, role="body", text="c"),
        ],
    )
    assert [b.id for b in s.needs_review()] == [1]
