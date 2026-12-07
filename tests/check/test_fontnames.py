"""Reading the family names of font files without a font library."""
import struct
import time

from thesis_format.check.fontnames import font_family_names, scan_font_families


def name_table(records: list[tuple[int, int, int, str]]) -> bytes:
    """A ``name`` table; each record is (platform, name id, language, text)."""
    strings, rows, offset = b"", b"", 0
    for platform, name_id, language, text in records:
        data = text.encode("utf-16-be" if platform in (0, 3) else "mac_roman")
        rows += struct.pack(">6H", platform, 1 if platform == 3 else 0, language, name_id, len(data), offset)
        strings += data
        offset += len(data)
    return struct.pack(">3H", 0, len(records), 6 + 12 * len(records)) + rows + strings


def sfnt(records, base: int = 0) -> bytes:
    """A font with just a ``name`` table, whose table data starts at file offset ``base`` + 28."""
    table = name_table(records)
    header = struct.pack(">4sHHHH", b"\x00\x01\x00\x00", 1, 16, 0, 0)
    entry = struct.pack(">4sIII", b"name", 0, base + 28, len(table))
    return header + entry + table


def ttc(*fonts: list) -> bytes:
    head_size = 12 + 4 * len(fonts)
    blobs, offsets, at = [], [], head_size
    for records in fonts:
        offsets.append(at)
        blob = sfnt(records, base=at)
        blobs.append(blob)
        at += len(blob)
    return b"ttcf" + struct.pack(">LL", 0x10000, len(fonts)) + b"".join(struct.pack(">L", o) for o in offsets) + b"".join(blobs)


def test_a_font_file_gives_its_family_names_in_every_language(tmp_path):
    path = tmp_path / "simsun.ttf"
    path.write_bytes(sfnt([(3, 1, 0x409, "SimSun"), (3, 1, 0x804, "宋体"), (3, 2, 0x409, "Regular"),
                           (3, 4, 0x409, "SimSun Regular"), (1, 1, 0, "SimSun")]))
    assert font_family_names(path) == {"SimSun", "宋体"}


def test_the_typographic_family_counts_and_a_collection_gives_all_its_fonts(tmp_path):
    path = tmp_path / "set.ttc"
    path.write_bytes(ttc([(3, 1, 0x409, "Heiti SC Light"), (3, 16, 0x409, "Heiti SC")], [(3, 1, 0x409, "SimHei")]))
    assert font_family_names(path) == {"Heiti SC Light", "Heiti SC", "SimHei"}


def test_a_broken_or_foreign_file_gives_nothing_and_does_not_raise(tmp_path):
    (tmp_path / "a.ttf").write_bytes(b"")
    (tmp_path / "b.ttf").write_bytes(b"not a font at all, just text" * 10)
    (tmp_path / "c.ttf").write_bytes(sfnt([(3, 1, 0x409, "Cut")])[:30])
    for name in ("a.ttf", "b.ttf", "c.ttf"):
        assert font_family_names(tmp_path / name) == set()


def test_folders_are_scanned_below_and_missing_folders_are_skipped(tmp_path):
    (tmp_path / "Supplemental").mkdir()
    (tmp_path / "x.ttf").write_bytes(sfnt([(3, 1, 0x409, "Arial")]))
    (tmp_path / "Supplemental" / "y.otf").write_bytes(sfnt([(3, 1, 0x409, "SimHei")]))
    (tmp_path / "readme.txt").write_text("SimSun")
    assert scan_font_families([tmp_path, tmp_path / "missing"]) == {"Arial", "SimHei"}


def test_a_few_hundred_fonts_are_read_well_within_a_second(tmp_path):
    for i in range(300):
        (tmp_path / f"f{i}.ttf").write_bytes(sfnt([(3, 1, 0x409, f"Family {i}")]) + b"\0" * 200_000)
    start = time.perf_counter()
    assert len(scan_font_families([tmp_path])) == 300
    assert time.perf_counter() - start < 1.0
