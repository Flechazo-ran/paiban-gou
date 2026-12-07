"""Family names of the font files in a folder, read from the ``name`` table with the standard library only.

macOS has no ``fc-list``, and ``system_profiler SPFontsDataType`` needs half a minute. A font file starts with a table
directory; the ``name`` table is a few kilobytes, so reading just that table makes a scan of the system fonts take a
fraction of a second, and no font library (fontTools) has to become a dependency.
"""
from __future__ import annotations

import os
import struct
from pathlib import Path
from typing import Iterable

_SUFFIXES = {".ttf", ".otf", ".ttc", ".otc"}
_FAMILY_IDS = {1, 16}  # font family, typographic family
_MAX_NAME_TABLE = 1 << 20


def _decode(platform: int, data: bytes) -> str:
    return data.decode("utf-16-be" if platform in (0, 3) else "mac_roman", errors="ignore")


def _names_at(handle, start: int) -> set[str]:
    """Family names of the single font whose table directory starts at ``start``."""
    handle.seek(start)
    head = handle.read(12)
    if len(head) < 12 or head[:4] not in (b"\x00\x01\x00\x00", b"OTTO", b"true", b"typ1"):
        return set()
    count = struct.unpack(">H", head[4:6])[0]
    directory = handle.read(16 * count)
    for i in range(len(directory) // 16):
        tag, _, offset, length = struct.unpack(">4sLLL", directory[16 * i:16 * i + 16])
        if tag == b"name" and length <= _MAX_NAME_TABLE:
            handle.seek(offset)
            return _parse_name_table(handle.read(length))
    return set()


def _parse_name_table(table: bytes) -> set[str]:
    if len(table) < 6:
        return set()
    _, count, strings = struct.unpack(">3H", table[:6])
    names = set()
    for i in range(count):
        row = table[6 + 12 * i:18 + 12 * i]
        if len(row) < 12:
            break
        platform, _, _, name_id, length, offset = struct.unpack(">6H", row)
        if name_id in _FAMILY_IDS:
            text = _decode(platform, table[strings + offset:strings + offset + length]).strip()
            if text:
                names.add(text)
    return names


def font_family_names(path: Path) -> set[str]:
    """The family names (every language) of a font file or font collection; empty when it cannot be read."""
    try:
        with open(path, "rb") as handle:
            if handle.read(4) == b"ttcf":
                _, n = struct.unpack(">LL", handle.read(8))
                offsets = struct.unpack(f">{min(n, 256)}L", handle.read(4 * min(n, 256)))
                return set().union(*(_names_at(handle, o) for o in offsets))
            return _names_at(handle, 0)
    except (OSError, struct.error):
        return set()


def scan_font_families(folders: Iterable[Path]) -> set[str]:
    """Family names of every font file below ``folders`` (a folder that does not exist is skipped)."""
    names: set[str] = set()
    for folder in folders:
        for root, _, files in os.walk(folder):
            for file in files:
                if os.path.splitext(file)[1].lower() in _SUFFIXES:
                    names |= font_family_names(Path(root, file))
    return names
