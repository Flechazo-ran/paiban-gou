"""Generate the sample figures (plain PNG files, standard library only).

Usage: python make_images.py [output-dir]   (default: ./figures)
"""
import struct
import sys
import zlib
from pathlib import Path


def write_png(path: Path, width: int, height: int, rgb=(70, 130, 180)) -> None:
    """Write a width x height PNG with a simple diagonal gradient."""
    rows = []
    for y in range(height):
        row = bytearray([0])  # filter type 0
        for x in range(width):
            shade = (x + y) * 60 // (width + height)
            row += bytes(min(255, c + shade) for c in rgb)
        rows.append(bytes(row))
    raw = b"".join(rows)

    def chunk(kind: bytes, data: bytes) -> bytes:
        body = kind + data
        return struct.pack(">I", len(data)) + body + struct.pack(">I", zlib.crc32(body) & 0xFFFFFFFF)

    png = (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
        + chunk(b"IDAT", zlib.compress(raw, 9))
        + chunk(b"IEND", b"")
    )
    path.write_bytes(png)


def main(out: Path) -> None:
    out.mkdir(parents=True, exist_ok=True)
    write_png(out / "fig-system.png", 640, 360, (70, 130, 180))
    write_png(out / "fig-result.png", 1600, 900, (180, 100, 70))  # wider than the text block


if __name__ == "__main__":
    main(Path(sys.argv[1]) if len(sys.argv) > 1 else Path("figures"))
