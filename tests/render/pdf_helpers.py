"""Reading a rendered PDF: footer page numbers, header text, chapter title positions, table rules."""
from __future__ import annotations

import re
from typing import Optional

import pymupdf

MM = 72 / 25.4  # points per millimetre
_ROMAN = {"I": 1, "V": 5, "X": 10, "L": 50, "C": 100, "D": 500, "M": 1000}


_STRICT_ROMAN = re.compile(r"M{0,3}(CM|CD|D?C{0,3})(XC|XL|L?X{0,3})(IX|IV|V?I{0,3})")


def roman_to_int(text: str) -> Optional[int]:
    """The value of an upper-case Roman numeral in its one standard form; None for "", "IIII", "IC" and the like."""
    if not text or not _STRICT_ROMAN.fullmatch(text):
        return None
    total = 0
    for c, following in zip(text, text[1:] + " "):
        value = _ROMAN[c]
        total += -value if _ROMAN.get(following, 0) > value else value
    return total


def _band(page, top_mm: float, bottom_mm: float) -> str:
    """The text between two distances from the top edge of the page, blanks removed."""
    clip = pymupdf.Rect(0, top_mm * MM, page.rect.width, bottom_mm * MM)
    return "".join(page.get_text("text", clip=clip).split())


def footer_number(page, band_mm: float = 22.0) -> Optional[tuple[str, int]]:
    """``("roman", 3)`` or ``("arabic", 12)`` from the foot of the page; None when it holds no page number.

    The foot is 15 mm from the edge and the text area ends 25 mm from it, so the lowest 22 mm hold only the number.
    """
    height_mm = page.rect.height / MM
    text = _band(page, height_mm - band_mm, height_mm)
    if text.isdigit():
        return "arabic", int(text)
    value = roman_to_int(text)
    return ("roman", value) if value else None


def header_right(page, left: str, band_mm: float = 26.0) -> Optional[str]:
    """The text after the fixed left part of the header (the top 26 mm of the page); None when the page has no such header."""
    text = _band(page, 0, band_mm)
    prefix = "".join(left.split())
    return text[len(prefix):] if text.startswith(prefix) else None


def title_tops(doc, pattern: str = r"第\d+章", min_size: float = 15.0) -> list[tuple[int, float]]:
    """``(page index, top of the line)`` of every large line that starts like a chapter title.

    A contents entry is set in a small size and is not counted.
    """
    found = []
    for number, page in enumerate(doc):
        for block in page.get_text("dict")["blocks"]:
            for line in block.get("lines", []):
                text = "".join(s["text"] for s in line["spans"]).replace(" ", "").replace("　", "")
                if re.match(pattern, text) and max(s["size"] for s in line["spans"]) >= min_size:
                    found.append((number, line["bbox"][1]))
    return found


def horizontal_rules(page, min_length: float = 50.0) -> list[tuple[float, float]]:
    """``(y, thickness)`` of the long horizontal lines of a page, top to bottom.

    A rule can be a stroked line (its width is the thickness) or a thin filled rectangle (its height is); both count.
    """
    rules: dict[float, float] = {}
    for path in page.get_drawings():
        for item in path["items"]:
            if item[0] == "l":
                a, b = item[1], item[2]
                if abs(a.y - b.y) < 0.01 and abs(a.x - b.x) >= min_length:
                    rules[round(a.y, 1)] = path.get("width") or 0.0
            elif item[0] == "re":
                rect = item[1]
                if rect.height < 3 and rect.width >= min_length:
                    rules[round(rect.y0 + rect.height / 2, 1)] = rect.height
    return sorted(rules.items())


def pages_with(doc, needle: str) -> list[int]:
    return [n for n, page in enumerate(doc) if needle in "".join(page.get_text("text").split())]


def ink_pixels(page, rect, dpi: int = 100, threshold: int = 128) -> int:
    """How many dark pixels the page has inside ``rect`` (points) once rasterised; 0 for a blank area."""
    pixmap = page.get_pixmap(clip=pymupdf.Rect(*rect), dpi=dpi, colorspace=pymupdf.csGRAY)
    return sum(1 for value in pixmap.samples if value < threshold)


def equation_rows(doc, pattern: str = r"（\d+-\d+）") -> list[tuple[int, str, pymupdf.Rect]]:
    """``(page index, label, area)`` for each display equation: a right-hand line that is only its number, and the
    area to its left on the same line, where the formula itself stands."""
    rows = []
    for number, page in enumerate(doc):
        for block in page.get_text("dict")["blocks"]:
            for line in block.get("lines", []):
                text = "".join(s["text"] for s in line["spans"]).replace(" ", "")
                x0, y0, x1, y1 = line["bbox"]
                if re.fullmatch(pattern, text) and x0 > page.rect.width / 2:
                    rows.append((number, text, pymupdf.Rect(72.0, y0, x0 - 4, y1)))
    return rows


def ink_extent(page, rect, dpi: int = 300, threshold: int = 128) -> Optional[tuple[float, float]]:
    """``(left, right)`` in points of the dark pixels inside ``rect``, or None when the area is blank."""
    pixmap = page.get_pixmap(clip=pymupdf.Rect(*rect), dpi=dpi, colorspace=pymupdf.csGRAY)
    width, height, samples = pixmap.width, pixmap.height, pixmap.samples
    dark = [x for x in range(width) if any(samples[y * width + x] < threshold for y in range(height))]
    if not dark:
        return None
    scale = 72 / dpi
    return rect[0] + dark[0] * scale, rect[0] + (dark[-1] + 1) * scale


def formula_clipping(doc, column_right_mm: dict[str, float], tolerance_mm: float = 1.0) -> list[str]:
    """What is wrong with the formulas of ``equation_rows``, as messages (empty when all is well).

    ``column_right_mm``: the label of a formula set in a table -> where the right edge of its formula column is
    (distance from the left edge of the page). For each equation row the ink of the formula must exist, end left of
    the number, and (table formulas) not end within ``tolerance_mm`` of the column edge: LibreOffice cuts a formula
    object that is wider than its cell, so the ink then ends exactly at the cell border.
    """
    problems = []
    for number, label, area in equation_rows(doc):
        number_left = area.x1 + 4  # equation_rows stops 4 pt short of the number
        extent = ink_extent(doc[number], pymupdf.Rect(0, area.y0, number_left - 0.2, area.y1))
        if extent is None:
            problems.append(f"{label}: no formula ink on page {number + 1}")
            continue
        if extent[1] > number_left - 1:
            problems.append(f"{label}: the formula ink ends at {extent[1] / MM:.1f} mm, not left of the number ({number_left / MM:.1f} mm)")
        edge = column_right_mm.get(label)
        if edge is not None and extent[1] / MM > edge - tolerance_mm:
            problems.append(f"{label}: the formula ink ends at {extent[1] / MM:.1f} mm, within {tolerance_mm:g} mm of the "
                            f"formula column edge ({edge:.1f} mm): the formula is cut off")
    return problems
