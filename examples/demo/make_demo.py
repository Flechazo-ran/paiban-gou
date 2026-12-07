#!/usr/bin/env python3
"""Generate examples/demo/示例初稿.docx: a thesis draft whose content is fine and whose format is a mess.

It reuses the compliant-draft generator of the tests (tests/word_draft/docx_samples.py), so the demo and the tests
exercise the same document: hand-typed numbers, a mix of fonts and colours, 1.5 line spacing, a table with a
two-row header and merged cells, OMML and MathType-like formulas, a footnote, a comment, citations.
All text is made up. Run it from the repository root (needs the project's dependencies, so `uv run`):

    uv run python examples/demo/make_demo.py [output.docx]
"""
from __future__ import annotations

import importlib.util
import re
import sys
import tempfile
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
DEFAULT_OUTPUT = HERE / "示例初稿.docx"
FIXED_TIME = (2026, 12, 7, 0, 0, 0)  # zip timestamp and comment date, so the same code gives the same bytes
FIXED_DATE = "2026-12-07T00:00:00Z"


def _load(name: str, path: Path):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    sys.modules[name] = module
    spec.loader.exec_module(module)
    return module


def make_demo(output: Path = DEFAULT_OUTPUT) -> Path:
    images = _load("bigc_make_images", ROOT / "examples" / "bigc-sample" / "make_images.py")
    samples = _load("docx_samples", ROOT / "tests" / "word_draft" / "docx_samples.py")
    with tempfile.TemporaryDirectory() as tmp:
        png = Path(tmp) / "fig.png"
        images.write_png(png, 120, 80)
        samples.make_compliant_draft(Path(output), png)
    return _freeze(Path(output))


def _freeze(path: Path) -> Path:
    """Rewrite the zip with a fixed timestamp and a fixed comment date: python-docx stamps both with the clock."""
    with zipfile.ZipFile(path) as source:
        entries = [(info, source.read(info.filename)) for info in source.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as target:
        for info, data in entries:
            if info.filename == "word/comments.xml":
                data = re.sub(rb'w:date="[^"]*"', b'w:date="' + FIXED_DATE.encode() + b'"', data)
            fixed = zipfile.ZipInfo(info.filename, FIXED_TIME)
            fixed.compress_type = zipfile.ZIP_DEFLATED
            fixed.external_attr = info.external_attr
            target.writestr(fixed, data)
    return path


if __name__ == "__main__":
    print(make_demo(Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_OUTPUT))
