#!/usr/bin/env python3
"""Pack what a user's assistant needs to run the skill into one zip: paiban-gou.zip with a folder paiban-gou/.

The repository also holds the tests, the design documents, the CI scripts and the samples; a user does not need them,
so the zip has only the files below. Standard library only.

    python3 scripts/build_skill_zip.py [-o dist/paiban-gou.zip]
"""
from __future__ import annotations

import argparse
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
FOLDER = "paiban-gou"
#: files and folders the skill runs with: SKILL.md and its agent metadata, what uv needs to build and run the command
#: (pyproject.toml, uv.lock, src/, schools/; pyproject names README.md and LICENSE), and the version history
INCLUDE = ("SKILL.md", "agents", "README.md", "LICENSE", "CHANGELOG.md", "pyproject.toml", "uv.lock", "src", "schools")
SKIP_NAMES = {"__pycache__", ".DS_Store"}
SKIP_SUFFIXES = {".pyc", ".docx", ".doc", ".pdf"}


def files() -> list[Path]:
    out = []
    for name in INCLUDE:
        path = ROOT / name
        if not path.exists():
            raise SystemExit(f"missing: {name}")
        candidates = [path] if path.is_file() else sorted(p for p in path.rglob("*") if p.is_file())
        for p in candidates:
            parts = set(p.relative_to(ROOT).parts)
            if parts & SKIP_NAMES or p.suffix in SKIP_SUFFIXES or p.name.endswith(".egg-info"):
                continue
            out.append(p)
    return out


def build(output: Path) -> Path:
    output.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as z:
        for p in files():
            info = zipfile.ZipInfo(f"{FOLDER}/{p.relative_to(ROOT).as_posix()}", date_time=(2026, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o644 << 16  # the same bytes every time: no dates or modes from this machine
            z.writestr(info, p.read_bytes())
    return output


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("-o", "--output", default=str(ROOT / "dist" / f"{FOLDER}.zip"))
    out = build(Path(parser.parse_args(argv).output))
    print(f"{out} ({out.stat().st_size // 1024} KB)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
