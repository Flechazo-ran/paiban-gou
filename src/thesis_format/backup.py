"""Never write over something the user may still need: keep the old file under a free name first."""
from __future__ import annotations

import shutil
from pathlib import Path


def backup_path(path: Path) -> Path:
    """A free backup name for ``path``: ``out.bak.docx``, ``out.bak.2.docx`` ...; ``x.json`` -> ``x.json.bak``, ``x.json.bak.2``."""
    def named(number: int) -> Path:
        tag = ".bak" if number == 1 else f".bak.{number}"
        return path.with_name(f"{path.stem}{tag}{path.suffix}") if path.suffix == ".docx" else path.with_name(f"{path.name}{tag}")

    number = 1
    while named(number).exists():
        number += 1
    return named(number)


def make_backup(path: Path) -> Path:
    """Copy ``path`` to its backup name and return that name."""
    target = backup_path(path)
    shutil.copy2(path, target)
    return target
