"""Never write over something the user may still need: keep the old file under a free name first.

The files the user does not hand in (backups, structure.json, the check report, the list of renumbered items, the
PDFs used for 续表) go into a folder next to the thesis, ``论文_排版过程/``, so that next to the draft there is only
the thesis and its cover."""
from __future__ import annotations

import shutil
from pathlib import Path
from typing import Optional


def work_folder(output: Path) -> Path:
    """The folder for the files around the thesis ``output``: 论文_排版.docx -> 论文_排版过程/."""
    return output.with_name(f"{output.stem}过程")


def backup_path(path: Path, folder: Optional[Path] = None) -> Path:
    """A free backup name for ``path`` (in ``folder``, or next to it): ``out.bak.docx``, ``out.bak.2.docx`` ...;
    ``x.json`` -> ``x.json.bak``, ``x.json.bak.2``."""
    where = folder if folder is not None else path.parent

    def named(number: int) -> Path:
        tag = ".bak" if number == 1 else f".bak.{number}"
        return where / (f"{path.stem}{tag}{path.suffix}" if path.suffix == ".docx" else f"{path.name}{tag}")

    number = 1
    while named(number).exists():
        number += 1
    return named(number)


def make_backup(path: Path, folder: Optional[Path] = None) -> Path:
    """Copy ``path`` to its backup name (in ``folder``, or next to it) and return that name."""
    target = backup_path(path, folder)
    target.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(path, target)
    return target


def keep_aside(path: Path, folder: Path, tag: str) -> Path:
    """Move ``path`` into ``folder`` as ``<stem>.<tag><suffix>`` (``.<tag>.2`` … when taken) and return where it went."""
    folder.mkdir(parents=True, exist_ok=True)
    number = 1
    while True:
        name = f"{path.stem}.{tag}{'' if number == 1 else f'.{number}'}{path.suffix}"
        if not (folder / name).exists():
            break
        number += 1
    return Path(shutil.move(str(path), str(folder / name)))
