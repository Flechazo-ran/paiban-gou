"""structure.json: the role annotation list that sits between analyze and build.

It stores *which role each block of the source file has*, not the content.
``build`` goes back to the source file for the content and refuses to run when
the source changed after ``analyze`` (sha256 mismatch).
"""
from __future__ import annotations

import hashlib
import json
from pathlib import Path
from typing import Literal

from pydantic import BaseModel, ConfigDict, ValidationError

Role = Literal[
    "abstract", "abstract_en", "keywords", "keywords_en", "conclusion",
    "acknowledgement",
    "heading_1", "heading_2", "heading_3", "body", "list_item",
    "figure", "figure_caption", "table", "table_caption", "equation",
    "symbol_table",
    "references_heading", "reference_item", "appendix_heading", "appendix_title",
    "discard",
]
ROLES: tuple[str, ...] = Role.__args__  # type: ignore[attr-defined]

LOW_CONFIDENCE = 0.8


class StructureError(Exception):
    """structure.json is malformed, or does not match its source file."""


class Block(BaseModel):
    model_config = ConfigDict(extra="forbid")

    id: int
    kind: Literal["paragraph", "table", "figure", "equation"]
    index: int  # Markdown: 1-based line number; Word: paragraph/table position
    role: Role
    text: str
    confidence: float = 1.0
    confirmed: bool = False


class Options(BaseModel):
    model_config = ConfigDict(extra="forbid")

    lists: list[Literal["figures", "tables", "symbols"]] = []


class Structure(BaseModel):
    model_config = ConfigDict(extra="forbid")

    source: str  # path of the source file, relative to the structure.json folder
    sha256: str
    options: Options = Options()
    blocks: list[Block]

    def needs_review(self) -> list[Block]:
        return [b for b in self.blocks if b.confidence < LOW_CONFIDENCE and not b.confirmed]


def sha256_of(path: Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def save_structure(structure: Structure, path: Path) -> None:
    path.write_text(
        json.dumps(structure.model_dump(mode="json"), ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )


def load_structure(path: Path) -> Structure:
    try:
        return Structure.model_validate_json(path.read_text(encoding="utf-8"))
    except ValidationError as exc:
        first = exc.errors()[0]
        loc = ".".join(str(p) for p in first["loc"])
        raise StructureError(f"{path.name}: {loc}: {first['msg']}") from exc
    except ValueError as exc:
        raise StructureError(f"{path.name}: 不是合法的 JSON：{exc}") from exc


def resolve_source(structure: Structure, structure_path: Path) -> Path:
    """Return the source file path and verify it was not changed since analyze."""
    source = (structure_path.parent / structure.source).resolve()
    if not source.is_file():
        raise StructureError(f"找不到源文件 {source}")
    if sha256_of(source) != structure.sha256:
        raise StructureError(
            f"源文件 {source.name} 在 analyze 之后被改过（sha256 不一致），请重新运行 analyze"
        )
    return source
