"""Warnings collected while building (shown to the user, never raised)."""
from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class BuildWarning:
    kind: str  # "math" | "header" | "table" | ...
    message: str
    location: str = ""  # e.g. "thesis.md:42"

    def __str__(self) -> str:
        where = f"{self.location}: " if self.location else ""
        return f"[{self.kind}] {where}{self.message}"
