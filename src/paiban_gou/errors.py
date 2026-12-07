"""Errors shown to the user with a source location."""
from __future__ import annotations

import os
from pathlib import Path


class MarkdownError(Exception):
    """Problem in the Markdown input; ``line`` is 1-based (None when unknown)."""

    def __init__(self, line: int | None, message: str):
        self.line = line
        self.message = message
        super().__init__(f"第 {line} 行：{message}" if line else message)


class BuildError(Exception):
    """The input cannot be turned into a document (shown to the user as is)."""


def refuse_overwrite(output: Path, *inputs: Path) -> None:
    """Refuse to write ``output`` when it is (or links to) one of the ``inputs``."""
    for source in inputs:
        same = output.resolve() == source.resolve()
        if not same and output.exists() and source.exists():
            same = os.path.samefile(output, source)
        if same:
            raise BuildError(f"输出文件 {output} 就是输入文件 {source.name}，写入会覆盖原文件，已拒绝")
