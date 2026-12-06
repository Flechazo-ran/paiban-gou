"""analyze and build must never write over the file they read."""
import os

import pytest

from thesis_format.analyze.markdown_analyzer import analyze_markdown
from thesis_format.build.from_markdown import build_from_markdown
from thesis_format.errors import BuildError
from thesis_format.profile import load_profile


def test_analyze_refuses_to_overwrite_the_markdown_source(md_file):
    path = md_file("# 引言\n\n正文。\n")
    before = path.read_bytes()
    with pytest.raises(BuildError, match="覆盖原文件"):
        analyze_markdown(path, path)
    assert path.read_bytes() == before


def test_analyze_refuses_a_symlink_to_the_source(md_file, tmp_path):
    path = md_file("# 引言\n\n正文。\n")
    before = path.read_bytes()
    link = tmp_path / "structure.json"
    os.symlink(path, link)
    with pytest.raises(BuildError, match="覆盖原文件"):
        analyze_markdown(path, link)
    assert path.read_bytes() == before and link.is_symlink()


def test_analyze_refuses_a_different_spelling_of_the_same_path(md_file, tmp_path):
    path = md_file("# 引言\n\n正文。\n")
    before = path.read_bytes()
    with pytest.raises(BuildError):
        analyze_markdown(path, tmp_path / "." / "t.md")
    assert path.read_bytes() == before


def test_build_refuses_to_overwrite_its_inputs(md_file, tmp_path):
    path = md_file("# 引言\n\n正文。\n")
    structure = tmp_path / "s.json"
    analyze_markdown(path, structure)
    profile = load_profile("bigc")
    src_before, structure_before = path.read_bytes(), structure.read_bytes()
    for target in (path, structure):
        with pytest.raises(BuildError, match="覆盖原文件"):
            build_from_markdown(structure, profile, target)
    link = tmp_path / "out.docx"
    os.symlink(path, link)
    with pytest.raises(BuildError, match="覆盖原文件"):
        build_from_markdown(structure, profile, link)
    assert path.read_bytes() == src_before and structure.read_bytes() == structure_before
