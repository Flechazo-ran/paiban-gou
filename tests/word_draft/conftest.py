import json
import os
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pytest
from docx_samples import make_compliant_draft

#: the one block of the compliant draft that the analyzer is unsure about (a heading made only by font)
CONFIRMED = {"实验设置": "heading_3"}


@dataclass
class Run:
    source: Path
    structure: Path
    output: Path
    analysis: Any  # DocxAnalysis
    result: Any  # BuildResult


@dataclass
class Analyzed:
    source: Path
    structure: Path
    analysis: Any  # DocxAnalysis


def confirm(structure_path: Path, edits: dict[str, str]) -> None:
    """What the user does after analyze: give the low-confidence blocks their role and mark them confirmed.

    ``edits`` maps the text of each low-confidence block to its role. The blocks that need review must be
    *exactly* the ones listed (each text once): a block that was not expected, or one that is missing, fails here
    instead of being confirmed by accident.
    """
    data = json.loads(structure_path.read_text(encoding="utf-8"))
    low = [b for b in data["blocks"] if b["confidence"] < 0.8 and not b["confirmed"]]
    assert sorted(b["text"] for b in low) == sorted(edits), [(b["index"], b["text"], b["confidence"]) for b in low]
    for block in low:
        block["role"], block["confirmed"] = edits[block["text"]], True
    structure_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def analyze_confirm_build(source: Path, work: Path, lists=None, partial: bool = False, edits=None) -> Run:
    from thesis_format.analyze.docx_analyzer import analyze_docx
    from thesis_format.build.from_docx import build_from_docx
    from thesis_format.profile import load_profile

    structure = work / "structure.json"
    analysis = analyze_docx(source, structure)
    confirm(structure, CONFIRMED if edits is None else edits)
    output = work / "out.docx"
    result = build_from_docx(structure, load_profile("bigc"), output, lists, partial)
    return Run(source, structure, output, analysis, result)


@pytest.fixture(scope="session")
def png(tmp_path_factory, write_png) -> Path:
    path = tmp_path_factory.mktemp("png") / "fig.png"
    write_png(path, 120, 80)
    return path


@pytest.fixture()
def make_draft(tmp_path, png):
    """``make_draft(problem=None, name="draft.docx")`` writes a draft into ``tmp_path`` and returns its path."""

    def make(problem: str | None = None, name: str = "draft.docx") -> Path:
        return make_compliant_draft(tmp_path / name, png, problem=problem)

    return make


@pytest.fixture()
def run_source(tmp_path):
    """``run_source(path, lists=None, partial=False, edits=None)``: analyze a draft, confirm the low-confidence blocks
    (``edits``, by default the font heading of the compliant draft), build."""

    def run(source: Path, lists=None, partial: bool = False, edits=None) -> Run:
        return analyze_confirm_build(source, tmp_path, lists, partial, edits)

    return run


@pytest.fixture()
def run_draft(make_draft, run_source):
    """``run_draft(problem=None, lists=None, partial=False, edits=None)``: make the sample draft, then analyze, confirm and build it."""

    def run(problem: str | None = None, lists=None, partial: bool = False, edits=None) -> Run:
        return run_source(make_draft(problem), lists, partial, edits)

    return run


@pytest.fixture(scope="session")
def analyzed_draft(tmp_path_factory, png) -> Analyzed:
    """The compliant draft analyzed once per test session (nothing confirmed, nothing built)."""
    from thesis_format.analyze.docx_analyzer import analyze_docx

    work = tmp_path_factory.mktemp("analyzed")
    source = make_compliant_draft(work / "draft.docx", png)
    analysis = analyze_docx(source, work / "structure.json")
    return Analyzed(source, work / "structure.json", analysis)


@pytest.fixture(scope="session")
def built_draft(tmp_path_factory, png) -> Run:
    """The compliant draft analyzed and built once per test session, with both lists."""
    work = tmp_path_factory.mktemp("draft")
    return analyze_confirm_build(make_compliant_draft(work / "draft.docx", png), work, ["figures", "tables"])


@pytest.fixture(scope="session")
def wml_schema():
    """The ECMA-376 Transitional schema of WordprocessingML, compiled once (set ``OOXML_XSD_DIR``; the tests skip without it)."""
    from lxml import etree

    folder = os.environ.get("OOXML_XSD_DIR", "")
    if not (folder and (Path(folder) / "wml.xsd").is_file()):
        pytest.skip("set OOXML_XSD_DIR to a folder with the ECMA-376 Transitional wml.xsd")
    return etree.XMLSchema(etree.parse(str(Path(folder) / "wml.xsd")))


@pytest.fixture()
def clean(tmp_path, make_draft):
    """``clean(problem=None)``: the compliant draft (or a problem variant) with its content put right; returns the path."""
    from clean_draft import fix_content

    def make(problem: str | None = None) -> Path:
        return fix_content(make_draft(problem), tmp_path)

    return make
