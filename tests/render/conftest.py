"""Fixtures of the render tests: LibreOffice, the two sample documents and their PDFs."""
import json
import shutil
import sys
from pathlib import Path

import pymupdf
import pytest

from lo_convert import OUT, convert_updated


@pytest.fixture(scope="session")
def soffice() -> str:
    path = shutil.which("soffice")
    if path is None:
        pytest.skip("LibreOffice (soffice) is not installed here; the render tests run on CI")
    return path


@pytest.fixture(scope="session")
def markdown_docx(built_sample) -> Path:
    return built_sample[0] / "thesis.docx"


@pytest.fixture(scope="session")
def markdown_plans(built_sample):
    return built_sample[2].plans


@pytest.fixture(scope="session")
def word_build(tmp_path_factory, root, write_png):
    """The P3 compliant draft (content put right), analyzed, confirmed and built with both lists."""
    sys.path.insert(0, str(root / "tests" / "word_draft"))
    from clean_draft import fix_content
    from docx_samples import make_compliant_draft

    from thesis_format.analyze.docx_analyzer import analyze_docx
    from thesis_format.build.from_docx import build_from_docx
    from thesis_format.profile import load_profile

    work = tmp_path_factory.mktemp("render-draft")
    png = work / "fig.png"
    write_png(png, 120, 80)
    source = fix_content(make_compliant_draft(work / "draft.docx", png), work)
    structure = work / "structure.json"
    analyze_docx(source, structure)
    data = json.loads(structure.read_text(encoding="utf-8"))
    for block in data["blocks"]:  # the one block the analyzer is unsure about is a heading made only by font
        if block["confidence"] < 0.8:
            block.update(role="heading_3", confirmed=True)
    structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    return build_from_docx(structure, load_profile("bigc"), work / "out.docx", ["figures", "tables"], False)


@pytest.fixture(scope="session")
def markdown_pdf(soffice, markdown_docx):
    return pymupdf.open(convert_updated(markdown_docx, OUT / "markdown-sample.pdf"))


@pytest.fixture(scope="session")
def word_pdf(soffice, word_build):
    return pymupdf.open(convert_updated(word_build.path, OUT / "word-draft.pdf"))
