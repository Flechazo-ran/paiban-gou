import shutil
import subprocess
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
pytestmark = pytest.mark.skipif(shutil.which("git") is None or not (ROOT / ".git").exists(), reason="needs a git checkout")

REFERENCE_DIR = "北京印刷学院研究生学位论文撰写规范/"


def git(*args: str) -> subprocess.CompletedProcess:
    return subprocess.run(["git", *args], cwd=ROOT, capture_output=True, text=True)


def test_no_reference_material_and_no_office_file_is_tracked():
    tracked = [p for p in git("ls-files", "-z").stdout.split("\0") if p]
    forbidden = [p for p in tracked
                 if p.startswith((REFERENCE_DIR, "trial/")) or p.lower().endswith((".docx", ".doc", ".pdf"))]
    assert forbidden == []


@pytest.mark.parametrize("path", [
    REFERENCE_DIR + "研究生学位论文撰写规范.pdf",
    REFERENCE_DIR,
    "trial/draft.docx",
    "我的初稿.docx",
    "我的初稿.doc",
    "我的初稿.pdf",
    "examples/bigc-sample/out/thesis.docx",
    "examples/bigc-sample/thesis.docx",  # an Office or PDF file anywhere is ignored, not only at the top
    "tests/fixtures/draft.docx",
    "docs/参考/规范.pdf",
    "tests/fixtures/old.doc",
])
def test_gitignore_excludes_the_private_material(path):
    assert git("check-ignore", "-q", path).returncode == 0, path
