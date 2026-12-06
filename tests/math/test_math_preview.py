"""The preview script must produce a docx that python-docx can reopen."""

import importlib.util
import subprocess
import sys
import zipfile
from pathlib import Path

import yaml
from docx import Document
from lxml import etree

from thesis_format.math.omml import M_NS, W_NS

ROOT = Path(__file__).resolve().parents[2]
SCRIPT = ROOT / "scripts" / "math_preview.py"
NS = {"m": M_NS, "w": W_NS}
RED_RUNS = "//w:r[w:rPr/w:color/@w:val='C00000']"


def _load_cases():
    return yaml.safe_load((ROOT / "tests" / "math" / "cases.yaml").read_text(encoding="utf-8"))


def _body(path):
    with zipfile.ZipFile(path) as archive:
        return etree.fromstring(archive.read("word/document.xml"))


def _text(body):
    return "".join(body.xpath("//w:t/text()", namespaces=NS))


def test_preview_docx_reopens_and_holds_every_formula(tmp_path):
    out = tmp_path / "math_preview.docx"
    result = subprocess.run(
        [sys.executable, str(SCRIPT), "-o", str(out)], capture_output=True, text=True
    )
    assert result.returncode == 0, result.stdout + result.stderr
    assert "0 unexpected" in result.stdout

    Document(str(out))  # must not raise

    cases = _load_cases()
    ok_count = sum(1 for c in cases if c["expect"] == "ok")
    unsupported_count = sum(1 for c in cases if c["expect"] == "unsupported")
    body = _body(out)
    assert len(body.xpath("//w:p/m:oMathPara/m:oMath", namespaces=NS)) == ok_count
    # Every expected-unsupported case shows exactly one red paragraph, and nothing
    # reports an unexpected result.
    assert len(body.xpath(RED_RUNS, namespaces=NS)) == unsupported_count
    text = _text(body)
    assert "转换失败" not in text
    assert "转换成功了" not in text


def test_unexpected_results_are_reported_in_red(tmp_path):
    spec = importlib.util.spec_from_file_location("math_preview", SCRIPT)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    cases = [
        {"id": "ok_but_fails", "note": "n", "latex": r"\foo x", "expect": "ok"},
        {"id": "unsupported_but_works", "note": "n", "latex": "x", "expect": "unsupported"},
    ]
    out = tmp_path / "unexpected.docx"
    stats = module.build_preview(cases, out)
    assert stats == {"ok": 0, "unsupported": 0, "unexpected": 2}

    body = _body(out)
    text = _text(body)
    assert "转换失败" in text
    assert "转换成功了" in text
    assert len(body.xpath(RED_RUNS, namespaces=NS)) == 2
    Document(str(out))
