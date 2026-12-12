import importlib.util
import zipfile
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
DEMO = ROOT / "examples" / "demo"
DOCX = DEMO / "示例初稿.docx"


@pytest.fixture(scope="module")
def make_demo():
    spec = importlib.util.spec_from_file_location("make_demo", DEMO / "make_demo.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module.make_demo


def parts(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as z:
        return {name: z.read(name) for name in z.namelist()}


def test_the_committed_demo_is_what_the_script_generates(make_demo, tmp_path):
    fresh = make_demo(tmp_path / "fresh.docx")
    committed, generated = parts(DOCX), parts(fresh)
    assert committed.keys() == generated.keys()
    for name in committed:  # the content of every part, not the zip timestamps
        assert committed[name] == generated[name], name
    assert DOCX.read_bytes() == fresh.read_bytes()  # the script also fixes the timestamps, so even the bytes agree


def test_the_script_gives_the_same_bytes_twice(make_demo, tmp_path):
    assert make_demo(tmp_path / "a.docx").read_bytes() == make_demo(tmp_path / "b.docx").read_bytes()


def test_the_demo_has_no_private_content():
    names = " ".join(parts(DOCX))
    text = b" ".join(parts(DOCX)[n] for n in parts(DOCX) if n.endswith(".xml")).decode("utf-8")
    assert "python-docx" in text  # the author field is the library's default, no person
    for word in ("/Users/", "wyr", "温耀然", "Flechazo", "@"):
        assert word not in text.replace("schemas.openxmlformats.org", ""), word
    assert "customXml" in names


def test_the_demo_goes_through_format_as_the_readme_says(tmp_path, capsys):
    """README 「试一试」: one uncertain block, then 6 errors (the sample's own declaration page is kept). The number of warnings depends on the fonts of the machine."""
    import json
    import shutil

    from paiban_gou.cli import main

    source = tmp_path / "示例初稿.docx"
    shutil.copy(DOCX, source)
    shipped = str(ROOT / "schools" / "bigc" / "master" / "profile.yaml")  # the conftest swaps "bigc" for a copy with a fake declaration
    assert main(["format", str(source), "--school", shipped]) == 4  # the one uncertain block is built as guessed
    out, err = capsys.readouterr()
    assert "实验设置" in out and "[guess]" in err
    structure = tmp_path / "示例初稿_排版过程" / "示例初稿_排版.structure.json"
    data = json.loads(structure.read_text(encoding="utf-8"))
    assert len(data["blocks"]) == 56
    uncertain = [b for b in data["blocks"] if b["confidence"] < 0.8]
    assert [b["text"] for b in uncertain] == ["实验设置"]
    uncertain[0].update(role="heading_3", confirmed=True)
    structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")

    assert main(["format", str(source), "--school", shipped]) == 4  # built, and check found errors
    report = (tmp_path / "示例初稿_排版过程" / "示例初稿_排版.check.md").read_text(encoding="utf-8")
    assert "## 错误（6）" in report  # the content problems the sample has on purpose
    assert "声明页还留着占位文字" not in report  # the sample's own declaration page is kept as it is
    assert (tmp_path / "示例初稿_排版.docx").is_file()
    assert DOCX.is_file() and source.read_bytes() == DOCX.read_bytes()  # the input is untouched
