import importlib.util
import io
import zipfile
from pathlib import Path

import pytest

SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "fetch_xsd.py"
WML = '<xsd:schema xmlns:xsd="http://www.w3.org/2001/XMLSchema">\n  <xsd:import namespace="http://www.w3.org/XML/1998/namespace"/>\n</xsd:schema>'


def load():
    spec = importlib.util.spec_from_file_location("fetch_xsd", SCRIPT)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def archive(module, names, nested="sub/folder/") -> bytes:
    inner = io.BytesIO()
    with zipfile.ZipFile(inner, "w") as z:
        for name in names:
            z.writestr(f"schemas/{name}", WML if name == "wml.xsd" else "<xsd:schema xmlns:xsd='http://www.w3.org/2001/XMLSchema'/>")
    outer = io.BytesIO()
    with zipfile.ZipFile(outer, "w") as z:
        z.writestr(f"{nested}{module.INNER}", inner.getvalue())
    return outer.getvalue()


def run(monkeypatch, module, data, target):
    import hashlib

    monkeypatch.setattr(module, "download", lambda url, tries=3: data)
    monkeypatch.setattr(module, "SHA256", hashlib.sha256(data).hexdigest())
    return module.main(["fetch_xsd.py", str(target)])


def test_the_members_are_found_by_name_and_the_xml_import_is_patched(monkeypatch, tmp_path):
    module = load()
    assert run(monkeypatch, module, archive(module, module.REQUIRED), tmp_path / "xsd") == 0
    assert sorted(p.name for p in (tmp_path / "xsd").iterdir()) == sorted([*module.REQUIRED, "xml.xsd"])
    assert 'schemaLocation="xml.xsd"' in (tmp_path / "xsd" / "wml.xsd").read_text(encoding="utf-8")


def test_a_download_without_a_required_schema_is_refused(monkeypatch, tmp_path, capsys):
    module = load()
    assert run(monkeypatch, module, archive(module, module.REQUIRED[:-1]), tmp_path / "xsd") == 1
    assert "dml-main.xsd" in capsys.readouterr().err


def test_a_changed_download_is_refused(monkeypatch, tmp_path, capsys):
    module = load()
    monkeypatch.setattr(module, "download", lambda url, tries=3: b"not the pinned file")
    assert module.main(["fetch_xsd.py", str(tmp_path / "xsd")]) == 1
    assert "SHA-256" in capsys.readouterr().err
