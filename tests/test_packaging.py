import shutil
import subprocess
import sys
import zipfile

import pytest

pytestmark = pytest.mark.skipif(shutil.which("uv") is None, reason="uv builds the wheel")
_NETWORK = ("failed to fetch", "dns error", "error sending request", "connection", "timed out", "network", "offline")


def run_uv(*args, **kwargs):
    """Run uv. Building and installing download packages: without a network the test is skipped with that reason
    (and uv's last line), any other failure fails the test with uv's whole message."""
    done = subprocess.run(["uv", *args], capture_output=True, text=True, **kwargs)
    if done.returncode != 0:
        if any(word in done.stderr.lower() for word in _NETWORK):
            pytest.skip(f"uv could not reach the package index (no network?): {done.stderr.strip().splitlines()[-1]}")
        pytest.fail(f"uv {' '.join(args)} failed:\n{done.stderr}")
    return done


@pytest.fixture(scope="module")
def wheel(tmp_path_factory, root):
    out = tmp_path_factory.mktemp("wheel")
    run_uv("build", "--wheel", "--out-dir", str(out), cwd=root)
    return next(out.glob("*.whl"))


def test_the_wheel_carries_the_school_files_and_the_metadata(wheel):
    with zipfile.ZipFile(wheel) as z:
        names = z.namelist()
        meta = z.read(next(n for n in names if n.endswith(".dist-info/METADATA"))).decode("utf-8")
    assert "paiban_gou/schools/bigc/master/profile.yaml" in names
    assert "paiban_gou/schools/bigc/master/declaration.example.yaml" in names
    assert "paiban_gou/schools/bigc/phd/profile.yaml" in names
    assert "paiban_gou/schools/bigc/phd/declaration.example.yaml" in names
    assert "paiban_gou/check/runner.py" in names
    assert "paiban_gou/build/from_docx.py" in names  # a .gitignore line such as "build/" would silently drop this package
    assert not any(n.startswith(("trial", "北京印刷学院")) or n.endswith((".docx", ".pdf")) for n in names)
    assert "License-Expression: MIT" in meta
    assert "Flechazo-ran" in meta
    assert "Requires-Python: >=3.10" in meta


def test_an_installed_wheel_checks_a_document(wheel, tmp_path, built_sample, fake_school_profile):
    docx_path = built_sample[0] / "thesis.docx"
    venv = tmp_path / "venv"
    run_uv("venv", "--python", sys.executable, str(venv))
    bin_dir = venv / ("Scripts" if sys.platform == "win32" else "bin")
    run_uv("pip", "install", "--python", str(bin_dir / "python"), str(wheel))
    done = subprocess.run([str(bin_dir / "paiban-gou"), "check", str(docx_path), "--school", str(fake_school_profile)],
                          capture_output=True, text=True)
    assert done.returncode == 0, done.stdout + done.stderr
    assert "## 错误（0）" in done.stdout


def test_the_skill_zip_holds_only_what_runs_and_runs(root, tmp_path):
    out = tmp_path / "paiban-gou.zip"
    done = subprocess.run([sys.executable, str(root / "scripts" / "build_skill_zip.py"), "-o", str(out)],
                          capture_output=True, text=True)
    assert done.returncode == 0, done.stderr
    with zipfile.ZipFile(out) as z:
        names = z.namelist()
        z.extractall(tmp_path)
    assert all(n.startswith("paiban-gou/") for n in names)
    inside = {n.split("/", 1)[1] for n in names}
    for needed in ("SKILL.md", "agents/openai.yaml", "pyproject.toml", "uv.lock", "README.md", "LICENSE",
                   "src/paiban_gou/cli.py", "schools/wust/master/profile.yaml"):
        assert needed in inside, needed
    assert not [n for n in inside if n.startswith(("tests/", "docs/", "scripts/", "examples/", "assets/", "ci/", "."))]
    assert not [n for n in inside if "__pycache__" in n or n.endswith((".pyc", ".docx", ".pdf"))]
    assert out.stat().st_size < 1_000_000
    version = run_uv("run", "--no-dev", "--project", str(tmp_path / "paiban-gou"), "paiban-gou", "--version", cwd=tmp_path)
    from paiban_gou import __version__

    assert __version__ in version.stdout
