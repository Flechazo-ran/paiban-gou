import atexit
import importlib.util
import re
import shutil
import tempfile
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]

#: The repository ships the declaration page without the school's wording (the shipped file holds placeholders).
#: Tests that need a complete declaration page use a copy of the school folder with this made-up text instead.
FAKE_DECLARATION_TEXT = "这是一段测试用的声明文字"
_DECLARATION_PLACEHOLDER = re.compile(r"【请从学校模板复制[^】]*见 README】")


def copy_school_with_fake_declaration(src: Path, dest: Path) -> Path:
    """Copy the school folder ``src`` to ``dest`` and put made-up text where the declaration file has placeholders.
    Returns the path of the copied ``profile.yaml``."""
    shutil.copytree(src, dest)
    for path in dest.glob("declaration*.yaml"):
        text = path.read_text(encoding="utf-8")
        path.write_text(_DECLARATION_PLACEHOLDER.sub(FAKE_DECLARATION_TEXT, text), encoding="utf-8")
    return dest / "profile.yaml"


def _fake_schools() -> Path:
    folder = Path(tempfile.mkdtemp(prefix="paiban-gou-schools-"))
    atexit.register(shutil.rmtree, folder, ignore_errors=True)
    for school in sorted((ROOT / "schools").glob("*/*/profile.yaml")):
        copy_school_with_fake_declaration(school.parent, folder / school.parent.parent.name / school.parent.name)
    return folder


# ``load_profile("bigc")`` (also at import time of the test modules) reads this copy, not the shipped folder
import paiban_gou.profile as _profile  # noqa: E402

FAKE_SCHOOLS = _fake_schools()
_profile.schools_dir = lambda: FAKE_SCHOOLS


@pytest.fixture(scope="session")
def fake_school_profile() -> Path:
    """The ``profile.yaml`` of ``bigc`` with made-up declaration text (a path usable as ``--school``)."""
    return FAKE_SCHOOLS / "bigc" / "master" / "profile.yaml"


@pytest.fixture(scope="session")
def root() -> Path:
    return ROOT


def _load_make_images():
    path = ROOT / "examples" / "bigc-sample" / "make_images.py"
    spec = importlib.util.spec_from_file_location("make_images", path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


@pytest.fixture()
def fake_unsupported_math(monkeypatch):
    """Make ``\\unsupportedcmd`` fail like an unsupported LaTeX command, whatever P1 supports."""
    from paiban_gou.layout import equations

    real = equations.latex_to_omml

    class Unsupported(equations.UnsupportedMath):
        def __init__(self, latex, node):  # bypass P1's constructor signature (node, latex, detail)
            Exception.__init__(self, f"unsupported {node}")
            self.latex, self.node = latex, node

    def fake(latex, display=True):
        if "unsupportedcmd" in latex:
            raise Unsupported(latex, "unsupportedcmd")
        return real(latex, display=display)

    monkeypatch.setattr(equations, "latex_to_omml", fake)


FRONT = """---
abstract: 摘要内容。
keywords: 甲；乙
abstract_en: Abstract text.
keywords_en: a; b
---
"""


@pytest.fixture()
def md_file(tmp_path):
    """``md_file(body)`` writes ``t.md`` (6 lines of front matter, a blank line, then ``body``)."""

    def make(body: str, front: str = FRONT, name: str = "t.md") -> Path:
        path = tmp_path / name
        path.write_text(front + "\n" + body, encoding="utf-8")
        return path

    return make


@pytest.fixture()
def build_md(tmp_path):
    """``build_md(path)`` runs analyze and build; returns ``(docx path, BuildResult)``."""
    from paiban_gou.analyze.markdown_analyzer import analyze_markdown
    from paiban_gou.build.from_markdown import build_from_markdown
    from paiban_gou.profile import load_profile

    def run(path: Path):
        analyze_markdown(path, tmp_path / "s.json")
        result = build_from_markdown(tmp_path / "s.json", load_profile("bigc"), tmp_path / "o.docx")
        return tmp_path / "o.docx", result

    return run


@pytest.fixture(scope="session")
def write_png():
    return _load_make_images().write_png


@pytest.fixture(scope="session")
def make_figures():
    """Callable ``make_figures(dir)`` that writes the sample figures into ``dir``."""
    return _load_make_images().main


@pytest.fixture(scope="session")
def built_sample(tmp_path_factory, root):
    """The sample thesis analyzed and built once per test session."""
    import shutil

    from paiban_gou.analyze.markdown_analyzer import analyze_markdown
    from paiban_gou.build.from_markdown import build_from_markdown
    from paiban_gou.profile import load_profile

    work = tmp_path_factory.mktemp("sample")
    shutil.copy(root / "examples/bigc-sample/thesis.md", work / "thesis.md")
    _load_make_images().main(work / "figures")
    analyze_markdown(work / "thesis.md", work / "structure.json")
    profile = load_profile("bigc")
    result = build_from_markdown(work / "structure.json", profile, work / "thesis.docx")
    return work, profile, result


@pytest.fixture(autouse=True)
def no_real_font_probe(monkeypatch):
    """``check`` asks the machine which fonts it has (system_profiler takes seconds); tests never do that."""
    monkeypatch.setattr("paiban_gou.check.runner.installed_fonts", lambda: "SimSun SimHei")


@pytest.fixture(scope="session")
def school_with_fake_declaration():
    """``school_with_fake_declaration(src, dest)``: see ``copy_school_with_fake_declaration``."""
    return copy_school_with_fake_declaration
