import importlib.util
import shutil
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "validate_skill.py"
COPIED = ("SKILL.md", "README.md", "README_EN.md", "LICENSE", "pyproject.toml", "agents")


def run(root_dir: Path) -> subprocess.CompletedProcess:
    # the script locates the repository from its own path, so copy it next to the copied files
    scripts = root_dir / "scripts"
    scripts.mkdir(exist_ok=True)
    shutil.copy(SCRIPT, scripts / "validate_skill.py")
    return subprocess.run([sys.executable, "-I", str(scripts / "validate_skill.py")], capture_output=True, text=True)


@pytest.fixture
def tree(tmp_path):
    for name in COPIED:
        source = ROOT / name
        if source.is_dir():
            shutil.copytree(source, tmp_path / name)
        else:
            shutil.copy(source, tmp_path / name)
    return tmp_path


def test_the_repository_passes():
    done = subprocess.run([sys.executable, "-I", str(SCRIPT)], capture_output=True, text=True)
    assert done.returncode == 0, done.stdout + done.stderr
    assert "validation passed" in done.stdout


def test_a_copy_of_the_files_passes(tree):
    assert run(tree).returncode == 0


def test_the_script_uses_only_the_standard_library():
    spec = importlib.util.spec_from_file_location("validate_skill", SCRIPT)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    imported = {line.split()[1].split(".")[0] for line in SCRIPT.read_text(encoding="utf-8").splitlines()
                if line.startswith(("import ", "from "))}
    assert imported <= set(sys.stdlib_module_names) | {"__future__"}, imported


@pytest.mark.parametrize("edit, expected", [
    (lambda t: (t / "SKILL.md").unlink(), "missing required file: SKILL.md"),
    (lambda t: (t / "agents" / "openai.yaml").unlink(), "agents/openai.yaml"),
    (lambda t: (t / "SKILL.md").write_text((t / "SKILL.md").read_text(encoding="utf-8").replace("name: paiban-gou", "name: other"), encoding="utf-8"), "name must be paiban-gou"),
    (lambda t: (t / "SKILL.md").write_text((t / "SKILL.md").read_text(encoding="utf-8") + "\n" * 400, encoding="utf-8"), "lines, the limit"),
    (lambda t: (t / "SKILL.md").write_text((t / "SKILL.md").read_text(encoding="utf-8") + "字" * 12000, encoding="utf-8"), "characters, the limit"),
    (lambda t: (t / "SKILL.md").write_text((t / "SKILL.md").read_text(encoding="utf-8").replace("paiban-gou --version", "x"), encoding="utf-8"), "first-run step missing"),
    (lambda t: (t / "SKILL.md").write_text((t / "SKILL.md").read_text(encoding="utf-8").replace("astral.sh/uv/install.sh", "x"), encoding="utf-8"), "install uv when missing"),
    (lambda t: (t / "README.md").write_text((t / "README.md").read_text(encoding="utf-8").replace("安装为本地 Skill", "x"), encoding="utf-8"), "install prompt"),
    (lambda t: (t / "README_EN.md").write_text("x", encoding="utf-8"), "README_EN.md does not contain"),
    (lambda t: (t / "agents" / "openai.yaml").write_text((t / "agents" / "openai.yaml").read_text(encoding="utf-8").replace("$paiban-gou", "x"), encoding="utf-8"), "default_prompt"),
    (lambda t: (t / "skill").mkdir(), "skill/ directory must not exist"),
    (lambda t: (t / "pyproject.toml").write_text((t / "pyproject.toml").read_text(encoding="utf-8").replace("Flechazo-ran/paiban-gou", "Flechazo-ran/old"), encoding="utf-8"), "Repository URL"),
])
def test_each_problem_is_reported(tree, edit, expected):
    edit(tree)
    done = run(tree)
    assert done.returncode == 1
    assert expected in done.stdout, done.stdout


def _with_structure_source(tree: Path) -> None:
    (tree / "src" / "paiban_gou").mkdir(parents=True)
    shutil.copy(ROOT / "src" / "paiban_gou" / "structure.py", tree / "src" / "paiban_gou" / "structure.py")


def _replace(path: Path, old: str, new: str) -> None:
    text = path.read_text(encoding="utf-8")
    assert old in text
    path.write_text(text.replace(old, new, 1), encoding="utf-8")


def test_the_roles_of_the_skill_match_the_roles_of_the_program(tree):
    _with_structure_source(tree)
    assert run(tree).returncode == 0


@pytest.mark.parametrize("edit, expected", [
    # a role the program has, missing from the table of SKILL.md
    (lambda t: _replace(t / "SKILL.md", "| `equation` | 公式 |\n", ""), "missing ['equation']"),
    # a role the program does not have
    (lambda t: _replace(t / "SKILL.md", "| `body` |", "| `bodyy` |"), "not roles ['bodyy']"),
    # README.md has to name every role too
    (lambda t: _replace(t / "README.md", "`symbol_table`、", ""), "README.md does not name these roles"),
])
def test_a_role_list_out_of_step_with_the_program_is_reported(tree, edit, expected):
    _with_structure_source(tree)
    edit(tree)
    done = run(tree)
    assert done.returncode == 1 and expected in done.stdout, done.stdout
