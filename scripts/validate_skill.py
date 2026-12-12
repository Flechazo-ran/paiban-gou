#!/usr/bin/env python3
"""Check that the repository is installable as a skill. Standard library only, so CI needs no `uv sync`.

Run from anywhere: python3 scripts/validate_skill.py
"""

from __future__ import annotations

import ast
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
ERRORS: list[str] = []

SKILL_NAME = "paiban-gou"
REPO_URL = "https://github.com/Flechazo-ran/paiban-gou"
ZIP_URL = f"{REPO_URL}/releases/latest/download/paiban-gou.zip"
INSTALL_PROMPT = f"请下载 {ZIP_URL} ，解压后把里面的 paiban-gou 文件夹安装为本地 Skill。"
# the SKILL.md is read in full on every run, so it stays short: it fits today's content with room for about 2x
SKILL_MAX_LINES = 300
SKILL_MAX_CHARACTERS = 12_000

# The first-run steps of SKILL.md (an agent that only downloaded the repository has no installed command). Each tuple is
# (step, text that must be in SKILL.md). README.md has to give the same commands, see README_MARKERS.
BOOTSTRAP_STEPS = (
    ("1. check that commands can be run, else stop", "这个 skill 需要能在你电脑上运行命令的助手"),
    ("2. locate the skill directory", "这份 `SKILL.md` 所在的文件夹"),
    ("3. run with uv", "uv run --no-dev --project <skill目录> paiban-gou"),
    ("3. install uv when missing", "https://astral.sh/uv/install.sh"),
    ("3. pip fallback", "python -m pip install <skill目录>"),
    ("4. check the version first", "paiban-gou --version"),
)
README_MARKERS = (
    ("uv run", "uv run --no-dev --project"),
    ("uv install", "https://astral.sh/uv/install.sh"),
    ("pip fallback", "python -m pip install"),
    ("version check", "paiban-gou --version"),
)


def fail(message: str) -> None:
    ERRORS.append(message)


def read(relative: str) -> str | None:
    path = ROOT / relative
    if not path.is_file():
        fail(f"missing required file: {relative}")
        return None
    return path.read_text(encoding="utf-8")


def check_layout() -> None:
    for relative in ("SKILL.md", "agents/openai.yaml", "README.md", "LICENSE", "pyproject.toml"):
        if not (ROOT / relative).is_file():
            fail(f"missing required file: {relative}")
    if (ROOT / "skill").exists():
        fail("the skill/ directory must not exist, SKILL.md lives in the repository root")


def check_skill(skill: str) -> None:
    match = re.match(r"^---\n(.*?)\n---\n", skill, re.DOTALL)
    if not match:
        fail("SKILL.md has no valid frontmatter (--- fences)")
        return
    front = match.group(1)
    keys = re.findall(r"^([A-Za-z0-9_-]+):", front, re.MULTILINE)
    if keys != ["name", "description"]:
        fail(f"SKILL.md frontmatter keys must be name, description; got {keys}")
    name = re.search(r"^name:\s*(.+)$", front, re.MULTILINE)
    description = re.search(r"^description:\s*(.+)$", front, re.MULTILINE)
    if not name or name.group(1).strip() != SKILL_NAME:
        fail(f"SKILL.md name must be {SKILL_NAME}")
    text = description.group(1).strip() if description else ""
    if not text or len(text) > 1024 or "<" in text or ">" in text:
        fail("SKILL.md description is empty, longer than 1024 characters, or has angle brackets")

    lines = len(skill.splitlines())
    if lines > SKILL_MAX_LINES:
        fail(f"SKILL.md has {lines} lines, the limit is {SKILL_MAX_LINES}")
    if len(skill) > SKILL_MAX_CHARACTERS:
        fail(f"SKILL.md has {len(skill)} characters, the limit is {SKILL_MAX_CHARACTERS}")

    for step, needle in BOOTSTRAP_STEPS:
        if needle not in skill:
            fail(f"SKILL.md first-run step missing ({step}): {needle}")
    if REPO_URL not in skill:
        fail(f"SKILL.md does not mention {REPO_URL}")


def check_openai_yaml(text: str) -> None:
    if not re.search(r'^\s*display_name:\s*"?排版狗"?\s*$', text, re.MULTILINE):
        fail("agents/openai.yaml display_name must be 排版狗")
    if not re.search(r"^\s*short_description:\s*\S", text, re.MULTILINE):
        fail("agents/openai.yaml has no short_description")
    prompt = re.search(r"^\s*default_prompt:\s*(.+)$", text, re.MULTILINE)
    if not prompt or f"${SKILL_NAME}" not in prompt.group(1):
        fail(f"agents/openai.yaml default_prompt must mention ${SKILL_NAME}")


def check_readme(readme: str) -> None:
    for name in ("README.md", "README_EN.md"):
        text = readme if name == "README.md" else read(name)
        if text is None:
            continue
        if INSTALL_PROMPT not in text:
            fail(f"{name} does not contain the install prompt: {INSTALL_PROMPT}")
        if name == "README.md":
            for step, needle in README_MARKERS:
                if needle not in text:
                    fail(f"README.md is out of step with SKILL.md ({step}): {needle}")
    stale = re.findall(r"github\.com/[\w.-]+/" + "thesis" + "-format", readme)
    if stale:
        fail(f"README.md still points at the old repository name: {stale}")


def source_roles() -> list[str] | None:
    """The roles of structure.json, read from the ``Role = Literal[...]`` of the source (no import: needs pydantic)."""
    path = ROOT / "src" / "paiban_gou" / "structure.py"
    if not path.is_file():  # a copy of a few files only (the tests of this script)
        return None
    for node in ast.parse(path.read_text(encoding="utf-8")).body:
        if isinstance(node, ast.Assign) and any(getattr(t, "id", "") == "Role" for t in node.targets):
            return [c.value for c in ast.walk(node.value) if isinstance(c, ast.Constant) and isinstance(c.value, str)]
    fail("src/paiban_gou/structure.py has no Role = Literal[...]")
    return None


def check_roles(skill: str, readme: str) -> None:
    """SKILL.md lists exactly the roles a block can have (the first column of its role table); README.md names them all."""
    roles = source_roles()
    if roles is None:
        return
    rows = [line.split("|")[1] for line in skill.splitlines() if re.match(r"\| `[a-z_0-9]+`", line)]
    listed = [name for row in rows for name in re.findall(r"`([a-z_0-9]+)`", row)]
    if sorted(listed) != sorted(roles):
        missing, extra = sorted(set(roles) - set(listed)), sorted(set(listed) - set(roles))
        fail(f"the role table of SKILL.md differs from ROLES in structure.py: missing {missing}, not roles {extra}")
    lost = [role for role in roles if f"`{role}`" not in readme]
    if lost:
        fail(f"README.md does not name these roles of structure.json: {lost}")


#: what the zip a user downloads must hold, and folders it must leave out (scripts/build_skill_zip.py)
ZIP_NEEDS = ("SKILL.md", "agents/openai.yaml", "pyproject.toml", "uv.lock", "README.md", "LICENSE",
             "src/paiban_gou/cli.py", "schools/bigc/master/profile.yaml")
ZIP_LEAVES_OUT = ("tests/", "docs/", "ci/", "scripts/", "examples/", "assets/", ".github/")


def check_zip() -> None:
    if not (ROOT / "scripts" / "build_skill_zip.py").is_file():  # a copy of a few files only (the tests of this script)
        return
    sys.path.insert(0, str(ROOT / "scripts"))
    from build_skill_zip import ROOT as ZIP_ROOT, files

    names = [p.relative_to(ZIP_ROOT).as_posix() for p in files()]
    for needed in ZIP_NEEDS:
        if needed not in names:
            fail(f"the skill zip lacks {needed}")
    extra = sorted({n for n in names if n.startswith(ZIP_LEAVES_OUT)})
    if extra:
        fail(f"the skill zip holds files a user does not need: {extra[:5]}")


def check_project_urls() -> None:
    pyproject = read("pyproject.toml")
    if pyproject is None:
        return
    if not re.search(r'^name = "paiban-gou"$', pyproject, re.MULTILINE):
        fail('pyproject.toml project name must be "paiban-gou"')
    if f'Repository = "{REPO_URL}"' not in pyproject:
        fail(f"pyproject.toml Repository URL must be {REPO_URL}")


def main() -> int:
    check_layout()
    skill, agent, readme = read("SKILL.md"), read("agents/openai.yaml"), read("README.md")
    if skill is not None:
        check_skill(skill)
    if agent is not None:
        check_openai_yaml(agent)
    if readme is not None:
        check_readme(readme)
    if skill is not None and readme is not None:
        check_roles(skill, readme)
    check_project_urls()
    check_zip()
    if ERRORS:
        for error in ERRORS:
            print(f"ERROR: {error}")
        return 1
    print(f"{SKILL_NAME} skill validation passed")
    return 0


if __name__ == "__main__":
    sys.exit(main())
