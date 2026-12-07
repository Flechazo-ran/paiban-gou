import re
from pathlib import Path

from thesis_format.cli import build_parser

ROOT = Path(__file__).resolve().parents[1]
README = (ROOT / "README.md").read_text(encoding="utf-8")


def test_readme_has_the_sections_and_the_english_summary():
    for heading in ("## 功能", "## 安装", "## 快速上手", "## 命令", "## 贡献新学校", "## 已知限制", "## English"):
        assert heading in README, heading
    assert "不能代替 Word 和 WPS 的人工验收" in README
    assert "没有在 Word 里验证过" in README
    assert "未实测" in README  # the Codex part


def test_readme_links_point_at_files_that_exist():
    prose = re.sub(r"`[^`]*`", "", re.sub(r"```.*?```", "", README, flags=re.S))  # code samples are no links
    links = [m for m in re.findall(r"\]\(([^)]+)\)", prose) if not m.startswith(("http", "#"))]
    assert {"skill/SKILL.md", "CONTRIBUTING.md", "LICENSE"} <= set(links)
    for link in links:
        assert (ROOT / link).exists(), link


def test_every_command_in_the_readme_exists():
    parser_commands = set(build_parser()._subparsers._group_actions[0].choices)
    used = set(re.findall(r"thesis-format ([a-z]+)", README))
    assert {"analyze", "build", "check", "format"} <= used <= parser_commands
    for flag in ("--partial", "--lists", "--structure", "--school"):
        assert flag in README, flag


def test_contributing_says_how_to_add_a_school_and_what_not_to_commit():
    text = (ROOT / "CONTRIBUTING.md").read_text(encoding="utf-8")
    for needle in ("schools/bigc/", "declaration.example.yaml", "uv run pytest", "Conventional Commits", "不要提交", ".docx"):
        assert needle in text, needle


def test_license_and_metadata_agree():
    license_text = (ROOT / "LICENSE").read_text(encoding="utf-8")
    assert license_text.startswith("MIT License") and "Copyright (c) 2026 Flechazo-ran" in license_text
