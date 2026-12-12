import re
from pathlib import Path

from paiban_gou.cli import build_parser

ROOT = Path(__file__).resolve().parents[1]
README = (ROOT / "README.md").read_text(encoding="utf-8")


def test_readme_has_the_sections_and_the_english_summary():
    for heading in ("## 你只需要做三件事", "## 安装口令", "## 你遇到的问题 → 排版狗怎么帮", "## 试一试", "## 两种输入",
                    "## 命令", "## 支持的学校", "## 支持哪些 AI 助手", "## 它不会做的事", "### 已知限制",
                    "## 封面和声明页", "## 项目结构", "## 版本记录", "## 参与建设", "## 开源协议"):
        assert heading in README, heading
    for needle in ("还在为学位论文排版熬夜？", "做论文狗可以，做排版狗不行。", "Star", "assets/logo.png", "README_EN.md"):
        assert needle in README, needle
    assert "不能代替 Word 和 WPS 的人工验收" in README
    assert "没有在 Word 里验证过" in README
    assert "未实测" not in README and "待实测" not in README  # the five assistants were tested on 2026-12-11 (v0.2.4)
    assert README.count("已实测（2026-12-11，v0.2.4）") == 5
    assert "DeepSeek Harness" in README and "~/.dsh/skills/paiban-gou" in README and "~/.agents/skills/paiban-gou" in README
    # ~/.agents/skills is where Doubao installed it (2026-12-11), not Codex
    assert all(line.startswith("| 豆包") for line in README.splitlines() if "~/.agents" in line) and "~/.codex/skills" in README
    assert "交给我，汪" in README and "换一种方式下载这个 zip" in README


def test_readme_links_point_at_files_that_exist():
    prose = re.sub(r"`[^`]*`", "", re.sub(r"```.*?```", "", README, flags=re.S))  # code samples are no links
    links = [m for m in re.findall(r"\]\(([^)]+)\)", prose) if not m.startswith(("http", "#"))]
    assert {"SKILL.md", "CONTRIBUTING.md", "LICENSE", "CHANGELOG.md", "examples/demo/示例初稿.docx"} <= set(links)
    for link in links:
        assert (ROOT / link).exists(), link


def test_every_command_in_the_readme_exists():
    parser_commands = set(build_parser()._subparsers._group_actions[0].choices)
    used = set(re.findall(r"paiban-gou ([a-z][a-z-]*[a-z])", README))
    assert {"analyze", "build", "check", "format"} <= used <= parser_commands
    for flag in ("--partial", "--lists", "--structure", "--school"):
        assert flag in README, flag


def test_contributing_says_how_to_add_a_school_and_what_not_to_commit():
    text = (ROOT / "CONTRIBUTING.md").read_text(encoding="utf-8")
    for needle in ("schools/bigc/master/", "schools/<学校id>/<学位>/", "declaration.example.yaml", "uv run pytest", "Conventional Commits", "不要提交", ".docx"):
        assert needle in text, needle


def test_license_and_metadata_agree():
    license_text = (ROOT / "LICENSE").read_text(encoding="utf-8")
    assert license_text.startswith("MIT License") and "Copyright (c) 2026 Flechazo-ran" in license_text


def test_the_install_prompt_is_the_same_everywhere():
    prompt = "请下载 https://github.com/Flechazo-ran/paiban-gou/releases/latest/download/paiban-gou.zip ，解压后把里面的 paiban-gou 文件夹安装为本地 Skill。"
    assert prompt in README
    assert prompt in (ROOT / "README_EN.md").read_text(encoding="utf-8")


def test_the_english_readme_and_changelog():
    english = (ROOT / "README_EN.md").read_text(encoding="utf-8")
    for needle in ("--school bigc", "CONTRIBUTING.md", "CHANGELOG.md", "assets/logo.png", "tested (2026-12-11, v0.2.4)", "DeepSeek Harness"):
        assert needle in english, needle
    changelog = (ROOT / "CHANGELOG.md").read_text(encoding="utf-8")
    assert "## v0.1.0（2026-12-07）" in changelog and ("原名 " + "thesis" + "-format") in changelog


def test_the_markdown_links_of_every_readme_point_at_files_that_exist():
    for name in ("README_EN.md", "CHANGELOG.md", "CONTRIBUTING.md"):
        text = re.sub(r"`[^`]*`", "", re.sub(r"```.*?```", "", (ROOT / name).read_text(encoding="utf-8"), flags=re.S))
        for link in re.findall(r"\]\(([^)#]+)(?:#[^)]*)?\)", text):
            if not link.startswith("http"):
                assert (ROOT / link).exists(), (name, link)
