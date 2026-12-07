import re
from pathlib import Path

import yaml

from thesis_format.cli import build_parser

SKILL = Path(__file__).resolve().parents[1] / "skill"
ROOT = SKILL.parent


def read_skill() -> tuple[dict, str]:
    text = (SKILL / "SKILL.md").read_text(encoding="utf-8")
    _, front, body = text.split("---\n", 2)
    return yaml.safe_load(front), body


def test_frontmatter_is_valid_for_claude_code_and_codex():
    meta, _ = read_skill()
    assert set(meta) == {"name", "description"}
    assert re.fullmatch(r"[a-z0-9]+(-[a-z0-9]+)*", meta["name"]) and len(meta["name"]) <= 64
    assert meta["name"] == "thesis-format"
    assert 0 < len(meta["description"]) <= 1024
    for trigger in ("论文", "docx", "排版", "检查", "北京印刷学院"):
        assert trigger in meta["description"], trigger


def test_the_skill_names_no_format_parameter():
    _, body = read_skill()
    assert not re.search(r"\d\s*(pt|磅|mm|cm|字符|倍行距)", body)
    for word in ("小四", "五号", "三号", "小三", "宋体", "黑体", "Times New Roman", "行距", "页边距"):
        assert word not in body, word


def test_the_hard_constraints_are_written_down():
    _, body = read_skill()
    for rule in ("不改原文件", "不手改 XML", "格式只以模板为准", "不替用户决定低置信度块的角色"):
        assert rule in body, rule


def test_every_command_the_skill_runs_exists():
    _, body = read_skill()
    commands = set(re.findall(r"thesis-format ([a-z]+)", body))
    available = set(build_parser()._subparsers._group_actions[0].choices)
    assert {"analyze", "build", "check", "format"} <= commands
    assert commands <= available, commands - available
    for flag in ("--partial", "--structure", "--school"):
        assert flag in body, flag


def test_the_workflow_steps_and_where_to_install_are_there():
    _, body = read_skill()
    for needle in ("修订", "批注", "低置信度", "--partial", "更新域", "续表", "红字", "需人工核对",
                   "~/.claude/skills/thesis-format", "~/.agents/skills", "AGENTS.md", "未实测"):
        assert needle in body, needle


def test_codex_metadata_file():
    data = yaml.safe_load((SKILL / "agents" / "openai.yaml").read_text(encoding="utf-8"))
    assert set(data) == {"interface", "policy"}
    assert data["policy"] == {"allow_implicit_invocation": True}
    assert data["interface"]["display_name"] and data["interface"]["short_description"]


def test_the_agent_is_told_to_pass_the_changes_of_build_on_to_the_user():
    _, body = read_skill()
    for needle in ("重新编号", ".renumber.txt", "合并单元格", "补了占位", "删除线", "必须转告用户"):
        assert needle in body, needle


def test_every_exit_code_is_explained_in_the_skill_and_the_readme():
    _, body = read_skill()
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    for text in (body, readme):
        for code in ("退出码 0", "退出码 1", "退出码 2", "退出码 3", "退出码 4"):
            assert code in text, code
