import re
from pathlib import Path

import yaml

from paiban_gou.cli import build_parser

ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT  # SKILL.md and agents/openai.yaml sit in the repository root, so the repository itself is the skill


def read_skill() -> tuple[dict, str]:
    text = (SKILL / "SKILL.md").read_text(encoding="utf-8")
    _, front, body = text.split("---\n", 2)
    return yaml.safe_load(front), body


def test_frontmatter_is_valid_for_claude_code_and_codex():
    meta, _ = read_skill()
    assert set(meta) == {"name", "description"}
    assert re.fullmatch(r"[a-z0-9]+(-[a-z0-9]+)*", meta["name"]) and len(meta["name"]) <= 64
    assert meta["name"] == "paiban-gou"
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
    commands = set(re.findall(r"paiban-gou ([a-z][a-z-]*[a-z])", body))
    available = set(build_parser()._subparsers._group_actions[0].choices)
    assert {"analyze", "build", "check", "format", "schools", "continue-tables"} <= commands
    assert commands <= available, commands - available
    for flag in ("--partial", "--structure", "--school"):
        assert flag in body, flag


def test_the_workflow_steps_and_where_to_install_are_there():
    _, body = read_skill()
    for needle in ("修订", "批注", "低置信度", "--partial", "更新域", "续表", "红字", "需人工核对",
                   "~/.claude/skills/paiban-gou", "~/.codex/skills/paiban-gou"):
        assert needle in body, needle


def test_the_skill_is_not_copied_into_the_users_folder_and_the_steps_share_one_folder():
    _, body = read_skill()
    for needle in ("不要把 skill 复制到用户的文件夹里运行", "UV_PROJECT_ENVIRONMENT", "系统临时目录", "rm -r"):
        assert needle in body, needle
    # step by step the files go where `format` puts them
    assert "analyze 论文.docx -o 论文_排版过程/论文_排版.structure.json" in body
    assert "-o 论文_排版过程/论文_排版.check.md" in body and "不要另外复制检查报告或输出文件" in body
    assert "右键" in body and body.index("右键") < body.index("按 F9")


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


def test_the_skill_is_in_the_root_and_the_old_directory_is_gone():
    assert (ROOT / "SKILL.md").is_file() and (ROOT / "agents" / "openai.yaml").is_file()
    assert not (ROOT / "skill").exists()


def test_the_first_run_steps_are_in_the_skill_and_in_order():
    """An agent that only downloaded the repository has no installed command, so the skill starts by bootstrapping."""
    _, body = read_skill()
    steps = ["确认你能在用户的电脑上执行命令", "这份 `SKILL.md` 所在的文件夹", "uv run --no-dev --project <skill目录> paiban-gou",
             "https://astral.sh/uv/install.sh", "python -m pip install <skill目录>", "paiban-gou --version"]
    positions = [body.find(s) for s in steps]
    assert -1 not in positions, [s for s, p in zip(steps, positions) if p == -1]
    assert positions == sorted(positions)
    assert "这个 skill 需要能在你电脑上运行命令的助手" in body
    # the bootstrap comes before the workflow
    assert positions[-1] < body.index("## 流程")
    # --project keeps the working directory; --directory would break the relative paths of the user's files
    assert "--directory" in body and "不变" in body


def test_the_readme_gives_the_same_first_run_commands_as_the_skill():
    _, body = read_skill()
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    for needle in ("uv run --no-dev --project", "https://astral.sh/uv/install.sh", "python -m pip install", "paiban-gou --version"):
        assert needle in body and needle in readme, needle


def test_the_codex_default_prompt_and_name():
    data = yaml.safe_load((ROOT / "agents" / "openai.yaml").read_text(encoding="utf-8"))
    assert data["interface"]["display_name"] == "排版狗"
    assert "$paiban-gou" in data["interface"]["default_prompt"]
    assert set(data["interface"]) == {"display_name", "short_description", "default_prompt"}  # no icon field is documented


def test_the_skill_does_not_list_the_schools_and_passes_the_users_words_on():
    """The list of schools lives in the profiles (paiban-gou schools); the skill must not grow with it."""
    _, body = read_skill()
    for key in ("bigc", "bigc-phd", "wust", "bigc/master", "bigc/phd", "wust/master"):
        assert not re.search(rf"(?<![\w-]){re.escape(key)}(?![\w-])", body), key
    assert '--school "<用户说的学校和学位>"' in body and "北京印刷学院专硕\"" not in body and "学校配置：" in body and "不自己挑学校配置" in body


def test_the_skill_says_low_confidence_blocks_are_built_and_listed():
    _, body = read_skill()
    assert "[guess]" in body and "猜错了怎么改" in body and "不再出现" in body


def test_the_skill_does_not_tell_to_check_the_output_with_the_drafts_structure():
    _, body = read_skill()
    for line in body.splitlines():
        if line.startswith("paiban-gou check"):
            assert "--structure" not in line, line
