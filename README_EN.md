<p align="center">
  <a href="./README.md">简体中文</a> · <strong>English</strong>
</p>

<h1 align="center">paiban-gou (排版狗)</h1>

<p align="center"><strong>Be a thesis dog if you must. Don't be a formatting dog.</strong></p>

<p align="center">
  <a href="https://github.com/Flechazo-ran/paiban-gou/actions/workflows/ci.yml"><img src="https://github.com/Flechazo-ran/paiban-gou/actions/workflows/ci.yml/badge.svg" alt="CI"></a>
  <a href="./LICENSE"><img src="https://img.shields.io/badge/License-MIT-yellow.svg" alt="License: MIT"></a>
  <a href="https://github.com/Flechazo-ran/paiban-gou/stargazers"><img src="https://img.shields.io/github/stars/Flechazo-ran/paiban-gou?style=social" alt="GitHub Stars"></a>
</p>

Paiban-gou formats a Chinese degree thesis into a school-compliant Word (`.docx`) file, from Markdown or from a messy Word draft, and then checks the result. It is built for students who would rather hand the formatting to an AI agent. The input file is never modified. The layout comes from a deterministic program, so the output does not depend on which AI model drives it. The agent only identifies the structure and asks you to confirm the parts it is unsure about.

It handles: chapter numbering, a table of contents that updates itself, sections with roman and arabic page numbers and chapter names in the header, three-line tables, figure/table/equation numbers renumbered by chapter (with the in-text references following), superscript citations, hanging-indent references, and a three-level report (errors / warnings / to check by hand). If you like it, a Star helps other students find it.

## Install as a skill

Send this to an AI assistant that can run commands on your computer (a web chatbot cannot):

```text
请将公开仓库 https://github.com/Flechazo-ran/paiban-gou 下载并安装为本地 Skill。
```

Then ask, for example:

```text
请使用排版狗，把我的论文初稿 初稿.docx 按北京印刷学院硕士学位论文格式排版，并给我一份格式检查报告。
```

On first use, `SKILL.md` tells the agent to confirm it can run commands, find the skill folder, run `uv run --project <skill-folder> paiban-gou ...` (or help you install uv, or fall back to `python -m pip install <skill-folder>`), and check `paiban-gou --version` before anything else. Python 3.10+ is required.

Command line, without an agent:

```bash
uv tool install git+https://github.com/Flechazo-ran/paiban-gou
paiban-gou --version
paiban-gou format thesis.md --school bigc          # Markdown
paiban-gou analyze draft.docx -o structure.json    # Word draft: analyze, confirm uncertain blocks, then build and check
paiban-gou build structure.json --school bigc -o draft_formatted.docx
paiban-gou check draft_formatted.docx --school bigc -o report.md
```

After formatting, open the file in WPS or Word, press Ctrl+A, then F9 to update the fields (the table of contents).

## Supported schools

Beijing Institute of Graphic Communication (`bigc`, master's thesis, professional degree). Another school needs only a profile, see [CONTRIBUTING.md](CONTRIBUTING.md).

## What it does not do

It does not change what you wrote. It cannot promise your thesis passes the school's format review, so read it once yourself. The text of the declaration pages must be copied by you from the school template (the repository holds only their structure). LibreOffice rendering in CI is a regression baseline, not a replacement for checking in Word or WPS; manual acceptance was done in WPS on macOS only. Known limits are listed in the Chinese [README](README.md#已知限制).

## Project layout and changelog

`SKILL.md` and `agents/openai.yaml` sit in the repository root so that the repository itself is the skill; the program is in `src/paiban_gou/`, school profiles in `schools/`. See [CHANGELOG.md](CHANGELOG.md) and [LICENSE](LICENSE) (MIT).
