<p align="center">
  <img src="assets/logo.png" width="160" alt="paiban-gou logo: a Shiba Inu in a graduation cap and round glasses, holding a ticked three-line table">
</p>

<p align="center">
  <a href="./README.md">简体中文</a> · <strong>English</strong>
</p>

<h1 align="center">paiban-gou (排版狗, "Formatting Dog")</h1>

<p align="center"><strong>Be a thesis dog if you must. Don't be a formatting dog.</strong></p>

<p align="center">
  <a href="https://github.com/Flechazo-ran/paiban-gou/actions/workflows/ci.yml"><img src="https://github.com/Flechazo-ran/paiban-gou/actions/workflows/ci.yml/badge.svg" alt="CI"></a>
  <a href="./LICENSE"><img src="https://img.shields.io/badge/License-MIT-yellow.svg" alt="License: MIT"></a>
  <a href="https://github.com/Flechazo-ran/paiban-gou/stargazers"><img src="https://img.shields.io/github/stars/Flechazo-ran/paiban-gou?style=social" alt="GitHub Stars"></a>
</p>

> **Still up all night formatting your degree thesis?** Misaligned contents, headers that show the wrong chapter, three-line tables drawn as five, citation superscripts in random sizes, figure numbers that break when you change one... and the format review bounces you the night before the defense. Hand the draft to your AI assistant and say "format it with paiban-gou".

Paiban-gou formats a Chinese degree thesis into a school-compliant Word (`.docx`) file, from Markdown or from a messy Word draft, and then checks the result. The input file is never modified. The layout comes from a deterministic program, so the output does not depend on which AI model drives it. The agent only identifies the structure, asks you to confirm what it is unsure about, and relays the report. If it saves you a night, a Star helps the next student find it.

## You do three things

1. Send the install prompt below to an AI assistant that can run commands on your computer (a web chatbot cannot).
2. Give it your draft and tell it the school.
3. Open the result in WPS or Word, press Ctrl+A, then F9, to update the table of contents.

```text
请将公开仓库 https://github.com/Flechazo-ran/paiban-gou 下载并安装为本地 Skill。
```

Then, for example:

```text
请使用排版狗，把我的论文初稿 初稿.docx 按北京印刷学院硕士学位论文格式排版，并给我一份格式检查报告。
```

On first use, `SKILL.md` has the agent confirm it can run commands, find the skill folder, run `uv run --project <skill-folder> paiban-gou ...` (or help you install uv with `curl -LsSf https://astral.sh/uv/install.sh | sh`, or fall back to `python -m pip install <skill-folder>`), and check `paiban-gou --version` before anything else. Python 3.10+.

## What it fixes

Chapter numbering ("第1章"), a table of contents field that aligns itself, sections with roman then arabic page numbers and the chapter name in the header, three-line tables (top, header and bottom rules, no shading, merged group columns), figure/table numbers renumbered by chapter with in-text references following, superscript citations, hanging-indent references, equation numbers like （2-1） aligned right, and the mess of fonts, colours and line spacing in the draft (all cleared, the school profile decides). Missing ABSTRACT or acknowledgements get a red placeholder and a warning. `check` gives an errors / warnings / to-check-by-hand report and works on any `.docx`.

## Try it

`examples/demo/示例初稿.docx` is a deliberately messy, made-up draft. Ask the assistant to format it. Expect one uncertain block to confirm ("实验设置", answer: level-3 heading), then 9 errors from `check`: 3 are the declaration placeholders (the school's declaration text is not shipped), 6 are citation and cross-reference problems that the sample contains on purpose (it reports them, it does not rewrite your text).

## Command line

```bash
uv tool install git+https://github.com/Flechazo-ran/paiban-gou
paiban-gou --version
paiban-gou format thesis.md --school bigc          # Markdown
paiban-gou analyze draft.docx -o structure.json    # Word draft: analyze, confirm uncertain blocks in structure.json,
paiban-gou build structure.json --school bigc -o draft_formatted.docx   # then build
paiban-gou check draft_formatted.docx --school bigc -o report.md        # and check
```

`format` exit codes: 0 done and no errors; 1 analyze or build failed; 2 usage error; 3 stopped after analyze with unconfirmed blocks; 4 built, but `check` found errors. `check` exits 0 or 1.

## Schools

Beijing Institute of Graphic Communication works out of the box: `bigc` for master's theses (academic and professional degree) and `bigc-phd` for doctoral theses. Wuhan University of Science and Technology: `wust` for academic master's theses in science and engineering. Is your school missing? Copy a profile and open a PR, see [CONTRIBUTING.md](CONTRIBUTING.md).

## AI assistants

| Assistant | Status |
|---|---|
| Claude Code | not tested yet |
| Codex | not tested yet (the Codex files follow its documentation) |
| WorkBuddy | not tested yet |
| Doubao | not tested yet |

The assistant must be able to run commands on your computer.

## What it will not do

It does not change your text. It cannot promise your thesis passes the school's format review, so read it once yourself. You copy the declaration-page text from the school template yourself (the repository holds only the structure, see the Chinese [README](README.md#声明页原文要自己从学校模板复制)). It does not make cover pages: the cover at the start of a Word draft is dropped (analyze and build say which blocks), so make it from the school's cover template. It does not handle tracked changes (it stops and asks you to accept or reject them), generate "(续表)" continuation marks, check the reference entry style, or read BibTeX or Zotero. LibreOffice rendering in CI is only a regression baseline and does not replace checking in Word or WPS; manual acceptance was done in WPS on macOS only, not in Word. The full list of known limits is in the Chinese [README](README.md#已知限制).

## Layout, changelog, license

`SKILL.md` and `agents/openai.yaml` are in the repository root, so the repository itself is the skill. Code is in `src/paiban_gou/`, school profiles in `schools/`. See [CHANGELOG.md](CHANGELOG.md). [MIT](LICENSE).
