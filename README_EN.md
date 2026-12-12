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
3. Open the result in WPS or Word and update the table of contents: select the placeholder line "请右键更新域以生成目录" in it, right-click, and choose "更新域" (update field). Ctrl+A then F9 does the same.

```text
请下载 https://github.com/Flechazo-ran/paiban-gou/releases/latest/download/paiban-gou.zip ，解压后把里面的 paiban-gou 文件夹安装为本地 Skill。
```

Then, with your own school and degree in place of 【武汉科技大学学硕】:

```text
请使用排版狗，把我的论文初稿 初稿.docx 按【武汉科技大学学硕】的格式排版，学校模板是 模板.docx，并给我一份格式检查报告。
```

Schools so far: Beijing Institute of Graphic Communication (master's and doctoral, academic and professional degrees) and Wuhan University of Science and Technology (academic master's, science and engineering). Without the school's template, leave out 「学校模板是 模板.docx」; the result then has no cover.

On first use, `SKILL.md` has the agent confirm it can run commands, find the skill folder, run `uv run --no-dev --project <skill-folder> paiban-gou ...` (`--no-dev` skips the test dependencies, about 200 MB) (or help you install uv with `curl -LsSf https://astral.sh/uv/install.sh | sh`, or fall back to `python -m pip install <skill-folder>`), and check `paiban-gou --version` before anything else. Python 3.10+.

## What it fixes

Chapter numbering ("第1章"), a table of contents field that aligns itself, sections with roman then arabic page numbers and the chapter name in the header, three-line tables (top, header and bottom rules, no shading, merged group columns, as wide as the text block and centred), figure/table/equation numbers renumbered the way the school's profile says (per chapter, or one count through the thesis) with in-text references following, superscript citations, hanging-indent references, numbered equations in a borderless three-column table (empty | display formula | number such as （2-1）, right-aligned), and the mess of fonts, colours and line spacing in the draft (all cleared, the school profile decides). Missing ABSTRACT or acknowledgements get a red placeholder and a warning. `check` gives an errors / warnings / to-check-by-hand report and works on any `.docx`.

## Try it

`examples/demo/示例初稿.docx` is a deliberately messy, made-up draft. Ask the assistant to format it. Expect one uncertain block ("实验设置"): it is built as the program guessed (level-2 heading) and listed for you to check; it is really a level-3 heading, so tell the assistant and it reruns. Then 6 errors from `check`: citation and cross-reference problems that the sample contains on purpose (it reports them, it does not rewrite your text). The sample's own declaration page is kept as it is.

## Command line

```bash
uv tool install git+https://github.com/Flechazo-ran/paiban-gou
paiban-gou --version
paiban-gou schools                                       # which schools and degrees there are
paiban-gou format draft.docx --school 武科大学硕 --template template.docx   # a Word draft or Markdown; --school wust works too
paiban-gou analyze draft.docx -o draft_排版过程/draft_排版.structure.json   # or step by step: analyze,
paiban-gou build draft_排版过程/draft_排版.structure.json --school bigc -o draft_排版.docx   # build
paiban-gou check draft_排版.docx --school bigc -o draft_排版过程/draft_排版.check.md        # and check
```
Step by step, write the `-o` paths into the process folder (`draft_排版过程/`, the output name without `.docx` plus 过程), as above: that is where `format` puts them too. Do not copy the report or the output anywhere else.

Next to the draft `format` leaves only what you hand in: `thesis_排版.docx` (with the cover and the declaration page already in it, when you gave them) and, only when the declaration page is in another file than the cover or the cover could not go into the thesis, `thesis_排版_封面和声明.docx`. The check report, `structure.json`, the renumbering list, the backups and the PDFs used for continued tables go into the folder `thesis_排版过程/` next to them.

`format` exit codes: 0 done and no errors; 1 not built (school or degree not found, analyze or build failed); 2 usage error; 3 no longer used (uncertain blocks are built as guessed and listed as `[guess]` warnings); 4 built, but `check` found errors. `check` exits 0 or 1.

## Schools

Beijing Institute of Graphic Communication works out of the box: `bigc/master` for master's theses (academic and professional degree) and `bigc/phd` for doctoral theses. Wuhan University of Science and Technology: `wust/master` for academic master's theses in science and engineering. `--school` also takes the school and degree in plain Chinese (北京印刷学院博士, 武科大学硕); when the words fit more than one profile it stops and asks. The keys of v0.2.6 and earlier (`bigc`, `bigc-phd`, `wust`) still work. Is your school missing? Copy a profile and open a PR, see [CONTRIBUTING.md](CONTRIBUTING.md).

## AI assistants

| Assistant | Installed to | Status |
|---|---|---|
| Claude Code | Send the install prompt; it downloads the zip itself and, when tested, installed to `~/.claude/skills/paiban-gou`. Open a new conversation and it works. | tested (2026-12-11, v0.2.4) |
| Codex | Send the install prompt; when tested, installed to `~/.codex/skills/paiban-gou`. It finds the skill in a new conversation. By hand: `mkdir -p ~/.codex/skills && ln -s "$(pwd)" ~/.codex/skills/paiban-gou` inside the unzipped `paiban-gou` folder. | tested (2026-12-11, v0.2.4) |
| WorkBuddy | Send the install prompt; when tested, installed to `~/.workbuddy/skills/paiban-gou`. Downloading the release directly can fail in China; it then downloads through the GitHub API. | tested (2026-12-11, v0.2.4) |
| Doubao (desktop) | Send the install prompt; when tested, installed to `~/.agents/skills/paiban-gou` (an earlier run used `~/Doubao/skills/paiban-gou`). Two conditions: 1) "本地电脑" (this computer) under the input box must be connected, otherwise it downloads in the cloud, cannot install on your computer, and asks you to reply "好了" to go on; 2) open a new conversation after it is installed. | tested (2026-12-11, v0.2.4), with those two conditions |
| DeepSeek Harness (`dsh`) | Send the install prompt; when tested, installed to `~/.dsh/skills/paiban-gou`. Tested with dsh 0.2.2-rc.5 and the official DeepSeek model deepseek-flash. | tested (2026-12-11, v0.2.4) |

The 2026-12-11 round used v0.2.4: each assistant formatted the BIGC professional-degree thesis and the WUST academic-master's thesis once, and the output and the check report were identical to running the program directly. Assistants change their install folders; the table gives where they installed it when tested, so go by what the assistant reports.

How to tell paiban-gou is in use: the reply starts with "交给我，汪" or mentions paiban-gou. In the test, Doubao without paiban-gou installed did not say so; it wrote its own script and formatted the thesis against paiban-gou's rules. If you do not see that line, ask the assistant to confirm paiban-gou is installed.

If the download fails: downloading a GitHub release directly from China sometimes times out. Tell the assistant "if the download fails, download this zip another way"; it usually switches to the GitHub API or a mirror.

The assistant must be able to run commands on your computer.

## What it will not do

It does not change your text. It cannot promise your thesis passes the school's format review, so read it once yourself. It does not make a cover or a declaration page, and does not ship the school's declaration wording. If the draft has its own filled cover (and declaration), or you give the school's thesis template with `--template template.docx`, the thesis is built on that file: its default settings, style sheet, theme, compatibility options and the sections of its cover and declaration are left as they are, so the cover looks exactly like the original (characters per line, underlines, columns, logo); the sample text of the template and its instructions in red or in parentheses go, and the formatted thesis comes in between. The styles of the thesis are written out in full and named apart (「论文·…」), except heading 1-3 and toc 1-3, which need their built-in names; a template style of such a name that the cover uses is renamed in place (「模板·…」) and the cover's references follow. The cover has no header and no page number, and neither cover nor declaration is in the table of contents. Fill in your own details in WPS. Two cases do not fit into one file: the cover and the declaration come from two files with different default settings (the declaration then goes to `thesis_排版_封面和声明.docx` and the thesis keeps a blank page for it; put the declaration into the draft, or give only the template, to get one file), and a cover that cannot stay where it is (for example a template with different headers on odd and even pages; the warning says why). Nothing given: a blank page for each (page 1 for the cover, the declaration where the school puts it), with no text on it, to be replaced with the school's own pages; if the school's contents lists the declaration page, add that line yourself after the last time you update the contents (updating again wipes it); if the declaration needs more pages, add them first. (When the declaration is in the thesis and the profile has such a line, as for BIGC, the first paragraph of the declaration carries a hidden TC field and the contents makes the line itself; if WPS does not read the field the line is missing and you add it.) How to update the contents is in the Chinese [README](README.md#排完之后你要做的事): right-click the placeholder text, choose 更新域, twice for the contents; every list of figures or tables is a field of its own and needs the same; or select all (Ctrl+A) and press F9. Nothing given: only blank pages, to be replaced with the school's own pages. See the Chinese [README](README.md#封面和声明页把学校模板一起给助手). It does not handle tracked changes (it stops and asks you to accept or reject them), check the reference entry style, or read BibTeX or Zotero. Continued tables (续表) are a separate step after you export a PDF from WPS: `paiban-gou continue-tables`. LibreOffice rendering in CI is only a regression baseline and does not replace checking in Word or WPS; manual acceptance was done in WPS on macOS only, not in Word. The full list of known limits is in the Chinese [README](README.md#已知限制).

## Layout, changelog, license

`SKILL.md` and `agents/openai.yaml` are in the repository root, so the repository itself is the skill. Code is in `src/paiban_gou/`, school profiles in `schools/<school>/<degree>/` (degree: `bachelor`, `master` or `phd`). See [CHANGELOG.md](CHANGELOG.md). [MIT](LICENSE).
