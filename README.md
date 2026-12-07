# paiban-gou

把学位论文排成学校要求的 Word 格式，再检查一遍。输入可以是 Markdown，也可以是一份格式很乱的 Word 初稿；输出是一份新的 `.docx`，原文件不会被改。程序是确定的：同一份输入，每次输出一样，不受用的是哪个 AI 模型影响。AI agent 只负责识别结构、跟你确认（见 [SKILL.md](SKILL.md)）。

目前支持：北京印刷学院（bigc）硕士学位论文（专业学位）。其他学校只要在现有功能范围内，贡献一份配置就能加进来，见下面「贡献新学校」。

## 功能

- 排版：摘要和 ABSTRACT、目录和图表清单、一到三级标题、正文、图题、表题、三线表、公式和编号、脚注、结论、参考文献（悬挂缩进按编号位数）、附录、致谢、声明页；页面设置、分节、页眉、页码。
- Word 初稿：在原文件的副本上改，保留图片、表格、公式（含 MathType）、超链接、脚注、批注（程序设计上会保留，MathType、脚注、批注还没有用真实文件验证过，见「已知限制」）。图、表、公式按章重新编号，正文里的引用同步改，每一处改动都列在报告里。
- 检查（`check`，可检查任何 `.docx`）：格式（逐段读出实际生效的格式，和学校配置比）、引用（首次引用顺序连续、有没有对上参考文献列表、标题里有没有引用、有没有设成上标）、图表公式编号（按章连续、格式、正文引用的编号存在、图表出现前有提示）、残留的占位文字、声明页原文、本机有没有宋体黑体。报告分「错误」「警告」「需人工核对」三级。
- 不做：封面、题名页；处理修订（有修订时停下来，请你先在 WPS 或 Word 里接受或拒绝）；续表；参考文献著录格式检查；BibTeX、Zotero。

## 安装

需要 Python 3.10 以上。还没有发布到 PyPI，先从仓库安装：

```bash
uv tool install git+https://github.com/Flechazo-ran/paiban-gou
paiban-gou --version
```

## 声明页原文：要自己从学校模板复制

仓库里的声明页只有结构（标题、段落位置、签名行、日期行的对齐和空白），**没有学校声明的原文**。原文要你自己从学校的论文模板里复制，做一次就行：

1. 取得仓库里的 `schools/bigc/` 文件夹（克隆仓库，或从 GitHub 下载），复制到你自己的位置，比如 `~/thesis/bigc/`。
2. 在这个副本里，把 `declaration.example.yaml` 复制成 `declaration.yaml`。文件是 YAML：三个 `text:` 后面的【请从学校模板复制……见 README】分别换成独创性声明的第一段、第二段和学位论文授权使用声明的正文，逐字照学校模板，不要改写。标题、签名行、`kind`、`tabs`、`space_before` 不要动。
3. 打开副本里的 `profile.yaml`，把最后一行 `declaration_file: declaration.example.yaml` 改成 `declaration_file: declaration.yaml`。
4. 之后每条命令都用副本的配置：`--school ~/thesis/bigc/profile.yaml`，不要再写 `--school bigc`（`bigc` 指的是随程序安装的那份，里面只有占位）。

没有提供原文就排版时：`build`（和 `format`）照常生成，声明页里那三段是红字占位，并给一条警告；`check` 把留着的占位当作错误报告（和其他红字占位一样），所以这样的文档不会通过检查。

## 快速上手

下面的 `--school bigc` 在你按上一节准备好自己的声明页之后，要换成 `--school 你的副本/profile.yaml`。

### 路径一：Markdown

```bash
paiban-gou format 论文.md --school bigc
```

输出 `论文_排版.docx`、`论文_排版.structure.json` 和报告 `论文_排版.check.md`，都在原文件旁边。Markdown 的写法见 [examples/bigc-sample/thesis.md](examples/bigc-sample/thesis.md)：文件开头写摘要和关键词，`#`、`##`、`###` 是一到三级标题（不用手写编号），图用 `![图题](路径){#fig:id}`，正文里用 `[@fig:id]` 引用。

### 路径二：Word 初稿

```bash
paiban-gou analyze 初稿.docx -o structure.json   # 识别每一块是什么
# 程序列出「没把握」的块；你来决定它们的角色，改 structure.json 里的 role，并把 confirmed 设为 true
paiban-gou build structure.json --school bigc -o 初稿_排版.docx
paiban-gou check 初稿_排版.docx --school bigc -o 报告.md
```

没有「没把握」的块时，`paiban-gou format 初稿.docx --school bigc` 一步走完；有的话它停在 analyze 之后（退出码 3），确认后再运行同一条命令。只排部分章节时用 `build --partial`：缺的摘要、参考文献等只给警告，不补红字占位。

### 排完之后你要做的事

1. 在 WPS 或 Word 里打开，全选后按 F9 更新域：目录和图表清单选「更新整个目录」，目录要更新两次。
2. 逐条看报告里的「需人工核对」，尤其是行数多的表格（跨页的要手动加「（续表）」）。
3. 红字占位要补写，补完重新排版；标红的 LaTeX 公式要在 WPS 里手动输入。
4. 最终的 PDF 最好在装有学校要求字体（宋体、黑体）的电脑上导出。

## 命令

| 命令 | 作用 |
|---|---|
| `paiban-gou analyze <输入> -o structure.json` | 识别每一块的角色（置信度低于 0.8 的要人工确认） |
| `paiban-gou build structure.json --school bigc -o 输出.docx [--lists figures,tables,symbols] [--partial]` | 生成排版副本；有未确认的低置信度块时拒绝运行 |
| `paiban-gou check <任意.docx> --school bigc [--structure structure.json] [-o 报告.md]` | 检查，没有错误退出码 0，有错误退出码 1 |
| `paiban-gou format <输入> --school bigc [-o 输出.docx] [--lists …] [--partial]` | 依次执行 analyze、build、check；退出码见下 |

### 退出码

| 命令 | 退出码 |
|---|---|
| `format` | 退出码 0：完成，检查没有错误。退出码 1：analyze 或 build 失败。退出码 2：用法错误。退出码 3：停在 analyze 之后，还有没确认的块。退出码 4：排版完成，但 check 报了错误 |
| `analyze`、`build` | 退出码 0：成功。退出码 1：失败。退出码 2：用法错误 |
| `check` | 退出码 0：没有错误。退出码 1：有错误（它没有别的失败方式，所以不分 4） |

输出文件已经存在时，`build` 和 `format` 先把旧文件备份成 `*.bak.docx`（已有就加序号 `*.bak.2.docx`）再写新的，并打印备份路径。源文件改过、需要重新 analyze 时，旧的 `structure.json` 里有确认过的块就备份成 `structure.json.bak`（同样加序号），并提示要重新确认几个块。

## 给 AI agent 用

对 AI 助手说：

```text
请将公开仓库 https://github.com/Flechazo-ran/paiban-gou 下载并安装为本地 Skill。
```

[SKILL.md](SKILL.md) 写了 agent 的工作流程和硬性约束（不改原文件、不手改 XML、格式只以模板为准、不替你决定低置信度块的角色）。助手必须能在你电脑上运行命令。下载成 skill 之后没有人替它装过命令，SKILL.md 开头要它先自举：确认能执行命令，找到 SKILL.md 所在的文件夹，优先用 `uv run --project <skill目录> paiban-gou …` 运行；没有 uv 就引导你安装（macOS 和 Linux：`curl -LsSf https://astral.sh/uv/install.sh | sh`），或者退而用 `python -m pip install <skill目录>`；最后先跑 `paiban-gou --version` 确认能用。

- Claude Code：`mkdir -p ~/.claude/skills && ln -s "$(pwd)" ~/.claude/skills/paiban-gou`
- Codex：`mkdir -p ~/.agents/skills && ln -s "$(pwd)" ~/.agents/skills/paiban-gou`，没有识别时在 `AGENTS.md` 里写一句「论文排版任务先读 `~/.agents/skills/paiban-gou/SKILL.md`」。Codex 这一部分（符号链接放进 `~/.agents/skills/`、`agents/openai.yaml`）是照官方文档写的，**未实测**。

## 贡献新学校

一所学校、一种学位类型对应一份配置，不需要改代码（超出现有功能范围的，比如奇偶页不同页眉、双语目录，要加代码）。

1. 复制 `schools/bigc/` 为 `schools/<学校名>/`。
2. 改 `profile.yaml`（页面、字体、各种样式、编号格式、目录、页眉页码）和声明页的结构文件。仓库里只放 `declaration.example.yaml`（原文处是占位，见「声明页原文」一节）；原文不要提交到仓库，学校的声明有版权，由使用者自己提供。字号可以写号数（小四）或磅，长度可以写 mm、cm、pt、字符；写错的键会报错并指出行号。
3. 运行 `uv run pytest`：测试会用示例论文按你的配置生成文档，再用同一份配置检查，要求零错误。
4. 提交说明和规矩见 [CONTRIBUTING.md](CONTRIBUTING.md)。

## 已知限制

- **LibreOffice 渲染只是回归基线，不能代替 Word 和 WPS 的人工验收。** GitHub Actions 用 LibreOffice 加开源字体（Noto CJK）把示例转成 PDF，检查页码、页眉、章标题位置、目录、三线表线宽、声明页同页。LibreOffice 的排版和 Word、WPS 不完全一样，字体也不是宋体黑体。
- LibreOffice 渲染里，示例论文第 1 页「摘要」标题的纵向位置是 y=109pt，其他各章、各部分标题都是 y=85pt：LibreOffice 保留了文档第一页的段前距，后面分节换页的页首段前距被吞掉了。这是 LibreOffice 的行为，Word 和 WPS 不一定一样，排版代码没有为此改动；章标题位置的断言只看「第N章」，不含摘要。
- CI 渲染曾因没装 `libreoffice-math` 导致 PDF 里所有公式都是空白，已补装，补装后重跑的 PDF 已核对：公式、编号都画出来了。
- 人工验收只在 WPS（macOS）里做过，**没有在 Word 里验证过**。验收记录在 [docs/reports/](docs/reports/)。
- 还没有用真实文件验证的项：图片和超宽图片的处理；MathType 公式的显示和能否编辑（程序设计上会原样保留，没有拿真实的 MathType 文件试过）；Word 公式和公式编号；脚注、批注（同样是设计上保留，没有用真实文件验证）、超链接、文本框；长表跨页时的重复表头；紧挨着的两个超宽公式；编号「（10-12）」在右列里是否放得下；目录很长时分节、页眉、页码是否保持。
- 目录是域生成的，条目照抄正文标题，所以编号和标题之间是两个空格；学校模板的目录是手打的，只空一格。
- `check` 解析格式时，加粗、斜体在文档默认、表格样式、段落样式、字符样式里有两个以上层级同时打开的，Word 按异或算，程序没有把握，标「未判定」；表格条件样式、自动编号带来的缩进也读不出来，同样标「未判定」，都不算错误。
- 「续表」程序不生成。LaTeX 公式转不了的，保留原文并标红。
- 仓库里的声明页只有结构，原文要自己从学校拿并填进配置（见「声明页原文」一节）；没有填的话，生成的声明页里是红字占位，`check` 报错。

## 开发

```bash
uv sync
uv run pytest                 # 不含渲染测试
OOXML_XSD_DIR=… uv run pytest # 加上 schema 校验，先用 python3 scripts/fetch_xsd.py 目录 下载
uv run pytest -m render       # 渲染测试，需要 LibreOffice 和开源中文字体，只在 CI 里跑
```

## 许可

[MIT](LICENSE)

## English

`paiban-gou` formats a Chinese degree thesis into a school-compliant Word (`.docx`) file from Markdown or from a messy Word draft, and checks the result (formats, citations, figure/table/equation numbers, left-over placeholders, the declaration text). It never modifies the input file. The layout is produced by a deterministic program, so the output does not depend on which AI model drives it; an agent only identifies the structure and asks you to confirm uncertain parts (see `SKILL.md`, which works with Claude Code and Codex). Only Beijing Institute of Graphic Communication (`bigc`, master's thesis, professional degree) is supported so far; another school needs a profile (`schools/<name>/profile.yaml`), see "贡献新学校" above. Requires Python 3.10+.

Quick start: `paiban-gou format thesis.md --school bigc`, or for a Word draft `paiban-gou analyze`, confirm the uncertain blocks in `structure.json`, then `paiban-gou build` and `paiban-gou check`. After formatting, open the file in WPS or Word and update the fields (select all, press F9) to fill in the table of contents.

Limits: the LibreOffice rendering in CI is only a regression baseline and does not replace checking the file by hand in Word or WPS; manual acceptance has been done in WPS on macOS only. The repository URL in the package metadata is a placeholder until the repository is published.
