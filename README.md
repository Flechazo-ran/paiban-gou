<p align="center">
  <img src="assets/logo.png" width="160" alt="排版狗 logo：戴学士帽和圆眼镜的柴犬，举着打了勾的三线表">
</p>

<p align="center">
  <strong>简体中文</strong> · <a href="./README_EN.md">English</a>
</p>

<h1 align="center">排版狗 · paiban-gou</h1>

<p align="center">
  <strong>做论文狗可以，做排版狗不行。</strong>
</p>

<p align="center">
  <a href="https://github.com/Flechazo-ran/paiban-gou/actions/workflows/ci.yml"><img src="https://github.com/Flechazo-ran/paiban-gou/actions/workflows/ci.yml/badge.svg" alt="CI"></a>
  <a href="./LICENSE"><img src="https://img.shields.io/badge/License-MIT-yellow.svg" alt="License: MIT"></a>
  <a href="https://github.com/Flechazo-ran/paiban-gou/stargazers"><img src="https://img.shields.io/github/stars/Flechazo-ran/paiban-gou?style=social" alt="GitHub Stars"></a>
</p>

> **还在为学位论文排版熬夜？**
>
> 目录对不齐，页眉串章，三线表画成五线谱，参考文献角标忽大忽小，图表编号一改全乱……答辩前一晚，格式审查又打回来了？
>
> 把初稿丢给你的 AI 助手，说一句「用排版狗按学校格式排一下」，剩下的交给排版狗。

<p align="center">
  如果它帮你省下了一个通宵，欢迎点亮一个 ⭐ <strong>Star</strong>：方便你答辩前回来找它，也让下一位还在熬夜排版的同学找得到它。
</p>

排版狗把学位论文排成学校要求的 Word 格式，再检查一遍。输入可以是 Markdown，也可以是一份格式很乱的 Word 初稿；输出是一份新的 `.docx`，**原文件不会被改**。排版由确定的程序完成：同一份输入，每次输出一样，不受用的是哪个 AI 模型影响。AI 助手只负责跑命令、转述报告，程序没把握的地方列给你核对。

## 你只需要做三件事

1. **把安装口令发给 AI 助手**（见下一节）。
2. **丢初稿**：把 `.docx` 或 Markdown 初稿交给它，告诉它学校。
3. **用 WPS 或 Word 打开排好的文件，按 Ctrl+A 再按 F9 更新目录。**

**排版狗不做封面和题名页。** 初稿开头的封面会被去掉，排好的文件从摘要开始（武汉科技大学从声明页开始）；封面请用学校的封面模板另做，交稿时放在最前面。

## 安装口令

把下面这句话发给你使用的 AI 助手（助手必须能在你的电脑上运行命令，见下面「支持哪些 AI 助手」）：

```text
请将公开仓库 https://github.com/Flechazo-ran/paiban-gou 下载并安装为本地 Skill。
```

安装完成后，可以输入：

```text
请使用排版狗，把我的论文初稿 初稿.docx 按北京印刷学院硕士学位论文格式排版，并给我一份格式检查报告。
```

### 助手第一次怎么把命令跑起来

下载成 skill 之后没有人替它装过命令，所以 [SKILL.md](SKILL.md) 开头要求助手先自举，你不用操心：

1. 确认它能在你的电脑上执行命令；不能就告诉你「这个 skill 需要能在你电脑上运行命令的助手」，然后停下。
2. 找到 skill 所在的文件夹（`SKILL.md` 所在的位置，下面记作 `<skill目录>`）。
3. 优先用 `uv run --no-dev --project <skill目录> paiban-gou …` 运行，uv 会自己准备 Python 和依赖（首次要联网，约 35 MB；`--no-dev` 不装测试用的依赖，不加会多两百多 MB）。没有 uv 就征得你同意后安装，macOS 和 Linux 的官方命令是 `curl -LsSf https://astral.sh/uv/install.sh | sh`；也可以退而用 `python -m pip install <skill目录>`（需要 Python 3.10 以上），装好后直接运行 `paiban-gou`。
4. 先运行 `paiban-gou --version`，看到版本号再开始排版。

### 不用 AI 助手，自己装命令行

需要 Python 3.10 以上。还没有发布到 PyPI，先从仓库安装：

```bash
uv tool install git+https://github.com/Flechazo-ran/paiban-gou
paiban-gou --version
```

## 你遇到的问题 → 排版狗怎么帮

| 你遇到的问题 | 排版狗怎么帮 |
|---|---|
| 标题编号乱 | 按学校格式重新编号，如「第1章  」 |
| 目录对不齐 | 生成目录域，在 WPS 或 Word 里更新后自动对齐 |
| 页眉页码乱 | 分节：前置部分用罗马数字，正文换成阿拉伯数字，页眉右侧写章名 |
| 三线表画成了五线谱 | 只留顶线、栏目线、底线，去掉底纹，分组列合并 |
| 图表编号一改全乱 | 按章重新编号，正文里的引用同步改，每一处改动列进报告 |
| 参考文献角标忽大忽小 | 正文里的引用统一设成上标 |
| 参考文献对不齐 | 悬挂缩进，按编号位数对齐 |
| 公式编号歪歪扭扭 | 全角「（2-1）」，右对齐 |
| 原稿里的字体、颜色、行距乱七八糟 | 一律清掉，格式只按学校模板来 |
| 缺了 ABSTRACT 或致谢 | 补上标题和红字占位，并提醒你补写 |
| 交稿前不放心 | `check` 给一份「错误 / 警告 / 需人工核对」三级体检报告 |

排版覆盖：摘要和 ABSTRACT、目录和图表清单、一到三级标题、正文、图题、表题、三线表、公式和编号、脚注、结论、参考文献、附录、致谢、声明页；页面设置、分节、页眉、页码。

Word 初稿是在原文件的副本上改的，保留图片、表格、公式（含 MathType）、超链接、脚注、批注（程序设计上会保留，MathType、脚注、批注还没有用真实文件验证过，见「它不会做的事」）。图、表、公式按章重新编号，正文里的引用同步改，每一处改动都列在报告里。

**检查**（`check`，可以检查任何 `.docx`，不限于排版狗排出来的）：

- 格式：逐段读出实际生效的格式，和学校配置比。
- 引用：首次引用顺序是否连续，有没有对上参考文献列表，标题里有没有引用，有没有设成上标。
- 图表公式编号：按章连续、格式、正文引用的编号存在、图表出现前有提示。
- 残留的占位文字，声明页原文，本机有没有宋体和黑体。
- 报告分「错误」「警告」「需人工核对」三级。

## 试一试

仓库里有一份故意排得很乱的 [示例初稿](examples/demo/示例初稿.docx)：手打编号、乱七八糟的字体和颜色、1.5 倍行距，带表格、公式、图、脚注、批注和引用。内容都是虚构的，生成它的脚本是 [make_demo.py](examples/demo/make_demo.py)。

装好之后对助手说：

```text
请使用排版狗，把 examples/demo/示例初稿.docx 按北京印刷学院硕士学位论文格式排版，并给我一份格式检查报告。
```

你会看到：

- 初稿被识别成 56 个块，有 **1 个块程序拿不准**：第 40 块「实验设置」（一行加粗居中的短句）。程序先按二级标题排好，助手把它列给你核对；示例里它其实是三级标题，你告诉助手，助手改一处设置再排一遍。
- 排版完成，`check` 报 **9 条错误**。其中 3 条是声明页还留着占位（学校声明原文不随仓库发布，见下面「声明页原文」），另 6 条是示例初稿自己的内容问题：引用了文献列表里没有的 [4]～[6]，编号因此跳号，还引用了不存在的「表A-1」。这是故意留着的，用来看排版狗怎么报内容问题：它只列给你，不替你改正文。
- 另有几条警告和需要人工核对的事项，比如表头线的位置、公式对象的宽度、目录域还没更新。警告条数因电脑而异（没装宋体、黑体时多两条字体提示）。

## 两种输入

`--school` 直接写学校和学位，比如 `--school 北京印刷学院专硕`、`--school 北印博士`、`--school 武科大学硕`，也可以写配置名（`bigc`、`bigc-phd`、`wust`）；有哪些用 `paiban-gou schools` 看。程序第一行会打印它用的是哪份配置。学校有几种配置、你没说学位时，它会停下问你，不会猜。按「声明页原文」一节准备好自己的声明页之后，换成 `--school 你的副本/profile.yaml`。

### Markdown

```bash
paiban-gou format 论文.md --school 北京印刷学院专硕
```

输出 `论文_排版.docx`、`论文_排版.structure.json` 和报告 `论文_排版.check.md`，都在原文件旁边。Markdown 的写法见 [examples/bigc-sample/thesis.md](examples/bigc-sample/thesis.md)：文件开头写摘要和关键词，`#`、`##`、`###` 是一到三级标题（不用手写编号），图用 `![图题](路径){#fig:id}`，正文里用 `[@fig:id]` 引用。

### Word 初稿

```bash
paiban-gou format 初稿.docx --school 北京印刷学院专硕
```

程序「没把握」的块（比如一行加粗的短句，是标题还是正文）先按它的猜测排好，在警告 `[guess]` 里逐个列出，请你在排版副本里核对。猜错了，就改 `初稿_排版.structure.json` 里这个块的 `role`，把 `confirmed` 设为 `true`，再运行同一条命令（助手会替你改）。只排部分章节时加 `--partial`：缺的摘要、参考文献等只给警告，不补红字占位。初稿里有修订时程序会停下，请你先在 WPS 或 Word 里接受或拒绝。

也可以分三步运行：

```bash
paiban-gou analyze 初稿.docx -o structure.json   # 识别每一块是什么，列出没把握的块
paiban-gou build structure.json --school 北京印刷学院专硕 -o 初稿_排版.docx
paiban-gou check 初稿_排版.docx --school 北京印刷学院专硕 -o 报告.md
```

### 排完之后你要做的事

1. 在 WPS 或 Word 里打开，全选后按 F9 更新域：目录和图表清单选「更新整个目录」，目录要更新两次。
2. 逐条看报告里的「需人工核对」，尤其是可能跨页的表格：跨页的表要拆成续表，做法见下面「表格跨页」。
3. 红字占位要补写，补完重新排版；标红的 LaTeX 公式要在 WPS 里手动输入。
4. 用学校的封面模板另做封面和题名页，放在排版副本最前面。
5. 最终的 PDF 最好在装有学校要求字体（宋体、黑体）的电脑上导出。

### 表格跨页：续表要手动做

排版狗不知道 WPS 会在哪里分页（分页要等 WPS 打开文件、按本机的字体算出来），所以它这样处理表格：

- **短表**（估计不到四分之一页高）：整张放在一页，这一页放不下就整张挪到下一页，不会被拆开。
- **长表**：照常在页尾断开，下一页自动重复表头。但这时上一页的半张表没有底线，也没有学校要求的续表标题，要你手动做成续表。检查报告的「需人工核对」里会列出可能跨页的表。

在 WPS 里按 F9 更新之后、导出 PDF 之前，从前往后一张一张做：

1. 光标放在下一页表格里的第一行数据上（自动重复的表头下面那一行），点「表格工具 → 拆分表格 → 按行拆分」，表格从这一行起拆成两张。
2. 选中上半张表的最后一行，加下框线，粗细和表格顶线一样。
3. 选中上半张表的表头行，复制，粘贴到下半张表的最上面。
4. 两张表中间多出的空行里写续表标题：武汉科技大学是加粗的「（续表5.1）」，靠左；北京印刷学院是「表5-1（续表）」，居中。编号换成这张表自己的。
5. 光标放在续表标题开头，点「插入 → 分页 → 分页符」，让续表从新的一页开始。

做完一张，后面的内容会往后挪，所以要从前往后做，做完再往后看下一张。改了论文内容需要重新排版时，续表要重新做一遍，所以这是交稿前的最后一步。

以后会有「处理续表」功能：你从 WPS 导出一份 PDF，程序从里面读出表格在哪里断开，替你拆好。还没做好。

## 命令

| 命令 | 作用 |
|---|---|
| `paiban-gou schools` | 列出能排的学校和学位，以及 `--school` 可以怎么写 |
| `paiban-gou analyze <输入> -o structure.json` | 识别每一块的角色，列出置信度低于 0.8 的块 |
| `paiban-gou build structure.json --school <学校> -o 输出.docx [--lists figures,tables,symbols] [--partial]` | 生成排版副本；没把握的块按猜测排，列在警告 `[guess]` 里 |
| `paiban-gou check <任意.docx> --school <学校> [--structure structure.json] [-o 报告.md]` | 检查，没有错误退出码 0，有错误退出码 1。`--structure` 只接受这个 docx 自己的 structure.json，一般不用加 |
| `paiban-gou format <输入> --school <学校> [-o 输出.docx] [--lists …] [--partial]` | 依次执行 analyze、build、check；退出码见下 |

### 退出码

| 命令 | 退出码 |
|---|---|
| `format` | 退出码 0：完成，检查没有错误。退出码 1：没有排成（找不到学校或学位、analyze 或 build 失败）。退出码 2：用法错误。退出码 3：旧版本表示停在 analyze 之后等确认，现在不再出现。退出码 4：排版完成，但 check 报了错误 |
| `analyze`、`build` | 退出码 0：成功。退出码 1：失败。退出码 2：用法错误 |
| `check` | 退出码 0：没有错误。退出码 1：有错误（它没有别的失败方式，所以不分 4） |

输出文件已经存在时，`build` 和 `format` 先把旧文件备份成 `*.bak.docx`（已有就加序号 `*.bak.2.docx`）再写新的，并打印备份路径。源文件改过、需要重新 analyze 时，旧的 `structure.json` 里有确认过的块就备份成 `structure.json.bak`（同样加序号），并提示要重新改几个块。

## 支持的学校

目前开箱即用：

| 学校和学位 | 配置名 | `--school` 也可以写 |
|---|---|---|
| 北京印刷学院硕士学位论文（学术学位、专业学位） | `bigc` | 北京印刷学院专硕、北印学硕、BIGC 硕士 |
| 北京印刷学院博士学位论文（学术学位、专业学位） | `bigc-phd` | 北京印刷学院博士、北印专博 |
| 武汉科技大学学术型硕士学位论文（理工类） | `wust` | 武汉科技大学、武科大学硕 |

北京印刷学院的学术学位、专业学位硕士模板，除封面外格式完全一样，所以共用一份配置；博士模板只有页眉左侧写「北京印刷学院博士学位论文」，其余格式和硕士相同。封面排版狗不生成，学术学位、专业学位封面的区别（「学科名称」和「专业学位类别」）要你在学校的封面模板里填。

武汉科技大学的配置按学校的《学术型硕士论文编排式样（理工类）》做，取值和处理口径见 [docs/specs/2026-12-09-wust-profile.md](docs/specs/2026-12-09-wust-profile.md)。和北印不同的地方：声明页紧跟封面、不编页码；页眉只在正文，居中写「武汉科技大学硕士学位论文」；正文 1.25 倍行距；图表编号写成「图3.1」，公式写成「(2-1)」；致谢在参考文献前面；附录写成「附录1标题」；每个一级标题上方空一行小四。声明页原文同样要你自己从学校模板复制（见「声明页原文」，副本用 `schools/wust/`）。

**你们学校不在列表里？抄一份配置提个 PR，就有了你们学校的排版狗。** 一所学校、一种学位类型对应一份配置，只要格式要求在现有功能范围内，不需要改代码（超出的，比如奇偶页不同页眉、双语目录，要加代码）。步骤和规矩见 [CONTRIBUTING.md](CONTRIBUTING.md)：复制 `schools/bigc/` 为 `schools/<学校名>/`，改 `profile.yaml`，运行 `uv run pytest`，测试会用示例论文按你的配置生成文档，再用同一份配置检查，要求零错误。

## 支持哪些 AI 助手

| AI 助手 | 怎么装 | 实测状态 |
|---|---|---|
| Claude Code | 发安装口令；或 `mkdir -p ~/.claude/skills && ln -s "$(pwd)" ~/.claude/skills/paiban-gou`（在仓库根目录运行） | 待实测 |
| Codex | 发安装口令；或 `mkdir -p ~/.agents/skills && ln -s "$(pwd)" ~/.agents/skills/paiban-gou`，没有识别时在 `AGENTS.md` 里写一句「论文排版任务先读 `~/.agents/skills/paiban-gou/SKILL.md`」。符号链接放进 `~/.agents/skills/` 和 `agents/openai.yaml` 都是照官方文档写的，**未实测** | 待实测 |
| WorkBuddy | 发安装口令 | 2026-12-09 实测走通一次（模型 hy4-flash-free，Word 初稿按北印硕士排版） |
| 豆包 | 发安装口令 | 待实测 |

前提：助手必须能在你的电脑上运行命令。网页版聊天机器人只能聊天、不能执行命令，用不了排版狗。

## 它不会做的事

先说清楚，免得你答辩前才发现：

- **不改你的论文内容。** 内容问题（编号跳号、引用对不上、文献没被引用）只会列给你，由你改原稿。
- **不保证一定能过学校的格式审查。** 排版狗按学校配置排版并检查，但交稿前请自己再看一遍。
- **声明页原文要你自己从学校模板里复制**，见下面「声明页原文」。
- **不做封面、题名页。** 初稿里的封面会被去掉（analyze 和 build 都会提示去掉了哪几块），请用学校的封面模板另做。
- 不做：处理修订（有修订时停下来，请你先在 WPS 或 Word 里接受或拒绝）；续表；参考文献著录格式检查；BibTeX、Zotero。

### 已知限制

- **LibreOffice 渲染只是回归基线，不能代替 Word 和 WPS 的人工验收。** GitHub Actions 用 LibreOffice 加开源字体（Noto CJK）把示例转成 PDF，检查页码、页眉、章标题位置、目录、三线表线宽、声明页同页。LibreOffice 的排版和 Word、WPS 不完全一样，字体也不是宋体黑体。
- LibreOffice 渲染里，示例论文第 1 页「摘要」标题的纵向位置是 y=109pt，其他各章、各部分标题都是 y=85pt：LibreOffice 保留了文档第一页的段前距，后面分节换页的页首段前距被吞掉了。这是 LibreOffice 的行为，Word 和 WPS 不一定一样，排版代码没有为此改动；章标题位置的断言只看「第N章」，不含摘要。
- CI 渲染曾因没装 `libreoffice-math` 导致 PDF 里所有公式都是空白，已补装，补装后重跑的 PDF 已核对：公式、编号都画出来了。
- 人工验收只在 WPS（macOS）里做过，**没有在 Word 里验证过**。验收记录在 [docs/reports/](docs/reports/)。
- 还没有用真实文件验证的项：图片和超宽图片的处理；MathType 公式的显示和能否编辑（程序设计上会原样保留，没有拿真实的 MathType 文件试过）；Word 公式和公式编号；脚注、批注（同样是设计上保留，没有用真实文件验证）、超链接、文本框；长表跨页时的重复表头；紧挨着的两个超宽公式；编号「（10-12）」在右列里是否放得下；目录很长时分节、页眉、页码是否保持。
- 目录是域生成的，条目照抄正文标题，所以编号和标题之间是两个空格；学校模板的目录是手打的，只空一格。
- `check` 解析格式时，加粗、斜体在文档默认、表格样式、段落样式、字符样式里有两个以上层级同时打开的，Word 按异或算，程序没有把握，标「未判定」；表格条件样式、自动编号带来的缩进也读不出来，同样标「未判定」，都不算错误。
- 「续表」程序不生成。LaTeX 公式转不了的，保留原文并标红。
- 仓库里的声明页只有结构，原文要自己从学校拿并填进配置（见「声明页原文」一节）；没有填的话，生成的声明页里是红字占位，`check` 报错。

## 声明页原文：要自己从学校模板复制

仓库里的声明页只有结构（标题、段落位置、签名行、日期行的对齐和空白），**没有学校声明的原文**。原文要你自己从学校的论文模板里复制，做一次就行：

1. 取得仓库里的 `schools/bigc/` 文件夹（博士论文用 `schools/bigc-phd/`，武汉科技大学用 `schools/wust/`；克隆仓库，或从 GitHub 下载），复制到你自己的位置，比如 `~/thesis/bigc/`。
2. 在这个副本里，把 `declaration.example.yaml` 复制成 `declaration.yaml`。文件是 YAML：每个 `text:` 后面的【请从学校模板复制……见 README】换成括号里说的那一段（北印是独创性声明的第一段、第二段和学位论文授权使用声明的正文；武科大是创新性声明的两段和版权使用授权声明的正文），逐字照学校模板，不要改写。标题、签名行、`kind`、`tabs`、`space_before` 不要动。
3. 打开副本里的 `profile.yaml`，把最后一行 `declaration_file: declaration.example.yaml` 改成 `declaration_file: declaration.yaml`。
4. 之后每条命令都用副本的配置：`--school ~/thesis/bigc/profile.yaml`，不要再写 `--school bigc` 或 `--school 北京印刷学院专硕`（它们指的是随程序安装的那份，里面只有占位）。

没有提供原文就排版时：`build`（和 `format`）照常生成，声明页里那几段是红字占位，并给一条警告；`check` 把留着的占位当作错误报告（和其他红字占位一样），所以这样的文档不会通过检查。

## 项目结构

```text
paiban-gou/
├── SKILL.md                 # 给 AI 助手的工作流程和硬性约束（仓库根目录，下载即是 Skill）
├── agents/openai.yaml       # Codex 展示名和默认提示词
├── src/paiban_gou/          # 命令行程序：analyze、build、check、layout、math
├── schools/bigc/            # 北京印刷学院硕士的格式配置和声明页结构
├── schools/bigc-phd/        # 北京印刷学院博士，和 bigc 只差页眉左侧文字
├── schools/wust/            # 武汉科技大学学术型硕士（理工类）
├── examples/
│   ├── demo/                # 示例初稿和生成它的脚本
│   └── bigc-sample/         # Markdown 示例论文
├── scripts/                 # validate_skill.py（skill 自检）、fetch_xsd.py 等
├── tests/                   # 测试，docx 都由代码生成
├── docs/                    # 设计、计划、验收记录（写于更名前，每份开头有说明）
├── assets/                  # logo
└── CHANGELOG.md             # 版本记录
```

## 版本记录

当前版本 v0.1.0（2026-12-07），首个公开版本，更名的来历见 CHANGELOG。每个版本的变化见 [CHANGELOG.md](CHANGELOG.md)。

## 参与建设

欢迎补充你们学校的配置、报告排版问题、纠正格式规则。开始前请阅读 [CONTRIBUTING.md](CONTRIBUTING.md)。

如果你暂时不写代码，也可以：

- 点亮 ⭐ **Star**，让这个项目被更多同学看见；
- 把你们学校的格式要求和遇到的排版问题，开个 issue 告诉我们；
- 把它发给那个还在通宵调目录的室友。

开发：

```bash
uv sync
uv run pytest                 # 不含渲染测试
OOXML_XSD_DIR=… uv run pytest # 加上 schema 校验，先用 python3 scripts/fetch_xsd.py 目录 下载
uv run pytest -m render       # 渲染测试，需要 LibreOffice 和开源中文字体，只在 CI 里跑
python3 scripts/validate_skill.py   # 检查仓库能不能当 Skill 装（只用标准库）
```

## 开源协议

[MIT](LICENSE)
