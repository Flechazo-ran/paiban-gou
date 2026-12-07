---
name: thesis-format
description: 把学位论文（Markdown 或 Word 初稿 .docx）排成学校要求的 Word 格式，并检查格式、引用编号、图表编号。用户要求论文排版、套学校论文模板、检查论文格式或参考文献引用顺序、整理毕业论文 docx 时使用。目前支持北京印刷学院（bigc）硕士学位论文（专业学位）。不用于改写论文内容，不用于普通文档排版。
---

# 学位论文排版

用命令行工具 `thesis-format` 把论文排成学校格式。程序是确定的：同一份输入，每次输出一样，和你是哪个模型无关。你只负责识别结构、跟用户确认、转述报告。**所有格式参数都在学校配置里，这份文档不写，也不要凭记忆写。**

## 硬性约束

1. **不改原文件。** 所有输出写到新文件，原稿只读。
2. **不手改 XML 来绕过程序的问题。** 程序报错或 check 报出的格式错误，原样报告给用户，不要解压 docx 去改 XML，不要自己写 OMML 公式。
3. **格式只以模板为准。** 学校配置没写到的地方，不要按原稿的样子或你的习惯去补。原稿里的字体、字号、加粗、颜色，程序有意不保留。
4. **不替用户决定低置信度块的角色。** 程序没把握的块，列给用户，由用户回答，再把回答记进 `structure.json`。用户没有明确回答的块保持未确认，不要运行 build。
5. 不改写论文内容。内容问题（编号跳号、引用对不上）列给用户，由用户改原稿。

## 先确认安装

```bash
thesis-format --version
```

没有这个命令时安装（需要 Python 3.10 以上）：`uv tool install thesis-format`，或 `pipx install thesis-format`。发布到 PyPI 之前，从仓库安装：`uv tool install git+https://github.com/Flechazo-ran/thesis-format`（地址待确认）。装不上就停下来告诉用户，不要换别的办法排版。

## 流程

1. **确认输入和学校。** 问清楚输入文件（`.docx` 或 `.md`）和学校（现在只有 `bigc`）。问清楚是整篇论文，还是只有部分章节的草稿（决定第 5 步用不用 `--partial`）。
2. **预检。** `analyze` 会先检查文件：
   - 有修订：程序拒绝并报出数量。停下来，请用户先在 WPS 或 Word 里接受或拒绝修订，保存后再继续。你不要替用户决定保留哪个版本的文字。
   - 有批注：告诉用户批注会原样保留在排版后的副本里，然后继续。
   - 其他拒绝（加密文件、文本框以外程序处理不了的内容控件等）：把报错原样转告用户。
3. **analyze。**

   ```bash
   thesis-format analyze 论文.docx -o structure.json
   ```

   读它打印的提示（没识别到摘要、结论、参考文献，文本框，三级标题没有父级标题，标题里有引用等）。`structure.json` 只记「每一块是什么角色」，不记正文。
4. **逐个把低置信度块列给用户确认。** 对每个低置信度块，给用户看：序号、原文开头、程序的识别结果和置信度、前后各一两块的内容。让用户选角色。用户回答后，只改这个块的 `role`，并把 `confirmed` 设为 `true`，别的字段不动。全部确认完再往下走。
5. **build。** 原文件不动，输出到新文件。

   ```bash
   thesis-format build structure.json --school bigc -o 论文_排版.docx
   ```

   - 整篇论文用完整模式：初稿缺的摘要、关键词、结论、参考文献、致谢，会补上标题和红字占位，并给警告。
   - 只排部分章节（比如一章）时加 `--partial`：缺的部分只警告，不补占位。
   - 要图清单、表清单、符号说明表时加 `--lists figures,tables,symbols`。
   - 自检不通过时程序不写文件，原样转告报错。
6. **check。**

   ```bash
   thesis-format check 论文_排版.docx --school bigc -o 报告.md
   ```

   退出码 1 表示有错误。报告分「错误」「警告」「需人工核对」三级。
   - 属于程序问题（比如刚 build 出来的文件 check 就报格式错误）：把报告给用户，说明这是程序的问题，不要手改 XML。
   - 属于内容问题（编号跳号、引用顺序不对、文献没被引用、残留的红字占位）：列给用户，由用户改原稿或补写，再从第 3 步重来。
7. **把需要用户自己处理的事列出来。** 用用户看得懂的话，逐条说：
   - 在 WPS 或 Word 里打开，全选后按 F9 更新域，目录和图表清单选「更新整个目录」，目录要更新两次。程序写了「打开时提示更新」，但软件不一定照做。
   - 报告里的「需人工核对」逐条看，尤其是行数多的表格：跨页的要手动加「（续表）」。
   - 红字的占位文字要补写，补完重新跑一遍排版。
   - 标红的 LaTeX 公式程序转不了，要在 WPS 里手动输入。
   - 最终的 PDF 最好在装有学校要求字体的电脑上导出，否则会用替代字体。

## 一步完成

没有低置信度块时可以一步走完 analyze、build、check：

```bash
thesis-format format 论文.docx --school bigc
```

输出 `论文_排版.docx`、`论文_排版.structure.json` 和 `论文_排版.check.md`，都在原稿旁边。还有没确认的块时它停在 analyze 之后，退出码 3，按第 4 步处理，再运行同一条命令（会沿用确认过的 `structure.json`）。

## 检查任意 docx

`check` 不限于本工具生成的文件。给它用户自己排好的 docx，它会逐段对比学校配置。给了这个文件自己的、确认过的 `structure.json`（`--structure`）就用它里面的角色，否则自动识别；角色没把握的块上的格式问题只给警告。

```bash
thesis-format check 某篇论文.docx --school bigc --structure structure.json
```

## 把这份 skill 装给 agent

在仓库根目录运行，目录名必须叫 `thesis-format`：

- Claude Code：`mkdir -p ~/.claude/skills && ln -s "$(pwd)/skill" ~/.claude/skills/thesis-format`
- Codex：`mkdir -p ~/.agents/skills && ln -s "$(pwd)/skill" ~/.agents/skills/thesis-format`。如果 Codex 没有识别，在 `AGENTS.md` 里加一句：「论文排版任务先读 `~/.agents/skills/thesis-format/SKILL.md`」。Codex 这一部分（符号链接放进 `~/.agents/skills/`、`agents/openai.yaml` 能不能被加载）是照官方文档写的，**未实测**，第一次使用时请核实；仓库的测试只检查了 `openai.yaml` 的字段，没有在 Codex 里加载过。
