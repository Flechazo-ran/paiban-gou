# 版本记录

排版狗（paiban-gou）的主要变化。版本号遵循语义化版本。

## 未发布

- `--school` 可以直接写中文的学校和学位，比如「北京印刷学院专硕」「北印博士」「武科大学硕」，配置名（`bigc`）和路径照旧能用。说法对上好几份配置（比如只说了「北京印刷学院」），或者学校有、学位没有，程序停下并列出有哪些，不会猜。每份配置新增 `match`（校名、简称、学位、学位类型）。新增命令 `paiban-gou schools`，列出能排的学校和学位。`build`、`format`、`check -o` 第一行打印用的是哪份配置，检查报告里的「学校」写全名。
- 程序没把握的块（置信度低于 0.8、没确认）不再卡住流程：`build` 和 `format` 按程序的猜测排版，每块给一条 `[guess]` 警告，请用户在排版副本里核对，猜错了再改 `structure.json`。`format` 不再返回退出码 3。
- 参考文献下面识别成正文段落的说明文字，按正文段落排在原位置并给警告，不再报错停下。表格、公式等其他角色仍然报错。
- 配置新增可选样式 `title_spacer`：每个一级标题（摘要、目录、各章、参考文献、致谢、附录）上方写一个空段落。武科大的「空小四字体一行」用它做：WPS 在页首会吞掉段前距，空段落不会被吞。
- `SKILL.md` 改成以 `format` 一条命令为主，不再列学校清单，`--school` 交用户的原话；运行方式改成 `uv run --no-dev --project`，不装测试依赖（新环境约 35 MB，原来两百多 MB）；写明检查排版副本时不要加 `--structure`。
- README 记下 WorkBuddy 实测走通一次（2026-12-09）。

- 新增武汉科技大学学术型硕士学位论文（理工类）的配置 `wust`，取值和处理口径见 `docs/specs/2026-12-09-wust-profile.md`。
- 配置新增可选项（不写就是原来的行为）：多倍行距（`1.25倍`）；只有一段居中文字的页眉（`header.center_text`），前置部分不要页眉（`header.in_front: false`）；声明页放在封面后、不编页码（把 `declaration` 写在 `front_order` 第一个）；样式字体直接写字体名；摘要正文自己的样式（`abstract_body`、`abstract_en_body`）；关键词标签的字号（`labels.keywords_label_size`）；附录用数字编号、编号和标题写在一行（`附录{n}`、`numbering.appendix_title_inline`）；表格最小行高（`table.row_height`）。
- Word 初稿的公式编号按配置的括号写，原来固定写全角括号。
- `analyze` 认得「结论与展望」「总结与展望」「附录1」和武科大的两个声明标题。

- 新增北京印刷学院博士学位论文的配置 `bigc-phd`（学术学位、专业学位通用）。它和 `bigc` 只差页眉左侧文字「北京印刷学院博士学位论文」，测试检查两份配置没有别的差别。
- `bigc` 改为硕士学位论文的学术学位、专业学位通用。学校这两份硕士模板的样式和页面设置完全一样，只有封面不同，而封面排版狗不生成。
- 初稿开头的封面、题名页被去掉时，`analyze` 打印提示，`build` 给 `[cover]` 警告，都写明是哪几块；`build` 成功后的提示里也说明排版副本不含封面。以前是悄悄去掉的。
- `SKILL.md` 和 README 写明不生成封面和题名页，要用学校的封面模板另做。

## v0.1.0（2026-12-07）

首个公开版本。原名 thesis-format，这个版本起更名为排版狗（paiban-gou），命令行从 `thesis-format` 改为 `paiban-gou`，Python 包从 `thesis_format` 改为 `paiban_gou`，旧命令不保留。

### 排版

- 输入可以是 Markdown 或格式很乱的 Word 初稿（`.docx`），输出是新的 `.docx`，原文件不改。同一份输入，每次输出一样。
- 目前支持北京印刷学院（bigc）硕士学位论文（专业学位）。其他学校只要在现有功能范围内，贡献一份配置即可加入。
- 覆盖摘要和 ABSTRACT、目录和图表清单、一到三级标题、正文、三线表、图题表题、公式和编号、脚注、结论、参考文献（悬挂缩进、上标引用）、附录、致谢、声明页；页面设置、分节、页眉、页码。
- Word 初稿在原文件的副本上改，保留图片、表格、公式、超链接、脚注、批注；图、表、公式按章重新编号，正文引用同步改，改动逐条列出。

### 检查

- `check` 可检查任何 `.docx`：格式、引用顺序和上标、图表公式编号、残留占位、声明页原文、本机字体；报告分「错误」「警告」「需人工核对」三级。
- 命令 `analyze`、`build`、`check`、`format` 及退出码，见 README。

### 作为 Skill 安装

- `SKILL.md` 和 `agents/openai.yaml` 在仓库根目录，对 AI 助手说「请将公开仓库 https://github.com/Flechazo-ran/paiban-gou 下载并安装为本地 Skill」即可安装。
- `SKILL.md` 开头有首次使用的自举步骤：确认能执行命令、找到 skill 目录、用 `uv run --project` 运行（或安装 uv，或用 `pip install`）、先运行 `paiban-gou --version`。
- `scripts/validate_skill.py`（只用标准库）和 CI 的 skill 任务检查上述结构。
- Claude Code、Codex、WorkBuddy、豆包的实测状态都是「待实测」，Codex 部分照官方文档写成，未实测。

### 示例

- `examples/demo/示例初稿.docx`：一份故意排得很乱的虚构初稿，由 `examples/demo/make_demo.py` 生成，可以直接拿来试。

### 已知限制

- LibreOffice 渲染只是回归基线，不能代替 Word 和 WPS 的人工验收；人工验收只在 WPS（macOS）里做过，没有在 Word 里验证过。完整列表见 README「已知限制」。
