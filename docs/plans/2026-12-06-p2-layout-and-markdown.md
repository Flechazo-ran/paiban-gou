# thesis-format P2：核心排版层与 Markdown 输入 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 用一份 Markdown 示例论文生成符合北京印刷学院硕士学位论文（专业学位）格式要求的 docx，生成的文件能被 python-docx 重新打开并通过最小自检，最后由用户在 WPS 里打开、更新域、逐项核对。

**Architecture:** `profile.py` 把学校的格式参数读成带校验的模型；`layout/` 是共用排版层（样式、分节、页眉页脚、目录域、三线表、图、公式、参考文献、声明页、脚注），只依赖 profile，不依赖输入格式（P3 的 Word 初稿也会用它）；`analyze/markdown_analyzer.py` 把 Markdown 解析成带角色的块并写成 `structure.json`；`build/from_markdown.py` 重新解析源文件，套用 `structure.json` 里的角色，从空白文档按配置生成 docx。公式转换只调用 P1 的 `latex_to_omml`：行间公式传 `display=True`，行内公式传 `display=False`。

**Tech Stack:** Python 3.10+、python-docx ≥ 1.2、lxml、pydantic ≥ 2、pyyaml、markdown-it-py 加 mdit-py-plugins（front matter、脚注、行内公式、属性）、pytest、uv。没有新增依赖：示例图片用标准库写 PNG，不需要 Pillow。

---

## 范围和前提

- 对应设计文档 `docs/specs/2026-12-05-thesis-format-design.md` 的 §3、§4、§5、§6 开头的 structure.json、§6.2、§7，以及路线图里的 P2。
- **不做**：`check`、`format` 子命令（P4）；Word 初稿的识别和副本修改（P3）；LaTeX 转 OMML 本身（P1，这里只调用）；SKILL.md、CI、LibreOffice 渲染测试（P4）。
- 开始前 P1 已经完成：`pyproject.toml`、`src/thesis_format/__init__.py`、带 `--version` 的 `cli.py`、`math/latex_to_omml.py`（`latex_to_omml(latex, display=True) -> <m:oMath>`，不支持的写法抛 `UnsupportedMath`，异常带 `node`、`latex`、`detail` 属性；P1 的 `cli.py` 里有 `build_parser()`，`--version` 打印 `thesis-format 0.1.0`）。
- 所有命令在仓库根目录 `./` 执行，用 `uv run …`。
- 每个任务结束提交一次。提交信息用英文、Conventional Commits 格式，结尾的 `Co-Authored-By` 行按路线图的共用约定写。
- 代码注释用英文，面向用户的提示和报错用中文。

### 这份计划的代码验证过什么、没验证什么

计划里的每一段代码都在 `mktemp -d` 建的临时目录里按任务顺序重放过：先按 P1 计划的文件搭出骨架（`pyproject.toml`、`cli.py`、冒烟测试取自 P1 计划，`math/` 下的三个文件取自 P1 重放目录里**真实的** `latex_to_omml.py` 和 `omml.py`），然后每个任务先只放测试、确认失败，再放实现、确认通过，再跑全量测试，再提交。重放时 269 个测试通过，另有 1 个可选的 schema 校验测试在没有 XSD 时跳过（其中 3 个是 P1 的冒烟测试，P1 自己的公式测试没有放进来）。故障注入的测试用 `fake_unsupported_math` 把 `latex_to_omml` 换成会抛 `UnsupportedMath` 的替身，其余全部走真实的 P1。最后用示例论文和长目录样例生成了 docx，python-docx 能重新打开，最小自检通过，没有警告。

额外的结构校验：用 ECMA-376 Transitional 的 `wml.xsd`（含公式的 `shared-math.xsd`，路径取自 P1 记录的 XSD 目录）校验了生成的文档、样式表、设置、页眉页脚和脚注，全部通过（页眉模板的 `mc:Ignorable` 属性按 Word 的做法先去掉）。这个校验在计划里是可选测试，没有 XSD 时跳过。

**没有验证的**：本机没有 Word 和 LibreOffice，没有渲染过任何一页。所以页面上的实际效果（段前距、制表位位置、线宽、两个声明是否同页、目录更新后的样子、TC 域在 WPS 里是否有效）全部没有验证过，凡是这类内容都标成了 **【需在 WPS 里人工核对】**，集中在最后一个任务的清单里。schema 校验通过只说明元素结构合法，不等于 Word 一定能打开，更不等于排出来对。

## 研究结论（设计文档里的两个待核假设）

### 1. 章标题在页首的段前 24 磅会不会被吞掉

设计文档 §3.3 第 16 条和 §7「章标题位置」要求所有章标题离页顶的距离一致。查到的情况：

- Word 对「页首段前距」的规则取决于分页是怎么来的。自然分页落到页首的段落，段前距会被忽略；手动分页符、分节符强制换页的，段前距保留。微软社区的回答者给过一条经验规则：「你自己造成的分页，Word 会保留段前距；Word 自己造成的分页，会忽略」，另一位回答者说「首页和分节符之后，段前距永远不会被忽略」。tips.net 的文章也列出「段落紧跟分节符」是保留段前距的情形。这些都是社区回答和第三方文章，不是微软的规范文档（[Space Before after a Section Break](https://learn.microsoft.com/en-us/answers/questions/4773434/space-before-after-a-section-break)，[Trying to suppress extra line spacing at top of page](https://learn.microsoft.com/en-us/answers/questions/4769760/trying-to-suppress-extra-line-spacing-at-top-of-pa)，[tips.net：Eliminating "Before Spacing" at the Top of a Page](https://wordribbon.tips.net/T008254_Eliminating_Before_Spacing_at_the_Top_of_a_Page.html)）。
- 兼容性选项里和这件事有关的有两个：
  - `w:suppressSpBfAfterPgBrk`（界面里叫「在硬分页符或分栏符后禁止段前距」，[OpenXML SDK 文档](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.suppressspacingbeforeafterpagebreak?view=openxml-3.0.1)）。它只管手动分页符和分栏符，**对分节符不起作用**。
  - 「禁止页首多余行距」（只出现在低版本兼容模式的选项列表里）。它只管行距，不管段前距。
- 本设计里每一章都是单独的「下一页」分节，所以按以上来源，Word 应该会保留 24 磅，**不需要设置任何兼容性选项**。计划里没有写 `suppressSpBfAfterPgBrk`，`settings.xml` 里只写 `compatibilityMode=15`。
- tips.net 那篇文章下有一条读者评论提醒：分节符前面如果还有一个独立的段落标记，会影响段前距是否保留。这是单个读者的经验，没有核实过，但做起来没有代价，所以已经照做：分节符写在本节最后一个内容段落里，不额外插空段落（`close_section` 里实现）。
- **没查到的**：①`compatibilityMode=15` 和 14 在页首段前距上有没有区别，没有找到官方说明；②WPS 的处理方式：搜了一次中文和英文的 WPS 说明，没有找到相关内容。这两条放进最后的人工检查点：四章首页的章标题离页眉线的距离要一样。如果不一样，记下是哪几章、差多少，再决定怎么办。已知的备选做法有：在标题样式里加框架（社区回答提到过这个办法）、改用 `pageBreakBefore`、给章标题单独的样式。

### 2. 图清单、表清单的条目会套用哪个样式

设计文档 §7 说用 `TOC \h \z \t "图题,1"` 时条目套用 `toc 1`，要求实测。查到的情况：

- `\t "样式名,级别"` 把指定样式的段落收进目录，并按给定的级别排；样式名要写样式的显示名，且要和样式表里完全一致（[Office Tooltips：TOC 开关](https://www.officetooltips.com/word/tips/table_of_figures_and_table_of_contents_switches.html)）。计划里图清单用的名字是配置里 `figure_caption.name`，两处同源。
- Word 的「图表目录」用的是另一个开关 `\c "Figure"`，条目套「Table of Figures」样式；只有 `\t` 的域按目录处理，一级条目套 `toc 1`。微软社区的版主说「目录和图表目录都是 TOC 域，区别在开关」，并且「域代码里没有 `\c` 就会更新成目录」（[Update Table of Figures replaces it with Table of Contents](https://learn.microsoft.com/en-us/answers/questions/5112043/update-table-of-figures-replaces-it-with-table-of)；[Creating two tables of contents with different formatting](https://learn.microsoft.com/en-us/answers/questions/5021848/creating-two-tables-of-contents-with-different-for)）。
- 结论：按来源推断，`\t "图题,1"` 的条目套 `toc 1`，格式和目录一级条目相同，符合规范 4.6。**这是推断，没有官方文档逐字确认，WPS 的行为更没有资料。** 人工检查点要看更新后条目的样式是不是「目录 1」。
- 另一个已知风险：`\t` 里「样式名,级别」的分隔符取决于系统的列表分隔符（中文 Windows 是逗号，有些区域设置是分号）。如果更新后清单是空的，在 WPS 里按 Alt+F9 看域代码，把逗号改成分号再更新一次，并把结果告诉我，那就要在配置里加一个分隔符选项。

### 3. 声明页的目录项：TC 域和 `\f` 开关

声明页的两个标题都不带大纲级别，目录里只要一项「独创性声明和学位论文授权使用声明」，办法是在声明页放一个 TC（目录条目）域，再让主目录收录 TC 域：

- TC 域写成 `{ TC "独创性声明和学位论文授权使用声明" \l 1 }`：引号里是条目文字，`\l 1` 是条目级别。域本身没有可见内容，计划里把它写成三个隐藏（`w:vanish`）的 run：begin、域代码、end。
- 主目录加 `\f` 开关：`TOC \o "1-3" \h \z \u \f`。`\o "1-3"` 收标题样式，`\u` 收带大纲级别的段落，`\f` 再收 TC 域，三者可以并用。依据：Word 2003 的 TOC 域说明（[documentation.help](https://documentation.help/MS-Office-Word-2003/worefTOCTableOfContents1.htm)）里 `\l` 是「从 TC 域建目录，只取指定级别」，微软技术社区里有人用的正是 `{ TOC \o "1-2" \f \h \z }` 加 `{ TC … \l 3 }`（[Table of contents - include only heading's numbering but excluding text](https://techcommunity.microsoft.com/discussions/word/table-of-contents---include-only-headings-numbering-but-excluding-text/3850564/replies/3853703)）。
- 不用 `\l` 作主目录的开关：`TOC \l 1-3` 的意思是「只从 TC 域建目录」，会把标题样式那部分丢掉。
- 页码取 TC 域所在的页，也就是声明页。
- **没有验证**：我手头没有官方文档逐字说明 `\f` 不带标识符时收录哪些 TC 域，也没有 WPS 是否识别 TC 域的资料。所以最后一个任务要求在 Word 和 WPS 里各把整个目录更新两次，核对声明只出现一项、全名正确、页码指向声明页。
- 退路：WPS 不认 TC 域的话，在 `schools/bigc/declaration.yaml` 里删掉第一个标题的 `toc_entry`，写上 `in_toc: true`，重新生成。那样目录里的声明显示为「独创性声明」，第一个标题变成一级标题，主目录域不再带 `\f`。两种写法都有测试。

### 4. 域上的 `w:dirty`

- ECMA-376 的 `CT_FldChar` 有 `dirty` 属性（类型 `ST_OnOff`）。用 P1 记录的 XSD 目录里的 `wml.xsd` 核实过：`fldCharType` 必填，`fldLock`、`dirty` 可选；带 `dirty="true"` 的目录域通过了 schema 校验。
- Word 是否认它：网上的说法不一致。[Stack Overflow 上「更新所有域」的回答](https://stackoverflow.com/questions/529607/dynamically-creating-office-open-xml-documents-update-all-fields-on-open)说把域标成 dirty，打开时就会更新；微软社区的一个提问（[The "dirty=true" attribute does not update the page numbers in the toc](https://learn.microsoft.com/en-us/answers/questions/491304/openxml-the-dirty-true-attribute-does-not-update-t)）里有回答说域没有 `w:dirty="true"` 时，即使全局设置打开了也不会更新，提问者却说 dirty 只显示出目录、没有更新页码。我没有 Word，没法验证。
- WPS 是否认它没有资料。
- 所以计划里的做法是两个机制都用：`settings.xml` 的 `updateFields` 加目录、图清单、表清单这三种域的 `w:dirty="true"`，成本很低。无论哪个生效，**用户都要手动更新域**（人工检查清单第 28 项记录两者在 WPS 里的实际表现）。

### 5. 引用角标：句子成分里的 `[n]` 不设上标

- 规则（你的决定）：`[n]` 紧跟在「文献」「参考文献」后面（中间允许有空格）时，是句子成分，不设上标，和正文同字号，如「文献[12]提出」「由文献[3,5]可知」；其余情况都设上标。正文、表格单元格、图题、表题、脚注用同一条规则。
- 依据：GB/T 7714-2015 第 10 章「参考文献标注法」的顺序编码制（10.1）。
- **条款号没有核实到，所以这里不写条款号。** 我在 `北京印刷学院研究生学位论文撰写规范/` 下的 GB/T 7714-2015 PDF 里核对过：这份 PDF 是扫描图片，没有文字层，我用 OCR 逐页读了一遍。OCR 读到的第 10.1 节有 10.1.1（序号置于方括号中）、10.1.2（同一处引用多篇文献，序号用逗号，连续序号用短横线；示例「裴伟[570,83]提出…」把序号放在人名后面作句子成分）、10.1.3（引文页码），但**没有找到**「角标」「上标」「句子成分」这类字样，也就是说「序号作句子成分时不写成角标」这条规则的原文我没有读到，示例里序号的字号也没法从扫描图上确认。OCR 对小字不可靠，可能漏读，所以结论是「没找到」，不是「标准里没有」。
- 学校的规范 4.7.8 要求引用序号「置于所引内容最后一个字的右上角，用小四号字体的上角标」，没有区分句子成分的情形。按你的决定，句子成分的情形以 GB/T 7714 为准。
- 触发条件只有「文献」「参考文献」两个词（`citations.SENTENCE_LEAD`）。「见[3]」「如[5]所示」这类仍设上标；`文献综述[2]` 中间有字，也设上标。要扩大范围，改这个常量和对应的测试。

### 6. 动手时发现的 python-docx 和 Markdown 解析器的行为

这些都已经写进代码，列在这里是为了你以后改代码时不要踩回去：

- python-docx 自带的空白模板带主题部件、`stylesWithEffects.xml`、缩略图和一堆引用主题字体的样式。`package.py` 自己写最小的几个部件再交给 python-docx，样式表整张重写，所以不存在主题字体。
- python-docx 的 `doc.add_section()` 会在末尾多插一个空段落，所以分节自己写 `sectPr`（`layout/sections.py`），再用 `Section(sectPr, doc.part)` 借用 python-docx 创建页眉页脚部件的能力。
- python-docx 没有脚注支持，`layout/footnotes.py` 自己写 `footnotes.xml` 并用 `Part` 挂上。
- python-docx 把样式名 `header` 显示成 `Header`（`style.name`），测试里用 `style_id` 比较。
- markdown-it-py 的 `attrs` 插件能解析图片后面的 `{#fig:id}`，但是 `$$ … $$ {#eq:id}` 在 `dollarmath` 里不是块公式，所以 `markdown_analyzer.py` 先把行间公式抽成占位符，同时保持行数不变，行号才不会错位。
- 竖线表格可以直接跟在 `Table:` 行后面，不需要空行，markdown-it 会让表格打断段落。
- lxml 的 `itertext()` 在 python-docx 的元素类上会把文字重复输出，所有取文字的地方用 `xmlutil.text_of`。

## 设计文档没写、这份计划替你定了的事

下表每一行都是一个决定。有异议的，改完对应的位置再重跑测试就行。

| # | 决定 | 原因 | 在哪里 |
|---|---|---|---|
| 1 | 声明页片段放在 `schools/bigc/declaration.yaml`，不是 `declaration.md` | §4 的目录树写 `declaration.md`，§5 又要求结构化片段，两处矛盾，按 §5 | `profile.declaration_file` |
| 2 | 目录里声明只出现一项「独创性声明和学位论文授权使用声明」：两个声明标题都用没有大纲级别的样式，在声明页放一个隐藏的 TC 域（级别 1），主目录加 `\f` 开关收录它。WPS 不认 TC 域时退回目录只显示「独创性声明」（`in_toc: true`） | 你的决定。目录是域，条目文字取自标题段落，只靠标题合不成一条 | `declaration.yaml` 的 `toc_entry`、`in_toc`，`fields.tc_field`，`toc.main_toc_instruction` |
| 3 | 页眉右侧：摘要页「摘要」，ABSTRACT 页「ABSTRACT」，目录页「目录」，图清单、表清单、主要符号说明各写自己的标题，各章写章名（不带「第N章」），结论写「结论」，附录写附录标题（没有标题时写「附录A」），声明页写「独创性声明和学位论文授权使用声明」 | 你确认过的口径；附录用标题而不是「附录A」是照「各章写章名不带编号」类推的，要改见 `_plan_parts` | `profile.parts`、`from_markdown._plan_parts` |
| 4 | 「小七」不支持 | Word 和 WPS 的号数表到「八号」为止，其中没有「小七」，写了会报错 | `FONT_SIZE_PT` |
| 5 | 「附录A」那一行和下面的标题行之间是 42 磅（18 磅段后加 24 磅段前） | 规范原文优先：所有标题类段落都是段前 24 磅、段后 18 磅，两行各自照做，所以中间空得比较多。看着太松再改 | `styles.appendix_title` |
| 6 | 附录正文在「五号宋体、固定行距 16 磅」之外，保留首行缩进 2 字符、两端对齐 | 规范没写附录正文的缩进 | `styles.appendix_body` |
| 7 | 行间公式段前段后各 6 磅 | 规范只说「与周围文字留有足够的空间」，没给数 | `styles.equation` |
| 8 | 「表格下方与正文空一行」用「表后正文」样式（段前 20 磅）实现，只在表格后面紧跟正文段落时用 | 表格本身没有段后距；不允许插空段落 | `ThesisBodyAfterTable` |
| 9 | 表内文字居中；表头不加粗 | 规范只说五号字、三线表 | `styles.table_text` |
| 10 | Markdown 多行表头的写法：`{#tbl:id header=2}`，单元格写 `<` 并入左边、`^` 并入上边 | §6.2 只说「竖线表格」，竖线表格只有一行表头，示例论文需要多行表头 | `markdown_analyzer._merge_header_cells` |
| 11 | 「# 主要符号说明」标题的角色是 `heading_1`，靠「后面紧跟 `symbol_table`」识别，不计入章编号 | §6 的角色清单里没有给这个标题的角色，不新增角色 | `numbering.is_symbol_heading` |
| 12 | 参考文献写了 `[n]` 就必须等于顺序号 | 编号由程序按顺序生成，写错的编号只会让作者以为文献顺序是对的 | `markdown_analyzer.validate` |
| 13 | 超宽公式用估算宽度判断 | 没有渲染器量不出实际宽度 | `equations.estimate_width_mm` |
| 14 | Markdown 里 front matter 摘要、关键词的 `index` 是「键所在行 + 段序号」 | 它们没有自己的行 | `markdown_analyzer._front_matter_blocks` |
| 15 | 目录条目的超链接样式 `Hyperlink` 定义成「和正文一样」，不是蓝色下划线 | 目录域带 `\h`，更新后每个条目都是超链接，Word 默认的样式会让目录变蓝 | `styles.build_styles` |
| 16 | 分节顺序、页眉顺序按配置的 `front_order`、`back_order`，不按 Markdown 里的先后 | §5 说前后置部分的顺序由配置决定 | `profile.front_order` |
| 17 | 含行内公式的正文段落，行距是「最小值 20 磅」，其余正文段落仍是固定 20 磅 | 你的决定。用派生样式 `ThesisBodyMath` 等实现，不在段落上加直接格式；转不了的公式是红色文字，不算公式 | `styles.build_styles`、`from_markdown._text_paragraph` |
| 18 | 主要符号说明表按符号的英文字母顺序排序，整行一起移动，不分大小写，`$\alpha$` 按 alpha 排 | 规范 3.4。排序在 build 时做，Markdown 里按什么顺序写都可以 | `from_markdown._symbol_key` |
| 19 | `analyze`、`build` 拒绝把输出写到输入文件上（含符号链接和另一种写法），原文件不动 | 审核意见：`-o thesis.md` 会毁掉原稿 | `errors.refuse_overwrite` |
| 20 | 标题里写引用是错误，不是警告：analyze 报「第 N 行：各级标题里不能有引用标注」并且不生成 `structure.json` | 设计文档 §3.2 说各级标题里不能有引用；表题里的引用是允许的，会正常设成上标 | `markdown_analyzer._check_inline` |
| 21 | 摘要段落的 `index` 是真实的文件行号 | 审核意见：人和工具靠它定位 | `markdown_analyzer._paragraph_lines` |
| 22 | `lists`、`abstract`、`keywords` 的类型错误先校验，报中文错误和行号 | 审核意见 | `markdown_analyzer._front_matter_blocks` |
| 23 | 图题、表题保留行内内容：斜体、行内公式都渲染，不再原样输出 `$`、`*` | 审核意见：物理量符号常出现在图题表题里 | `from_markdown._caption` |
| 24 | 引用角标：`[n]` 紧跟在「文献」「参考文献」后面（可有空格）时不设上标，其余设上标；正文、表格单元格、图题、表题、脚注用同一条规则 | 你的决定，依据 GB/T 7714-2015 顺序编码制的标注规则，见研究结论第 5 条。示例论文里「文献[12]方法」保持正文字号 | `citations.split_citations` |
| 25 | 脚注支持加粗、斜体、行内代码、行内公式；不支持脚注里再放脚注和图片（analyze 报错）；多个段落用空格连起来；脚注里的 `[n]` 和正文同一条规则 | 审核意见：脚注可能含公式 | `footnotes.py`、`inline.py` |
| 26 | 参考文献下用 `- [1] …` 列表写法时，去掉 `[n]` 并纳入顺序校验（不是禁止） | 作者两种写法都会用；去掉再校验，比报错更省事，也不会出现两个编号 | `markdown_analyzer._reference_entries` |
| 27 | 图片高度也限制：不超过版心高度减去图前后间距和两行图题，等比缩放 | 审核意见：竖长图会被裁切，或者图和图题被拆到两页 | `figures.max_figure_size_mm` |
| 28 | 紧挨着的两张超宽公式表格之间用 1 磅高的段落隔开 | Word 会合并相邻的表格，我没法验证，保留段落但不撑出整行空白 | `ThesisEquationGap` |
| 29 | 目录、图清单、表清单的域带 `w:dirty="true"` | 见研究结论第 4 条 | `fields.complex_field` |

## 文件结构

```
schools/bigc/
  profile.yaml                    bigc 的全部格式参数（设计文档 §3.2）
  declaration.yaml                声明页的结构化片段
src/thesis_format/
  profile.py                      配置模型、单位换算、加载与报错（键路径 + 行号）
  structure.py                    structure.json 的模型、读写、sha256 校验
  errors.py                       MarkdownError、BuildError、refuse_overwrite
  report.py                       BuildWarning
  analyze/markdown_analyzer.py    Markdown -> 带角色的块 -> structure.json；套用角色
  layout/                         共用排版层，只依赖 profile
    xmlutil.py                    造 OOXML 元素的小工具
    package.py                    空白文档、确定性保存
    styles.py                     整张样式表
    settings.py                   settings.xml
    sections.py  fields.py        分节、页码格式、页眉页脚；域
    toc.py                        目录域、图清单、表清单
    tables.py                     三线表
    figures.py                    图和题注
    equations.py                  公式版式、宽度估算、转不了的公式回退
    citations.py                  引用角标的识别
    references.py                 参考文献条目
    declaration.py                声明页
    footnotes.py                  脚注部件
  build/
    numbering.py                  标题、图、表、公式的自动编号
    inline.py                     行内内容 -> run
    from_markdown.py              从 Markdown 生成 docx
    selfcheck.py                  最小自检
  cli.py                          analyze、build 子命令
examples/bigc-sample/
  thesis.md                       示例论文（提交）
  make_images.py                  生成示例图片（提交）；figures/ 和 out/ 不提交
  make_long_toc.py                生成目录超过两页的样例（提交），用于人工检查
tests/
  conftest.py                     公用 fixture：示例论文构建、小 Markdown 构建、故障注入用的公式替身
  test_real_math_integration.py   用真实 P1 从命令行走到解包核对
  test_package_relations.py       关系 id 和内容类型
  test_schema_validation.py       可选：XSD 校验
  test_*.py                       每个模块一份
```

---


## Tasks

### Task 1: 测试公用文件和示例图片脚本

P2 的测试要用到三样公用的东西：示例图片、`tests/conftest.py` 里的公用 fixture、被 git 忽略的输出目录。图片由脚本生成，不提交二进制文件。脚本只用标准库写 PNG，所以不需要给项目加 Pillow 依赖。

`conftest.py` 里有三个 fixture 要先说明：`built_sample` 会把示例论文走完 analyze 和 build，整个测试会话只做一次；`fake_unsupported_math` 把 `latex_to_omml` 换成一个遇到 `\unsupportedcmd` 就抛 `UnsupportedMath` 的替身，这样测试不依赖 P1 到底支持哪些命令；`make_figures` 生成示例图片。`built_sample` 引用的模块在后面的任务里才会出现，所以它在函数里才导入，当前任务不会触发它。

**Files:**
- Create: `tests/conftest.py`
- Create: `tests/test_make_images.py`
- Create: `examples/bigc-sample/make_images.py`
- Modify: `.gitignore`

- [ ] **Step 1: 确认 P1 可用**

先确认 P1 的成果可用。下面三条命令都不应该报错：

```bash
cd .
git status --short
uv sync
uv run pytest -q
uv run python -c "from thesis_format.math.latex_to_omml import latex_to_omml, UnsupportedMath; print(latex_to_omml('x^2').tag)"
```

预期：`git status --short` 没有输出（工作区干净），`pytest` 全部通过，最后一条打印出以 `}oMath` 结尾的标签。任何一条失败，先回去修 P1，不要在这份计划里绕过去。

- [ ] **Step 2: 写失败的测试**

把下面的文件原样写入：`tests/conftest.py`、`tests/test_make_images.py`。

**`tests/conftest.py`**

```python
import importlib.util
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]


@pytest.fixture(scope="session")
def root() -> Path:
    return ROOT


def _load_make_images():
    path = ROOT / "examples" / "bigc-sample" / "make_images.py"
    spec = importlib.util.spec_from_file_location("make_images", path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


@pytest.fixture()
def fake_unsupported_math(monkeypatch):
    """Make ``\\unsupportedcmd`` fail like an unsupported LaTeX command, whatever P1 supports."""
    from thesis_format.layout import equations

    real = equations.latex_to_omml

    class Unsupported(equations.UnsupportedMath):
        def __init__(self, latex, node):  # bypass P1's constructor signature (node, latex, detail)
            Exception.__init__(self, f"unsupported {node}")
            self.latex, self.node = latex, node

    def fake(latex, display=True):
        if "unsupportedcmd" in latex:
            raise Unsupported(latex, "unsupportedcmd")
        return real(latex, display=display)

    monkeypatch.setattr(equations, "latex_to_omml", fake)


FRONT = """---
abstract: 摘要内容。
keywords: 甲；乙
abstract_en: Abstract text.
keywords_en: a; b
---
"""


@pytest.fixture()
def md_file(tmp_path):
    """``md_file(body)`` writes ``t.md`` (6 lines of front matter, a blank line, then ``body``)."""

    def make(body: str, front: str = FRONT, name: str = "t.md") -> Path:
        path = tmp_path / name
        path.write_text(front + "\n" + body, encoding="utf-8")
        return path

    return make


@pytest.fixture()
def build_md(tmp_path):
    """``build_md(path)`` runs analyze and build; returns ``(docx path, BuildResult)``."""
    from thesis_format.analyze.markdown_analyzer import analyze_markdown
    from thesis_format.build.from_markdown import build_from_markdown
    from thesis_format.profile import load_profile

    def run(path: Path):
        analyze_markdown(path, tmp_path / "s.json")
        result = build_from_markdown(tmp_path / "s.json", load_profile("bigc"), tmp_path / "o.docx")
        return tmp_path / "o.docx", result

    return run


@pytest.fixture(scope="session")
def write_png():
    return _load_make_images().write_png


@pytest.fixture(scope="session")
def make_figures():
    """Callable ``make_figures(dir)`` that writes the sample figures into ``dir``."""
    return _load_make_images().main


@pytest.fixture(scope="session")
def built_sample(tmp_path_factory, root):
    """The sample thesis analyzed and built once per test session."""
    import shutil

    from thesis_format.analyze.markdown_analyzer import analyze_markdown
    from thesis_format.build.from_markdown import build_from_markdown
    from thesis_format.profile import load_profile

    work = tmp_path_factory.mktemp("sample")
    shutil.copy(root / "examples/bigc-sample/thesis.md", work / "thesis.md")
    _load_make_images().main(work / "figures")
    analyze_markdown(work / "thesis.md", work / "structure.json")
    profile = load_profile("bigc")
    result = build_from_markdown(work / "structure.json", profile, work / "thesis.docx")
    return work, profile, result
```

**`tests/test_make_images.py`**

```python
import struct

from docx.image.image import Image


def test_sample_figures_are_valid_pngs(tmp_path, make_figures):
    make_figures(tmp_path / "figures")
    system = (tmp_path / "figures" / "fig-system.png").read_bytes()
    assert system[:8] == b"\x89PNG\r\n\x1a\n"
    assert struct.unpack(">II", system[16:24]) == (640, 360)
    result = Image.from_file(str(tmp_path / "figures" / "fig-result.png"))  # python-docx can read it
    assert (result.px_width, result.px_height) == (1600, 900)


def test_write_png_makes_the_requested_size(tmp_path, write_png):
    write_png(tmp_path / "a.png", 7, 5)
    assert struct.unpack(">II", (tmp_path / "a.png").read_bytes()[16:24]) == (7, 5)
```

- [ ] **Step 3: 运行测试，确认失败**

Run: `uv run pytest tests/test_make_images.py -q`
Expected: FAIL，`FileNotFoundError: [Errno 2] No such file or directory: 'examples/bigc-sample/make_images.py'`

- [ ] **Step 4: 写实现**

把示例图片和生成的输出目录加进 `.gitignore`（追加两行）：

```bash
printf 'examples/bigc-sample/figures/\nexamples/bigc-sample/out/\n' >> .gitignore
```

把下面的文件原样写入：`examples/bigc-sample/make_images.py`。

**`examples/bigc-sample/make_images.py`**

```python
"""Generate the sample figures (plain PNG files, standard library only).

Usage: python make_images.py [output-dir]   (default: ./figures)
"""
import struct
import sys
import zlib
from pathlib import Path


def write_png(path: Path, width: int, height: int, rgb=(70, 130, 180)) -> None:
    """Write a width x height PNG with a simple diagonal gradient."""
    rows = []
    for y in range(height):
        row = bytearray([0])  # filter type 0
        for x in range(width):
            shade = (x + y) * 60 // (width + height)
            row += bytes(min(255, c + shade) for c in rgb)
        rows.append(bytes(row))
    raw = b"".join(rows)

    def chunk(kind: bytes, data: bytes) -> bytes:
        body = kind + data
        return struct.pack(">I", len(data)) + body + struct.pack(">I", zlib.crc32(body) & 0xFFFFFFFF)

    png = (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
        + chunk(b"IDAT", zlib.compress(raw, 9))
        + chunk(b"IEND", b"")
    )
    path.write_bytes(png)


def main(out: Path) -> None:
    out.mkdir(parents=True, exist_ok=True)
    write_png(out / "fig-system.png", 640, 360, (70, 130, 180))
    write_png(out / "fig-result.png", 1600, 900, (180, 100, 70))  # wider than the text block


if __name__ == "__main__":
    main(Path(sys.argv[1]) if len(sys.argv) > 1 else Path("figures"))
```

- [ ] **Step 5: 运行测试，确认通过**

Run: `uv run pytest tests/test_make_images.py -q`
Expected: `2 passed`

再跑一遍全量测试，确认没有破坏前面的任务：

Run: `uv run pytest -q`
Expected: 全部通过，没有 `failed` 和 `error`（没有设置 `OOXML_XSD_DIR` 时有 1 个 `skipped`）

- [ ] **Step 6: 提交**


```bash
git add .gitignore tests/conftest.py tests/test_make_images.py examples/bigc-sample/make_images.py
git commit -m "test: add shared fixtures and a stdlib PNG generator for the sample figures" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```


### Task 2: 学校配置：单位换算、pydantic 模型、bigc 的 profile.yaml

对应设计文档 §5 和 §3.2。这个任务做三件事：

- `profile.py`：号数表（初号～八号，小初～小六；Word 和 WPS 里没有「小七」，写了会报错）、长度换算（mm、cm、pt、磅、字符）、pydantic 模型。加载 YAML 时校验，出错报出键的完整路径和行号。
- `schools/bigc/profile.yaml`：§3.2 的全部参数。
- `schools/bigc/declaration.yaml`：声明页的结构化片段（标题、正文段落、带制表位和空白的签名行），文字逐字取自学校模板，已和模板 PDF 的文字逐字比对过。第一个标题带 `toc_entry`：目录里声明页只出现一项，由一个隐藏的 TC 域提供（见 Task 6、Task 9）。`in_toc: true` 是 WPS 不认 TC 域时的退路，两者不能同时写。

要点：
- 字符单位（`2字符`）要拿到字号才能换算成 twips：2 字符的小四 = 24 磅 = 480 twips。
- 制表位超出版心宽度、编号格式里写了不存在的占位符、参考文献档位顺序不对，都会在加载时报错。
- 版心宽度 = 页宽 − 左右边距 − 装订线 = 150 mm，由 `Page.text_width` 算出，页眉右制表位和目录前导符制表位都写 `150mm`，加载时校验不超过它。
- 附录标题行（`appendix_title`）的段前段后和其他标题一样，24 磅和 18 磅，照规范原文。
- `schools_dir()` 先找包内的 `thesis_format/schools`，再找源码仓库根目录的 `schools/`。P4 做发布时要在 `pyproject.toml` 里把 `schools/` 打进 wheel（hatch 的 `force-include`），这里不做。

**Files:**
- Create: `src/thesis_format/profile.py`
- Create: `schools/bigc/profile.yaml`
- Create: `schools/bigc/declaration.yaml`
- Test: `tests/test_profile.py`

- [ ] **Step 1: 写失败的测试**

把下面的文件原样写入：`tests/test_profile.py`。

**`tests/test_profile.py`**

```python
from pathlib import Path

import pytest

from thesis_format.profile import (
    FONT_SIZE_PT,
    Length,
    ProfileError,
    load_profile,
    parse_font_size,
    parse_length,
    schools_dir,
)


def test_font_size_table_is_complete():
    assert FONT_SIZE_PT == {
        "初号": 42, "小初": 36, "一号": 26, "小一": 24, "二号": 22, "小二": 18,
        "三号": 16, "小三": 15, "四号": 14, "小四": 12, "五号": 10.5, "小五": 9,
        "六号": 7.5, "小六": 6.5, "七号": 5.5, "八号": 5,
    }


@pytest.mark.parametrize(
    "text,expected",
    [("小四", 12), ("三号", 16), ("五号", 10.5), ("12pt", 12), ("10.5磅", 10.5), (9, 9)],
)
def test_parse_font_size(text, expected):
    assert parse_font_size(text) == expected


@pytest.mark.parametrize("bad", ["小七", "四号字", "12.3pt", "0pt", None])
def test_parse_font_size_rejects(bad):
    with pytest.raises(ValueError):
        parse_font_size(bad)


@pytest.mark.parametrize(
    "text,twips",
    [("25mm", 1417), ("150mm", 8504), ("0.5pt", 10), ("20磅", 400), ("0.64cm", 363), ("30mm", 1701)],
)
def test_length_to_twips(text, twips):
    assert parse_length(text).twips() == twips


def test_char_length_needs_font_size():
    two = parse_length("2字符")
    assert two == Length(2, "char")
    assert two.twips(12) == 480  # 2 chars of 小四 = 24 pt = 480 twips
    assert two.twips(10.5) == 420
    with pytest.raises(ValueError):
        two.twips()


@pytest.mark.parametrize("bad", ["25", "25 inch", 25, "mm"])
def test_parse_length_rejects(bad):
    with pytest.raises(ValueError):
        parse_length(bad)


def test_load_bigc():
    p = load_profile("bigc")
    assert p.page.text_width.mm() == pytest.approx(150)
    assert p.twips(p.page.margin_top) == 1701
    assert p.twips(p.page.gutter) == 567
    assert p.styles["heading_1"].size == 16
    assert p.styles["body"].line == Length(20, "pt")
    assert p.twips(p.styles["body"].first_line, "body") == 480
    assert p.references.tier_index(9) == 0
    assert p.references.tier_index(10) == 1
    assert p.references.tier_index(99) == 1
    assert p.references.tier_index(100) == 2
    assert [f.kind for f in p.declaration.fragments][:2] == ["title", "para"]


def _write_variant(tmp_path: Path, old: str, new: str) -> Path:
    src = schools_dir() / "bigc"
    for f in ("profile.yaml", "declaration.yaml"):
        text = (src / f).read_text(encoding="utf-8")
        if f == "profile.yaml":
            assert old in text
            text = text.replace(old, new, 1)
        (tmp_path / f).write_text(text, encoding="utf-8")
    return tmp_path / "profile.yaml"


def test_error_names_key_and_line(tmp_path):
    path = _write_variant(tmp_path, "margin_top: 30mm", "margin_top: 30")
    with pytest.raises(ProfileError) as info:
        load_profile(path)
    issue = info.value.issues[0]
    assert issue.key == "page.margin_top"
    assert issue.line == 10
    assert "profile.yaml:10: page.margin_top" in str(info.value)


def test_error_on_bad_font_size(tmp_path):
    path = _write_variant(tmp_path, "size: 三号, font: heading, align: center, line: single, before: 24pt, after: 18pt, outline_level: 1", "size: 三号字, font: heading, align: center, line: single, before: 24pt, after: 18pt, outline_level: 1")
    with pytest.raises(ProfileError) as info:
        load_profile(path)
    assert info.value.issues[0].key == "styles.heading_1.size"


def test_error_on_unknown_key_and_missing_key(tmp_path):
    path = _write_variant(tmp_path, "gutter: 10mm", "gutter: 10mm\n  gutterr: 1mm")
    with pytest.raises(ProfileError) as info:
        load_profile(path)
    assert any(i.key == "page.gutterr" and i.message == "不认识的键" for i in info.value.issues)

    path = _write_variant(tmp_path, "  gutter: 10mm\n", "")
    with pytest.raises(ProfileError) as info:
        load_profile(path)
    assert any(i.key == "page.gutter" and i.message == "缺少必填项" for i in info.value.issues)


def test_tab_beyond_text_width_is_rejected(tmp_path):
    path = _write_variant(tmp_path, "tabs: [{pos: 150mm, align: right}], clear_tabs", "tabs: [{pos: 160mm, align: right}], clear_tabs")
    with pytest.raises(ProfileError) as info:
        load_profile(path)
    assert "版心宽度" in str(info.value)


def test_numbering_placeholder_check(tmp_path):
    path = _write_variant(tmp_path, 'figure: "图{chapter}-{n}"', 'figure: "图{chap}-{n}"')
    with pytest.raises(ProfileError) as info:
        load_profile(path)
    assert info.value.issues[0].key == "numbering"


def test_declaration_title_cannot_use_both_toc_entry_and_in_toc(tmp_path):
    src = schools_dir() / "bigc"
    (tmp_path / "profile.yaml").write_text((src / "profile.yaml").read_text(encoding="utf-8"), encoding="utf-8")
    text = (src / "declaration.yaml").read_text(encoding="utf-8")
    old = "{kind: title, text: 独创性声明, toc_entry: 独创性声明和学位论文授权使用声明}"
    assert old in text
    (tmp_path / "declaration.yaml").write_text(text.replace(old, old[:-1] + ", in_toc: true}"), encoding="utf-8")
    with pytest.raises(ProfileError, match="只能选一个"):
        load_profile(tmp_path / "profile.yaml")


def test_declaration_toc_entry_property():
    assert load_profile("bigc").declaration_toc_entry == "独创性声明和学位论文授权使用声明"
```

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest tests/test_profile.py -q`
Expected: FAIL，`ModuleNotFoundError: No module named 'thesis_format.profile'`

- [ ] **Step 3: 写实现**

把下面的文件原样写入：`src/thesis_format/profile.py`、`schools/bigc/profile.yaml`、`schools/bigc/declaration.yaml`。

**`src/thesis_format/profile.py`**

```python
"""School profile: pydantic models, unit conversion and YAML loading.

Units
-----
* Font sizes: Chinese size names (``小四``) or points (``12pt`` / ``12磅``).
* Lengths: ``mm``, ``cm``, ``pt`` (``磅``) and ``字符`` (characters, which depend
  on the font size of the paragraph that uses them).
"""
from __future__ import annotations

import re
import string
from dataclasses import dataclass
from pathlib import Path
from typing import Annotated, Literal, Optional, Union

import yaml
from pydantic import (
    BaseModel,
    ConfigDict,
    PlainValidator,
    ValidationError,
    model_validator,
)

# ---------------------------------------------------------------------------
# Units
# ---------------------------------------------------------------------------

#: Chinese font size names -> points. This is the complete Word/WPS table.
FONT_SIZE_PT: dict[str, float] = {
    "初号": 42.0,
    "小初": 36.0,
    "一号": 26.0,
    "小一": 24.0,
    "二号": 22.0,
    "小二": 18.0,
    "三号": 16.0,
    "小三": 15.0,
    "四号": 14.0,
    "小四": 12.0,
    "五号": 10.5,
    "小五": 9.0,
    "六号": 7.5,
    "小六": 6.5,
    "七号": 5.5,
    "八号": 5.0,
}

_LENGTH_RE = re.compile(r"^\s*(-?\d+(?:\.\d+)?)\s*(mm|cm|pt|磅|字符)\s*$")
_PT_RE = re.compile(r"^\s*(\d+(?:\.\d+)?)\s*(?:pt|磅)?\s*$")


@dataclass(frozen=True)
class Length:
    """A length with its original unit. ``char`` needs a font size to resolve."""

    value: float
    unit: str  # "mm" | "cm" | "pt" | "char"

    def pt(self, font_pt: float | None = None) -> float:
        if self.unit == "mm":
            return self.value * 72.0 / 25.4
        if self.unit == "cm":
            return self.value * 72.0 / 2.54
        if self.unit == "pt":
            return self.value
        if font_pt is None:
            raise ValueError("字符单位需要知道字号才能换算")
        return self.value * font_pt

    def twips(self, font_pt: float | None = None) -> int:
        return int(round(self.pt(font_pt) * 20))

    def mm(self) -> float:
        if self.unit == "char":
            raise ValueError("字符单位不能换算成毫米")
        return self.pt() * 25.4 / 72.0

    @property
    def is_chars(self) -> bool:
        return self.unit == "char"


def parse_length(value: object) -> Length:
    if isinstance(value, Length):
        return value
    if not isinstance(value, str):
        raise ValueError(f"长度要写成带单位的字符串，例如 '25mm'，收到 {value!r}")
    m = _LENGTH_RE.match(value)
    if not m:
        raise ValueError(f"无法识别的长度 {value!r}，可用单位：mm、cm、pt、磅、字符")
    unit = {"磅": "pt", "字符": "char"}.get(m.group(2), m.group(2))
    return Length(float(m.group(1)), unit)


def parse_font_size(value: object) -> float:
    """Return the font size in points (always a multiple of 0.5)."""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        pt = float(value)
    elif isinstance(value, str) and value.strip() in FONT_SIZE_PT:
        pt = FONT_SIZE_PT[value.strip()]
    elif isinstance(value, str) and _PT_RE.match(value):
        pt = float(_PT_RE.match(value).group(1))
    else:
        raise ValueError(
            f"无法识别的字号 {value!r}，可写号数（初号～八号、小初～小六）或 '12pt'"
        )
    if pt <= 0 or (pt * 2) % 1 != 0:
        raise ValueError(f"字号必须是 0.5 磅的整数倍，收到 {pt}")
    return pt


def parse_line_spacing(value: object) -> Union[Literal["single"], Length]:
    if value == "single":
        return "single"
    length = parse_length(value)
    if length.unit == "char":
        raise ValueError("行距不能用字符作单位")
    return length


LengthT = Annotated[Length, PlainValidator(parse_length)]
FontSizeT = Annotated[float, PlainValidator(parse_font_size)]
LineSpacingT = Annotated[
    Union[Literal["single"], Length], PlainValidator(parse_line_spacing)
]


# ---------------------------------------------------------------------------
# Models
# ---------------------------------------------------------------------------


class _Model(BaseModel):
    model_config = ConfigDict(extra="forbid", arbitrary_types_allowed=True)


class Page(_Model):
    width: LengthT
    height: LengthT
    margin_top: LengthT
    margin_bottom: LengthT
    margin_left: LengthT
    margin_right: LengthT
    gutter: LengthT
    header_distance: LengthT
    footer_distance: LengthT

    @property
    def text_width(self) -> Length:
        mm = (
            self.width.mm()
            - self.margin_left.mm()
            - self.margin_right.mm()
            - self.gutter.mm()
        )
        return Length(mm, "mm")


class Fonts(_Model):
    cjk_body: str
    cjk_heading: str
    latin: str
    math: str


class HeaderCfg(_Model):
    left_text: str
    right_tab: LengthT
    border: LengthT
    max_right_chars: int


class PageNumbers(_Model):
    front_format: Literal["upperRoman", "lowerRoman", "decimal"]
    body_format: Literal["upperRoman", "lowerRoman", "decimal"]


class PartTitles(_Model):
    title: str
    header: Optional[str] = None

    @property
    def header_text(self) -> str:
        return self.header if self.header is not None else self.title


class Labels(_Model):
    keywords: str
    keywords_en: str
    keywords_sep: str
    keywords_en_sep: str


class Numbering(_Model):
    chapter: str
    section: str
    subsection: str
    heading_separator: str
    figure: str
    table: str
    equation: str
    equation_ref: str
    appendix: str
    caption_separator: str

    @model_validator(mode="after")
    def _check_placeholders(self):
        allowed = {
            "chapter": {"n"},
            "section": {"chapter", "n"},
            "subsection": {"chapter", "section", "n"},
            "figure": {"chapter", "n"},
            "table": {"chapter", "n"},
            "equation": {"chapter", "n"},
            "equation_ref": {"number"},
            "appendix": {"letter"},
        }
        for key, names in allowed.items():
            fmt = getattr(self, key)
            used = {f for _, f, _, _ in string.Formatter().parse(fmt) if f}
            if not used <= names:
                raise ValueError(
                    f"numbering.{key} 里只能用占位符 {sorted(names)}，收到 {sorted(used - names)}"
                )
        return self


class TabStop(_Model):
    pos: LengthT
    align: Literal["left", "center", "right"] = "left"
    leader: Literal["none", "dot"] = "none"


class StyleSpec(_Model):
    name: str
    kind: Literal["paragraph", "character"] = "paragraph"
    font: Literal["body", "heading"] = "body"
    size: FontSizeT
    bold: bool = False
    superscript: bool = False
    align: Literal["left", "center", "right", "justify"] = "left"
    line: LineSpacingT = "single"
    before: LengthT = Length(0, "pt")
    after: LengthT = Length(0, "pt")
    first_line: Optional[LengthT] = None
    left_indent: Optional[LengthT] = None
    outline_level: Optional[int] = None  # 1..3, written as w:outlineLvl 0..2
    keep_next: bool = False
    keep_lines: bool = False
    tabs: list[TabStop] = []
    clear_tabs: list[LengthT] = []

    @model_validator(mode="after")
    def _check(self):
        if self.outline_level is not None and not 1 <= self.outline_level <= 9:
            raise ValueError("outline_level 取 1～9")
        return self


class RefTier(_Model):
    up_to: Optional[int] = None  # None = every larger number
    indent: LengthT


class References(_Model):
    label: str
    tiers: list[RefTier]

    @model_validator(mode="after")
    def _check(self):
        if not self.tiers or self.tiers[-1].up_to is not None:
            raise ValueError("最后一档的 up_to 必须留空（表示其余所有编号）")
        ups = [t.up_to for t in self.tiers[:-1]]
        if any(u is None for u in ups) or ups != sorted(ups):
            raise ValueError("up_to 必须从小到大，且只有最后一档可以留空")
        used = {f for _, f, _, _ in string.Formatter().parse(self.label) if f}
        if used != {"n"}:
            raise ValueError("references.label 必须且只能包含 {n}")
        return self

    def tier_index(self, n: int) -> int:
        for i, tier in enumerate(self.tiers):
            if tier.up_to is None or n <= tier.up_to:
                return i
        raise AssertionError("unreachable")


class TableCfg(_Model):
    top_rule: LengthT
    header_rule: LengthT
    bottom_rule: LengthT
    space_after: LengthT
    symbol_widths: list[LengthT]


class EquationCfg(_Model):
    wide_threshold: LengthT
    est_char_width: LengthT
    table_widths: list[LengthT]


class TocCfg(_Model):
    levels: int
    placeholder: str
    list_placeholder: str
    update_fields_on_open: bool = True


class DeclTitle(_Model):
    kind: Literal["title"]
    text: str
    #: when set, a hidden TC field with this text and level 1 is written after the
    #: title, so the main TOC (``\f`` switch) lists the declaration page as one entry
    toc_entry: Optional[str] = None
    #: fallback when the application ignores TC fields: make this title an outline-level
    #: heading (the TOC then lists its own text). Not combinable with ``toc_entry``.
    in_toc: bool = False

    @model_validator(mode="after")
    def _exclusive(self):
        if self.in_toc and self.toc_entry:
            raise ValueError("in_toc 和 toc_entry 只能选一个")
        return self


class DeclPara(_Model):
    kind: Literal["para"]
    text: str


class DeclLine(_Model):
    kind: Literal["line"]
    text: str  # "\t" moves to the next tab stop
    space_before: LengthT = Length(0, "pt")
    tabs: list[TabStop] = []


class Declaration(_Model):
    fragments: list[Union[DeclTitle, DeclPara, DeclLine]]


PART_KEYS = (
    "abstract",
    "abstract_en",
    "toc",
    "figures",
    "tables",
    "symbols",
    "references",
    "acknowledgement",
    "declaration",
    "conclusion",
)
STYLE_KEYS = (
    "normal", "heading_1", "heading_2", "heading_3", "toc_title", "toc_1",
    "toc_2", "toc_3", "body", "keywords", "appendix_body", "figure",
    "figure_caption", "table_caption", "table_text", "equation",
    "equation_cell", "equation_number", "reference", "appendix_title",
    "header", "footer", "footnote_text", "footnote_ref", "decl_title",
    "decl_body", "decl_line",
)
FRONT_PARTS = ("abstract", "abstract_en", "toc", "figures", "tables", "symbols")
BACK_PARTS = ("references", "appendix", "acknowledgement", "declaration")


class Profile(_Model):
    school: str
    name: str
    page: Page
    fonts: Fonts
    header: HeaderCfg
    page_numbers: PageNumbers
    parts: dict[str, PartTitles]
    front_order: list[str]
    back_order: list[str]
    labels: Labels
    numbering: Numbering
    styles: dict[str, StyleSpec]
    references: References
    table: TableCfg
    equation: EquationCfg
    toc: TocCfg
    declaration_file: str
    declaration: Optional[Declaration] = None  # filled in by load_profile

    @model_validator(mode="after")
    def _check(self):
        missing = [k for k in PART_KEYS if k not in self.parts]
        if missing:
            raise ValueError(f"parts 缺少 {missing}")
        extra = [k for k in self.parts if k not in PART_KEYS]
        if extra:
            raise ValueError(f"parts 里有不认识的键 {extra}")
        missing = [k for k in STYLE_KEYS if k not in self.styles]
        if missing:
            raise ValueError(f"styles 缺少 {missing}")
        extra = [k for k in self.styles if k not in STYLE_KEYS]
        if extra:
            raise ValueError(f"styles 里有不认识的键 {extra}")
        for order, allowed, label in (
            (self.front_order, FRONT_PARTS, "front_order"),
            (self.back_order, BACK_PARTS, "back_order"),
        ):
            if sorted(order) != sorted(allowed):
                raise ValueError(f"{label} 必须恰好包含 {list(allowed)} 各一次")
        limit = self.page.text_width.mm() + 0.5
        for key, style in self.styles.items():
            for tab in style.tabs:
                if tab.pos.mm() > limit:
                    raise ValueError(
                        f"styles.{key} 的制表位 {tab.pos.mm():.1f}mm 超出版心宽度 {limit - 0.5:.1f}mm"
                    )
        if self.header.right_tab.mm() > limit:
            raise ValueError("header.right_tab 超出版心宽度")
        total = sum(w.mm() for w in self.equation.table_widths)
        if len(self.equation.table_widths) != 3 or abs(total - self.page.text_width.mm()) > 0.5:
            raise ValueError("equation.table_widths 必须是三列，且总宽等于版心宽度")
        if len(self.table.symbol_widths) != 3:
            raise ValueError("table.symbol_widths 必须是三列（符号、含义、单位）")
        return self

    @property
    def declaration_toc_entry(self) -> Optional[str]:
        for fragment in self.declaration.fragments if self.declaration else []:
            if isinstance(fragment, DeclTitle) and fragment.toc_entry:
                return fragment.toc_entry
        return None

    # ----- helpers used by the layout code ---------------------------------
    def font_pt(self, style_key: str) -> float:
        return self.styles[style_key].size

    def twips(self, length: Length, style_key: str | None = None) -> int:
        """Convert a length to twips; character units use the style's font size."""
        font = self.styles[style_key].size if style_key else None
        return length.twips(font)

    def part_header(self, key: str) -> str:
        return self.parts[key].header_text


# ---------------------------------------------------------------------------
# Loading with key paths and line numbers in error messages
# ---------------------------------------------------------------------------


@dataclass
class ProfileIssue:
    key: str
    line: Optional[int]
    message: str


class ProfileError(Exception):
    def __init__(self, path: Path, issues: list[ProfileIssue]):
        self.path = path
        self.issues = issues
        lines = []
        for i in issues:
            where = f"{path.name}:{i.line}" if i.line else path.name
            lines.append(f"{where}: {i.key or '(根)'}: {i.message}")
        super().__init__("\n".join(lines))


def _line_of(root: yaml.Node, loc: tuple) -> Optional[int]:
    node = root
    for key in loc:
        if isinstance(node, yaml.MappingNode):
            for k, v in node.value:
                if k.value == str(key):
                    node = v
                    break
            else:
                break
        elif isinstance(node, yaml.SequenceNode) and isinstance(key, int):
            if key >= len(node.value):
                break
            node = node.value[key]
        else:
            break
    return node.start_mark.line + 1


def _validate(model, path: Path, text: str):
    try:
        data = yaml.safe_load(text)
    except yaml.YAMLError as exc:
        mark = getattr(exc, "problem_mark", None)
        raise ProfileError(
            path, [ProfileIssue("", mark.line + 1 if mark else None, f"YAML 语法错误：{exc}")]
        ) from exc
    root = yaml.compose(text)
    try:
        return model.model_validate(data)
    except ValidationError as exc:
        issues = []
        for err in exc.errors():
            loc = tuple(err["loc"])
            msg = err["msg"].removeprefix("Value error, ")
            if err["type"] == "missing":
                msg = "缺少必填项"
            elif err["type"] == "extra_forbidden":
                msg = "不认识的键"
            issues.append(
                ProfileIssue(".".join(str(p) for p in loc), _line_of(root, loc), msg)
            )
        raise ProfileError(path, issues) from exc


def schools_dir() -> Path:
    """Directory that holds ``<school>/profile.yaml``.

    A wheel ships it as package data (``thesis_format/schools``); a source
    checkout keeps it next to ``src``.
    """
    packaged = Path(__file__).resolve().parent / "schools"
    if packaged.is_dir():
        return packaged
    return Path(__file__).resolve().parents[2] / "schools"


def load_profile(school: str | Path) -> Profile:
    """Load a profile by school name (``bigc``) or by path to a profile.yaml."""
    candidate = Path(school)
    path = candidate if candidate.suffix in (".yaml", ".yml") else schools_dir() / str(school) / "profile.yaml"
    if not path.is_file():
        raise ProfileError(path, [ProfileIssue("", None, "找不到配置文件")])
    profile = _validate(Profile, path, path.read_text(encoding="utf-8"))
    decl_path = path.parent / profile.declaration_file
    if not decl_path.is_file():
        raise ProfileError(path, [ProfileIssue("declaration_file", None, f"找不到 {decl_path.name}")])
    profile.declaration = _validate(Declaration, decl_path, decl_path.read_text(encoding="utf-8"))
    return profile
```

**`schools/bigc/profile.yaml`**

```yaml
# Beijing Institute of Graphic Communication (BIGC), master's thesis (professional degree).
# Source of every value: docs/specs/2026-12-05-thesis-format-design.md section 3.2.
# Sizes: Chinese names (小四) or points. Lengths: mm, cm, pt, 字符.
school: bigc
name: 北京印刷学院硕士学位论文（专业学位）

page:
  width: 210mm
  height: 297mm
  margin_top: 30mm
  margin_bottom: 25mm
  margin_left: 25mm
  margin_right: 25mm
  gutter: 10mm
  header_distance: 16mm
  footer_distance: 15mm

fonts:
  cjk_body: 宋体
  cjk_heading: 黑体
  latin: Times New Roman
  math: Cambria Math

header:
  left_text: 北京印刷学院硕士学位论文
  right_tab: 150mm        # text width = 210 - 25 - 25 - 10 (gutter)
  border: 0.5pt
  max_right_chars: 25     # longer right-hand text gets a warning

page_numbers:
  front_format: upperRoman   # abstract .. lists
  body_format: decimal       # chapter 1 .. declaration

# title = heading text, header = right-hand header text (defaults to title)
parts:
  abstract: {title: 摘要}
  abstract_en: {title: ABSTRACT}
  toc: {title: 目录}
  figures: {title: 图清单}
  tables: {title: 表清单}
  symbols: {title: 主要符号说明}
  conclusion: {title: 结论}
  references: {title: 参考文献}
  acknowledgement: {title: 致谢}
  declaration: {title: 独创性声明和学位论文授权使用声明}

front_order: [abstract, abstract_en, toc, figures, tables, symbols]
back_order: [references, appendix, acknowledgement, declaration]

labels:
  keywords: "关键词："
  keywords_en: "KEYWORDS："
  keywords_sep: "；"
  keywords_en_sep: "; "

numbering:
  chapter: "第{n}章"
  section: "{chapter}.{n}"
  subsection: "{chapter}.{section}.{n}"
  heading_separator: "  "
  figure: "图{chapter}-{n}"
  table: "表{chapter}-{n}"
  equation: "（{chapter}-{n}）"
  equation_ref: "式{number}"
  appendix: "附录{letter}"
  caption_separator: " "

styles:
  normal:   {name: Normal, size: 小四, font: body, line: single}
  heading_1: {name: heading 1, size: 三号, font: heading, align: center, line: single, before: 24pt, after: 18pt, outline_level: 1, keep_next: true, keep_lines: true}
  heading_2: {name: heading 2, size: 小三, font: heading, align: left, line: single, before: 24pt, after: 18pt, outline_level: 2, keep_next: true, keep_lines: true}
  heading_3: {name: heading 3, size: 四号, font: heading, align: left, line: single, before: 24pt, after: 18pt, outline_level: 3, keep_next: true, keep_lines: true}
  toc_title: {name: TOC Heading, size: 三号, font: heading, align: center, line: single, before: 24pt, after: 18pt, keep_next: true}
  toc_1: {name: toc 1, size: 小四, font: body, line: single, before: 6pt, after: 0pt, tabs: [{pos: 150mm, align: right, leader: dot}]}
  toc_2: {name: toc 2, size: 小四, font: body, line: single, before: 6pt, after: 0pt, left_indent: 2字符, tabs: [{pos: 150mm, align: right, leader: dot}]}
  toc_3: {name: toc 3, size: 小四, font: body, line: single, before: 6pt, after: 0pt, left_indent: 4字符, tabs: [{pos: 150mm, align: right, leader: dot}]}
  body: {name: 论文正文, size: 小四, font: body, align: justify, line: 20pt, first_line: 2字符}
  keywords: {name: 关键词, size: 小四, font: body, align: justify, line: 20pt, first_line: 2字符}
  appendix_body: {name: 附录正文, size: 五号, font: body, align: justify, line: 16pt, first_line: 2字符}
  figure: {name: 图片, size: 小四, font: body, align: center, line: single, before: 20pt, after: 0pt, keep_next: true}
  figure_caption: {name: 图题, size: 五号, font: body, align: center, line: single, before: 0pt, after: 20pt}
  table_caption: {name: 表题, size: 五号, font: body, align: center, line: single, before: 20pt, after: 0pt, keep_next: true}
  table_text: {name: 表内文字, size: 五号, font: body, align: center, line: single}
  equation: {name: 公式, size: 小四, font: body, align: left, line: single, before: 6pt, after: 6pt, tabs: [{pos: 75mm, align: center}, {pos: 150mm, align: right}]}
  equation_cell: {name: 公式单元格, size: 小四, font: body, align: center, line: single}
  equation_number: {name: 公式编号, size: 小四, font: body, align: right, line: single}
  reference: {name: 参考文献条目, size: 五号, font: body, align: justify, line: 16pt}
  appendix_title: {name: 附录标题, size: 三号, font: heading, align: center, line: single, before: 24pt, after: 18pt, keep_next: true}
  # clear_tabs removes the centre/right tab stops (7.62 cm / 15.24 cm) that the
  # built-in header style carries in Word templates.
  header: {name: header, size: 五号, font: body, line: single, tabs: [{pos: 150mm, align: right}], clear_tabs: [7.62cm, 15.24cm]}
  footer: {name: footer, size: 小五, font: body, align: center, line: single, clear_tabs: [7.62cm, 15.24cm]}
  footnote_text: {name: footnote text, size: 小五, font: body, align: justify, line: single}
  footnote_ref: {name: footnote reference, kind: character, size: 小四, font: body, superscript: true}
  decl_title: {name: 声明标题, size: 三号, font: heading, align: center, line: single, before: 24pt, after: 18pt, keep_next: true}
  decl_body: {name: 声明正文, size: 小四, font: body, align: justify, line: 20pt, first_line: 2字符}
  decl_line: {name: 声明签名行, size: 小四, font: body, align: left, line: 20pt}

references:
  label: "[{n}]"
  tiers:
    - {up_to: 9, indent: 0.64cm}
    - {up_to: 99, indent: 0.74cm}
    - {indent: 0.9cm}

table:
  top_rule: 1.5pt
  header_rule: 0.75pt
  bottom_rule: 1.5pt
  space_after: 20pt
  symbol_widths: [30mm, 90mm, 30mm]

equation:
  wide_threshold: 75mm     # wider formulas switch to the 3-column table layout
  est_char_width: 2.3mm    # heuristic width of one formula symbol at 12 pt
  table_widths: [20mm, 110mm, 20mm]

toc:
  levels: 3
  placeholder: 请右键更新域以生成目录
  list_placeholder: 请右键更新域以生成清单
  update_fields_on_open: true

declaration_file: declaration.yaml
```

**`schools/bigc/declaration.yaml`**

```yaml
# Declaration page, copied from the school template (spec 3.9 / 4.11). Do not edit the wording.
# kind: title, para, line (tabs + blank space).
# title.toc_entry: text of the single TOC entry for the whole page (hidden TC field, level 1).
# Fallback if the application ignores TC fields: delete toc_entry and write "in_toc: true" on the first title;
# the TOC then shows just that title's own text, 独创性声明.
fragments:
  - {kind: title, text: 独创性声明, toc_entry: 独创性声明和学位论文授权使用声明}
  - kind: para
    text: 【请从学校模板复制独创性声明原文（第一段），见 README】
  - kind: para
    text: 【请从学校模板复制独创性声明原文（第二段），见 README】
  - {kind: para, text: 特此声明。}
  - kind: line
    space_before: 40pt
    tabs: [{pos: 83.5mm, align: left}]
    text: "学位论文作者签名：\t签字日期：　　　年　　月　　日"
  - {kind: title, text: 学位论文授权使用声明}
  - kind: para
    text: 【请从学校模板复制学位论文授权使用声明原文，见 README】
  - {kind: para, text: （保密期限：　　　年　　月至　　　年　　月）}
  - {kind: para, text: （保密的学位论文在解密后使用本授权说明）}
  - kind: line
    space_before: 20pt
    tabs: [{pos: 76.2mm, align: left}]
    text: "学位论文作者签名：\t导师签名："
  - kind: line
    space_before: 40pt
    tabs: [{pos: 76.2mm, align: left}]
    text: "签字日期：　　　年　　月　　日\t签字日期：　　　年　　月　　日"
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/test_profile.py -q`
Expected: `31 passed`

再跑一遍全量测试，确认没有破坏前面的任务：

Run: `uv run pytest -q`
Expected: 全部通过，没有 `failed` 和 `error`（没有设置 `OOXML_XSD_DIR` 时有 1 个 `skipped`）

- [ ] **Step 5: 提交**


```bash
git add src/thesis_format/profile.py schools/bigc tests/test_profile.py
git commit -m "feat(profile): add profile models, unit conversion and the bigc profile" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```


### Task 3: structure.json 的读写和 sha256 校验

对应设计文档 §6 开头。`structure.json` 只记录「源文件里每一块是什么角色」，不保存正文；build 会回到源文件取内容，并在 sha256 对不上时拒绝运行。

要点：
- `role` 的取值是设计文档 §6 列出的 21 个值，写错会报出 `blocks.0.role` 这样的路径。
- `index` 对 Markdown 是 1-based 行号。front matter 里的摘要、关键词没有自己的行，约定为「键所在的行 + 段序号（从 0 起）」。
- `source` 存相对于 `structure.json` 所在目录的路径，换目录整体搬走也能用。
- 低于 0.8 置信度且未确认的块由 `needs_review()` 列出。Markdown 的识别是规则性的，置信度都是 1.0，这个接口留给 P3。

**Files:**
- Create: `src/thesis_format/structure.py`
- Test: `tests/test_structure.py`

- [ ] **Step 1: 写失败的测试**

把下面的文件原样写入：`tests/test_structure.py`。

**`tests/test_structure.py`**

```python
import pytest

from thesis_format.structure import (
    Block,
    Structure,
    StructureError,
    load_structure,
    resolve_source,
    save_structure,
    sha256_of,
)


def make(tmp_path):
    src = tmp_path / "thesis.md"
    src.write_text("# 引言\n", encoding="utf-8")
    structure = Structure(
        source="thesis.md",
        sha256=sha256_of(src),
        options={"lists": ["figures"]},
        blocks=[Block(id=1, kind="paragraph", index=1, role="heading_1", text="引言")],
    )
    path = tmp_path / "structure.json"
    save_structure(structure, path)
    return src, path


def test_roundtrip(tmp_path):
    _, path = make(tmp_path)
    loaded = load_structure(path)
    assert loaded.blocks[0].role == "heading_1"
    assert loaded.options.lists == ["figures"]
    assert '"confirmed": false' in path.read_text(encoding="utf-8")


def test_source_change_is_detected(tmp_path):
    src, path = make(tmp_path)
    assert resolve_source(load_structure(path), path) == src.resolve()
    src.write_text("# 引言\n\n新增\n", encoding="utf-8")
    with pytest.raises(StructureError, match="sha256"):
        resolve_source(load_structure(path), path)


def test_unknown_role_names_the_field(tmp_path):
    _, path = make(tmp_path)
    path.write_text(path.read_text(encoding="utf-8").replace("heading_1", "heading_9"), encoding="utf-8")
    with pytest.raises(StructureError, match="blocks.0.role"):
        load_structure(path)


def test_low_confidence_blocks_need_review():
    s = Structure(
        source="a.md",
        sha256="x",
        blocks=[
            Block(id=1, kind="paragraph", index=1, role="body", text="a", confidence=0.5),
            Block(id=2, kind="paragraph", index=2, role="body", text="b", confidence=0.5, confirmed=True),
            Block(id=3, kind="paragraph", index=3, role="body", text="c"),
        ],
    )
    assert [b.id for b in s.needs_review()] == [1]
```

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest tests/test_structure.py -q`
Expected: FAIL，`ModuleNotFoundError: No module named 'thesis_format.structure'`

- [ ] **Step 3: 写实现**

把下面的文件原样写入：`src/thesis_format/structure.py`。

**`src/thesis_format/structure.py`**

```python
"""structure.json: the role annotation list that sits between analyze and build.

It stores *which role each block of the source file has*, not the content.
``build`` goes back to the source file for the content and refuses to run when
the source changed after ``analyze`` (sha256 mismatch).
"""
from __future__ import annotations

import hashlib
import json
from pathlib import Path
from typing import Literal

from pydantic import BaseModel, ConfigDict, ValidationError

Role = Literal[
    "abstract", "abstract_en", "keywords", "keywords_en", "conclusion",
    "acknowledgement",
    "heading_1", "heading_2", "heading_3", "body", "list_item",
    "figure", "figure_caption", "table", "table_caption", "equation",
    "symbol_table",
    "references_heading", "reference_item", "appendix_heading", "appendix_title",
    "discard",
]
ROLES: tuple[str, ...] = Role.__args__  # type: ignore[attr-defined]

LOW_CONFIDENCE = 0.8


class StructureError(Exception):
    """structure.json is malformed, or does not match its source file."""


class Block(BaseModel):
    model_config = ConfigDict(extra="forbid")

    id: int
    kind: Literal["paragraph", "table", "figure", "equation"]
    index: int  # Markdown: 1-based line number; Word: paragraph/table position
    role: Role
    text: str
    confidence: float = 1.0
    confirmed: bool = False


class Options(BaseModel):
    model_config = ConfigDict(extra="forbid")

    lists: list[Literal["figures", "tables", "symbols"]] = []


class Structure(BaseModel):
    model_config = ConfigDict(extra="forbid")

    source: str  # path of the source file, relative to the structure.json folder
    sha256: str
    options: Options = Options()
    blocks: list[Block]

    def needs_review(self) -> list[Block]:
        return [b for b in self.blocks if b.confidence < LOW_CONFIDENCE and not b.confirmed]


def sha256_of(path: Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def save_structure(structure: Structure, path: Path) -> None:
    path.write_text(
        json.dumps(structure.model_dump(mode="json"), ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )


def load_structure(path: Path) -> Structure:
    try:
        return Structure.model_validate_json(path.read_text(encoding="utf-8"))
    except ValidationError as exc:
        first = exc.errors()[0]
        loc = ".".join(str(p) for p in first["loc"])
        raise StructureError(f"{path.name}: {loc}: {first['msg']}") from exc
    except ValueError as exc:
        raise StructureError(f"{path.name}: 不是合法的 JSON：{exc}") from exc


def resolve_source(structure: Structure, structure_path: Path) -> Path:
    """Return the source file path and verify it was not changed since analyze."""
    source = (structure_path.parent / structure.source).resolve()
    if not source.is_file():
        raise StructureError(f"找不到源文件 {source}")
    if sha256_of(source) != structure.sha256:
        raise StructureError(
            f"源文件 {source.name} 在 analyze 之后被改过（sha256 不一致），请重新运行 analyze"
        )
    return source
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/test_structure.py -q`
Expected: `4 passed`

再跑一遍全量测试，确认没有破坏前面的任务：

Run: `uv run pytest -q`
Expected: 全部通过，没有 `failed` 和 `error`（没有设置 `OOXML_XSD_DIR` 时有 1 个 `skipped`）

- [ ] **Step 5: 提交**


```bash
git add src/thesis_format/structure.py tests/test_structure.py
git commit -m "feat(structure): add structure.json models with sha256 verification" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```


### Task 4: 排版层地基：空白文档、样式表、settings.xml

对应设计文档 §7 的「样式」和「目录」中关于 `updateFields` 的部分。

- `package.py`：不用 python-docx 自带的模板（那里有主题、`stylesWithEffects`、缩略图和一堆主题字体样式），而是自己写出最小的几个部件再让 python-docx 打开。`save_document` 把 zip 条目排序并固定时间戳，同一份输入每次得到完全相同的字节。
- `styles.py`：按配置写出整张样式表。每个样式显式设好四种字体槽（eastAsia、ascii、hAnsi、cs），不出现任何主题字体引用；缩进同时写 `firstLineChars` 和 `firstLine`；目录样式用内置名 `toc 1/2/3`；页眉样式带 0.5 磅下边框，并显式清掉 Word 页眉样式默认的两个制表位（7.62 cm 居中、15.24 cm 右对齐）；参考文献按配置分三档悬挂缩进；正文样式有三个派生样式：`ThesisBodyAfterTable`（紧跟表格之后的正文，段前 20 磅，用来实现「表格下方与正文空一行」而不插空段落）、`ThesisBodyMath`（段落里有行内公式，行距由「固定 20 磅」改成「最小值 20 磅」，`lineRule="atLeast"`，高公式不会被截断）、`ThesisBodyAfterTableMath`（两者都有）；附录正文同理（16 磅）。其余属性和基础样式完全一样。另有 `ThesisEquationGap`：1 磅高的段落，只用来隔开紧挨着的两张超宽公式表格（见 Task 8）。
- `settings.xml`：`updateFields=true`，兼容模式 15，公式字体 Cambria Math，不写 `attachedTemplate`。元素顺序按 schema，Word 对顺序很严格。
- `xmlutil.py`：造元素的小工具。`text_of` 用来取文字，因为 lxml 的 `itertext` 在 python-docx 的元素类上会重复输出。

**Files:**
- Create: `src/thesis_format/layout/__init__.py`
- Create: `src/thesis_format/layout/xmlutil.py`
- Create: `src/thesis_format/layout/package.py`
- Create: `src/thesis_format/layout/styles.py`
- Create: `src/thesis_format/layout/settings.py`
- Test: `tests/test_layout_styles.py`

- [ ] **Step 1: 写失败的测试**

把下面的文件原样写入：`tests/test_layout_styles.py`。

**`tests/test_layout_styles.py`**

```python
import zipfile

import pytest
from docx.oxml.ns import qn

from thesis_format.layout.package import new_document, save_document
from thesis_format.layout.settings import apply_settings
from thesis_format.layout.styles import STYLE_IDS, build_styles
from thesis_format.profile import load_profile


@pytest.fixture(scope="module")
def profile():
    return load_profile("bigc")


@pytest.fixture()
def doc(profile):
    d = new_document()
    build_styles(d, profile)
    apply_settings(d, profile, footnotes=False)
    return d


def style(doc, sid):
    return doc.styles.element.xpath(f'w:style[@w:styleId="{sid}"]')[0]


def test_every_paragraph_style_has_four_font_slots(doc):
    for sid in STYLE_IDS.values():
        fonts = style(doc, sid).find(qn("w:rPr")).find(qn("w:rFonts"))
        for slot in ("ascii", "hAnsi", "eastAsia", "cs"):
            assert fonts.get(qn(f"w:{slot}")), (sid, slot)
        assert fonts.get(qn("w:ascii")) == "Times New Roman"


def test_no_theme_font_reference_anywhere(doc):
    xml = doc.styles.element.xml
    assert "Theme" not in xml and "theme" not in xml


def test_heading_1_is_san_hao_heiti_centered(doc):
    s = style(doc, "Heading1")
    fonts = s.find(qn("w:rPr")).find(qn("w:rFonts"))
    assert fonts.get(qn("w:eastAsia")) == "黑体"
    assert s.find(qn("w:rPr")).find(qn("w:sz")).get(qn("w:val")) == "32"
    spacing = s.find(qn("w:pPr")).find(qn("w:spacing"))
    assert (spacing.get(qn("w:before")), spacing.get(qn("w:after"))) == ("480", "360")
    assert spacing.get(qn("w:lineRule")) == "auto" and spacing.get(qn("w:line")) == "240"
    assert s.find(qn("w:pPr")).find(qn("w:jc")).get(qn("w:val")) == "center"
    assert s.find(qn("w:pPr")).find(qn("w:outlineLvl")).get(qn("w:val")) == "0"
    assert s.find(qn("w:pPr")).find(qn("w:keepNext")) is not None


def test_body_has_char_and_twip_first_line_indent(doc):
    ppr = style(doc, "ThesisBody").find(qn("w:pPr"))
    ind = ppr.find(qn("w:ind"))
    assert ind.get(qn("w:firstLineChars")) == "200"
    assert ind.get(qn("w:firstLine")) == "480"
    spacing = ppr.find(qn("w:spacing"))
    assert (spacing.get(qn("w:line")), spacing.get(qn("w:lineRule"))) == ("400", "exact")
    assert ppr.find(qn("w:jc")).get(qn("w:val")) == "both"


def test_toc_styles_use_builtin_names_and_indents(doc):
    names = [style(doc, f"TOC{i}").find(qn("w:name")).get(qn("w:val")) for i in (1, 2, 3)]
    assert names == ["toc 1", "toc 2", "toc 3"]
    ind2 = style(doc, "TOC2").find(qn("w:pPr")).find(qn("w:ind"))
    ind3 = style(doc, "TOC3").find(qn("w:pPr")).find(qn("w:ind"))
    assert (ind2.get(qn("w:leftChars")), ind2.get(qn("w:left"))) == ("200", "480")
    assert (ind3.get(qn("w:leftChars")), ind3.get(qn("w:left"))) == ("400", "960")
    tab = style(doc, "TOC1").find(qn("w:pPr")).find(qn("w:tabs")).find(qn("w:tab"))
    assert (tab.get(qn("w:val")), tab.get(qn("w:leader")), tab.get(qn("w:pos"))) == ("right", "dot", "8504")
    spacing = style(doc, "TOC1").find(qn("w:pPr")).find(qn("w:spacing"))
    assert spacing.get(qn("w:before")) == "120"


def test_header_style_clears_inherited_tabs_and_sets_right_tab(doc):
    tabs = style(doc, "Header").find(qn("w:pPr")).find(qn("w:tabs"))
    got = [(t.get(qn("w:val")), t.get(qn("w:pos"))) for t in tabs]
    assert got == [("clear", "4320"), ("right", "8504"), ("clear", "8640")]  # sorted by position


def test_reference_tiers_have_hanging_indents(doc):
    got = []
    for i in (1, 2, 3):
        ind = style(doc, f"ThesisReference{i}").find(qn("w:pPr")).find(qn("w:ind"))
        got.append((ind.get(qn("w:left")), ind.get(qn("w:hanging"))))
    assert got == [("363", "363"), ("420", "420"), ("510", "510")]


def test_after_table_variant_adds_space_before(doc):
    spacing = style(doc, "ThesisBodyAfterTable").find(qn("w:pPr")).find(qn("w:spacing"))
    assert spacing.get(qn("w:before")) == "400"


def test_footnote_reference_is_superscript_character_style(doc):
    s = style(doc, "FootnoteReference")
    assert s.get(qn("w:type")) == "character"
    assert s.find(qn("w:rPr")).find(qn("w:vertAlign")).get(qn("w:val")) == "superscript"


def test_settings_update_fields_and_compat(doc):
    xml = doc.settings.element.xml
    assert '<w:updateFields w:val="true"/>' in xml
    assert 'w:name="compatibilityMode"' in xml and 'w:val="15"' in xml
    assert "attachedTemplate" not in xml


def test_save_is_deterministic(doc, tmp_path):
    save_document(doc, tmp_path / "a.docx")
    save_document(doc, tmp_path / "b.docx")
    assert (tmp_path / "a.docx").read_bytes() == (tmp_path / "b.docx").read_bytes()
    names = zipfile.ZipFile(tmp_path / "a.docx").namelist()
    assert names[0] == "[Content_Types].xml"
    assert not any("theme" in n or "thumbnail" in n for n in names)


def test_header_style_has_half_point_bottom_border(doc):
    bottom = style(doc, "Header").find(qn("w:pPr")).find(qn("w:pBdr")).find(qn("w:bottom"))
    assert (bottom.get(qn("w:val")), bottom.get(qn("w:sz"))) == ("single", "4")
    assert style(doc, "Footer").find(qn("w:pPr")).find(qn("w:pBdr")) is None


def test_figure_style_is_single_spaced_centered_and_kept_with_the_caption(doc):
    ppr = style(doc, "ThesisFigure").find(qn("w:pPr"))
    spacing = ppr.find(qn("w:spacing"))
    assert (spacing.get(qn("w:line")), spacing.get(qn("w:lineRule"))) == ("240", "auto")
    assert (spacing.get(qn("w:before")), spacing.get(qn("w:after"))) == ("400", "0")
    assert ppr.find(qn("w:keepNext")) is not None
    assert ppr.find(qn("w:jc")).get(qn("w:val")) == "center"
    caption = style(doc, "FigureCaption").find(qn("w:pPr")).find(qn("w:spacing"))
    assert caption.get(qn("w:after")) == "400"


def test_footer_and_equation_styles(doc):
    footer = style(doc, "Footer")
    assert footer.find(qn("w:rPr")).find(qn("w:sz")).get(qn("w:val")) == "18"  # 小五
    assert footer.find(qn("w:pPr")).find(qn("w:ind")) is None  # no first-line indent
    assert footer.find(qn("w:pPr")).find(qn("w:jc")).get(qn("w:val")) == "center"
    eq = style(doc, "ThesisEquation").find(qn("w:pPr"))
    assert eq.find(qn("w:spacing")).get(qn("w:lineRule")) == "auto"  # not the body's exact 20 pt
    tabs = [(t.get(qn("w:val")), t.get(qn("w:pos"))) for t in eq.find(qn("w:tabs"))]
    assert tabs == [("center", "4252"), ("right", "8504")]


def test_inline_formula_variants_use_an_at_least_line_height(doc):
    def spacing(sid):
        return style(doc, sid).find(qn("w:pPr")).find(qn("w:spacing"))

    for sid, line in (("ThesisBody", "400"), ("ThesisBodyAfterTable", "400"),
                      ("ThesisAppendixBody", "320")):
        assert (spacing(sid).get(qn("w:line")), spacing(sid).get(qn("w:lineRule"))) == (line, "exact")
    for sid, line in (("ThesisBodyMath", "400"), ("ThesisBodyAfterTableMath", "400"),
                      ("ThesisAppendixBodyMath", "320"), ("ThesisAppendixBodyAfterTableMath", "320")):
        assert (spacing(sid).get(qn("w:line")), spacing(sid).get(qn("w:lineRule"))) == (line, "atLeast")
    assert spacing("ThesisBodyAfterTableMath").get(qn("w:before")) == "400"
    assert spacing("ThesisBodyMath").get(qn("w:before")) == "0"
    ind = style(doc, "ThesisBodyMath").find(qn("w:pPr")).find(qn("w:ind"))
    assert ind.get(qn("w:firstLineChars")) == "200"  # everything else is the same as the body style


def test_appendix_title_follows_the_heading_spacing_of_the_design(doc):
    spacing = style(doc, "AppendixTitle").find(qn("w:pPr")).find(qn("w:spacing"))
    assert (spacing.get(qn("w:before")), spacing.get(qn("w:after"))) == ("480", "360")  # 24 pt / 18 pt


def test_equation_gap_style_is_one_point_high(doc):
    gap = style(doc, "ThesisEquationGap")
    spacing = gap.find(qn("w:pPr")).find(qn("w:spacing"))
    assert (spacing.get(qn("w:line")), spacing.get(qn("w:lineRule"))) == ("20", "exact")  # 1 pt
    assert gap.find(qn("w:rPr")).find(qn("w:sz")).get(qn("w:val")) == "2"
```

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest tests/test_layout_styles.py -q`
Expected: FAIL，`ModuleNotFoundError: No module named 'thesis_format.layout'`

- [ ] **Step 3: 写实现**

```bash
mkdir -p src/thesis_format/layout && touch src/thesis_format/layout/__init__.py
```

把下面的文件原样写入：`src/thesis_format/layout/xmlutil.py`、`src/thesis_format/layout/package.py`、`src/thesis_format/layout/styles.py`、`src/thesis_format/layout/settings.py`。

**`src/thesis_format/layout/xmlutil.py`**

```python
"""Small helpers for building WordprocessingML elements."""
from __future__ import annotations

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def el(tag: str, *children, **attrs) -> etree._Element:
    """Create ``<w:tag w:key="value">`` (``tag`` may carry its own prefix)."""
    element = OxmlElement(tag if ":" in tag else f"w:{tag}")
    for key, value in attrs.items():
        if value is None:
            continue
        name = key.rstrip("_")
        element.set(qn(name if ":" in name else f"w:{name}"), str(value))
    for child in children:
        element.append(child)
    return element


def text_run(text: str, *, bold=False, italic=False, superscript=False,
             color: str | None = None, font: str | None = None,
             style: str | None = None) -> etree._Element:
    """A run with a single ``w:t`` and only the semantic direct formats."""
    rpr = el("rPr")
    if style:
        rpr.append(el("rStyle", val=style))
    if font:
        rpr.append(el("rFonts", ascii=font, hAnsi=font, cs=font))
    if bold:
        rpr.append(el("b"))
    if italic:
        rpr.append(el("i"))
    if color:
        rpr.append(el("color", val=color))
    if superscript:
        rpr.append(el("vertAlign", val="superscript"))
    run = el("r")
    if len(rpr):
        run.append(rpr)
    t = el("t")
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    run.append(t)
    return run


def tab_run() -> etree._Element:
    return el("r", el("tab"))


def new_paragraph(style_id: str | None = None) -> etree._Element:
    p = el("p")
    if style_id:
        p.append(el("pPr", el("pStyle", val=style_id)))
    return p


def add_to_ppr(p: etree._Element, child: etree._Element) -> None:
    """Append ``child`` to the paragraph's ``pPr`` (created when missing)."""
    ppr = p.find(qn("w:pPr"))
    if ppr is None:
        ppr = el("pPr")
        p.insert(0, ppr)
    ppr.append(child)


def append_to_body(doc, element: etree._Element) -> etree._Element:
    """Insert ``element`` at the end of the body, before the body-level sectPr."""
    body = doc.element.body
    sect = body.find(qn("w:sectPr"))
    if sect is None:
        body.append(element)
    else:
        sect.addprevious(element)
    return element


def text_of(element: etree._Element) -> str:
    """All ``w:t`` text below ``element`` (``itertext`` misbehaves on python-docx element classes)."""
    return "".join(element.xpath(".//w:t/text()"))
```

**`src/thesis_format/layout/package.py`**

```python
"""Blank document creation and deterministic saving.

The blank document is built from a handful of parts written here, not from
python-docx's bundled template, so no theme, no theme fonts and no leftover
styles can leak into the output.
"""
from __future__ import annotations

import datetime as dt
import io
import zipfile
from pathlib import Path

from docx import Document
from docx.document import Document as DocumentType

_CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
</Types>"""
_ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""
_DOC_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
</Relationships>"""
_W = (
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
)
_DOCUMENT = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document {_W}><w:body><w:sectPr/></w:body></w:document>'
_STYLES = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:styles {_W}/>'
_SETTINGS = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:settings {_W}/>'

#: Fixed timestamp so the same input always produces the same bytes.
FIXED_TIME = dt.datetime(2026, 1, 1, 0, 0, 0)
_ZIP_TIME = (2026, 1, 1, 0, 0, 0)


def new_document() -> DocumentType:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", _CONTENT_TYPES)
        zf.writestr("_rels/.rels", _ROOT_RELS)
        zf.writestr("word/document.xml", _DOCUMENT)
        zf.writestr("word/_rels/document.xml.rels", _DOC_RELS)
        zf.writestr("word/styles.xml", _STYLES)
        zf.writestr("word/settings.xml", _SETTINGS)
    buffer.seek(0)
    doc = Document(buffer)
    props = doc.core_properties
    props.author = ""
    props.last_modified_by = ""
    props.title = ""
    props.created = FIXED_TIME
    props.modified = FIXED_TIME
    return doc


def save_document(doc: DocumentType, path: Path) -> None:
    """Save with sorted entries and a fixed timestamp (byte-for-byte repeatable)."""
    raw = io.BytesIO()
    doc.save(raw)
    raw.seek(0)
    with zipfile.ZipFile(raw) as src:
        names = sorted(src.namelist(), key=lambda n: (n != "[Content_Types].xml", n))
        payload = {n: src.read(n) for n in names}
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as out:
        for name in names:
            info = zipfile.ZipInfo(name, _ZIP_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            out.writestr(info, payload[name])
```

**`src/thesis_format/layout/styles.py`**

```python
"""Write the style sheet (``styles.xml``) from a profile.

Every style sets all four font slots (eastAsia, ascii, hAnsi, cs) and never
refers to a theme font. Indents are written twice: ``firstLineChars`` (units of
1/100 character) and the equivalent ``firstLine`` in twips.
"""
from __future__ import annotations

from docx.document import Document

from thesis_format.layout.xmlutil import el
from thesis_format.profile import Length, Profile, StyleSpec, TabStop

#: profile style key -> w:styleId
STYLE_IDS: dict[str, str] = {
    "normal": "Normal",
    "heading_1": "Heading1",
    "heading_2": "Heading2",
    "heading_3": "Heading3",
    "toc_title": "TOCHeading",
    "toc_1": "TOC1",
    "toc_2": "TOC2",
    "toc_3": "TOC3",
    "body": "ThesisBody",
    "keywords": "ThesisKeywords",
    "appendix_body": "ThesisAppendixBody",
    "figure": "ThesisFigure",
    "figure_caption": "FigureCaption",
    "table_caption": "TableCaption",
    "table_text": "TableText",
    "equation": "ThesisEquation",
    "equation_cell": "ThesisEquationCell",
    "equation_number": "ThesisEquationNumber",
    "appendix_title": "AppendixTitle",
    "header": "Header",
    "footer": "Footer",
    "footnote_text": "FootnoteText",
    "footnote_ref": "FootnoteReference",
    "decl_title": "DeclarationTitle",
    "decl_body": "DeclarationBody",
    "decl_line": "DeclarationLine",
}
#: Derived text styles. "after table": space above (a blank line below a table).
#: "math": the paragraph holds an inline formula, so the fixed line height becomes
#: an "at least" line height and tall formulas are not clipped.
TEXT_KEYS = ("body", "appendix_body")
_VARIANT_SUFFIX = {(True, False): "AfterTable", (False, True): "Math", (True, True): "AfterTableMath"}
HYPERLINK_ID = "Hyperlink"
EQUATION_GAP_ID = "ThesisEquationGap"  # 1 pt separator between two adjacent equation tables


def style_id(key: str) -> str:
    return STYLE_IDS[key]


def text_style_id(key: str, *, after_table: bool = False, math: bool = False) -> str:
    """Style id for a text paragraph: ``key`` is ``body`` or ``appendix_body``."""
    suffix = _VARIANT_SUFFIX.get((after_table, math), "")
    return STYLE_IDS[key] + suffix


def reference_style_id(tier: int) -> str:
    return f"ThesisReference{tier + 1}"


_JC = {"left": "left", "center": "center", "right": "right", "justify": "both"}


def _rfonts(profile: Profile, font: str):
    cjk = profile.fonts.cjk_heading if font == "heading" else profile.fonts.cjk_body
    latin = profile.fonts.latin
    return el("rFonts", ascii=latin, hAnsi=latin, eastAsia=cjk, cs=latin)


def _rpr(profile: Profile, spec: StyleSpec):
    half_points = int(round(spec.size * 2))
    rpr = el("rPr", _rfonts(profile, spec.font))
    if spec.bold:
        rpr.append(el("b"))
        rpr.append(el("bCs"))
    rpr.append(el("sz", val=half_points))
    rpr.append(el("szCs", val=half_points))
    if spec.superscript:
        rpr.append(el("vertAlign", val="superscript"))
    return rpr


def _tabs(profile: Profile, spec: StyleSpec, extra=()):
    entries = []
    for pos in spec.clear_tabs:
        entries.append((pos.twips(), el("tab", val="clear", pos=pos.twips())))
    for tab in list(spec.tabs) + list(extra):
        entries.append(
            (
                tab.pos.twips(),
                el("tab", val=tab.align, leader="dot" if tab.leader == "dot" else None, pos=tab.pos.twips()),
            )
        )
    if not entries:
        return None
    return el("tabs", *[e for _, e in sorted(entries, key=lambda item: item[0])])


def _ppr(profile: Profile, spec: StyleSpec, *, hanging: Length | None = None, extra_tabs=(),
         border_bottom: Length | None = None, at_least: bool = False):
    ppr = el("pPr")
    if spec.keep_next:
        ppr.append(el("keepNext"))
    if spec.keep_lines:
        ppr.append(el("keepLines"))
    if border_bottom is not None:
        eighths = int(round(border_bottom.pt() * 8))
        ppr.append(el("pBdr", el("bottom", val="single", sz=eighths, space=1, color="auto")))
    tabs = _tabs(profile, spec, extra_tabs)
    if tabs is not None:
        ppr.append(tabs)
    if spec.line == "single":
        line = dict(line=240, lineRule="auto")
    else:
        line = dict(line=spec.line.twips(), lineRule="atLeast" if at_least else "exact")
    ppr.append(
        el("spacing", before=spec.before.twips(), after=spec.after.twips(), **line)
    )
    ind = {}
    if spec.first_line is not None:
        if spec.first_line.is_chars:
            ind["firstLineChars"] = int(round(spec.first_line.value * 100))
        ind["firstLine"] = spec.first_line.twips(spec.size)
    if spec.left_indent is not None:
        if spec.left_indent.is_chars:
            ind["leftChars"] = int(round(spec.left_indent.value * 100))
        ind["left"] = spec.left_indent.twips(spec.size)
    if hanging is not None:
        ind["left"] = hanging.twips()
        ind["hanging"] = hanging.twips()
    if ind:
        ppr.append(el("ind", **ind))
    ppr.append(el("jc", val=_JC[spec.align]))
    if spec.outline_level is not None:
        ppr.append(el("outlineLvl", val=spec.outline_level - 1))
    return ppr


def _style(style_id_: str, spec: StyleSpec, profile: Profile, *, default=False,
           based_on: str | None = "Normal", next_id: str | None = None,
           ppr=None, name: str | None = None):
    style = el(
        "style",
        type=spec.kind,
        styleId=style_id_,
        default="1" if default else None,
    )
    style.append(el("name", val=name or spec.name))
    if based_on:
        style.append(el("basedOn", val=based_on))
    if next_id:
        style.append(el("next", val=next_id))
    style.append(el("qFormat"))
    if spec.kind == "paragraph":
        style.append(ppr if ppr is not None else _ppr(profile, spec))
    style.append(_rpr(profile, spec))
    return style


def build_styles(doc: Document, profile: Profile) -> None:
    """Replace the document's style sheet with the one described by ``profile``."""
    styles = doc.styles.element
    for child in list(styles):
        styles.remove(child)

    normal = profile.styles["normal"]
    latin, cjk = profile.fonts.latin, profile.fonts.cjk_body
    half = int(round(normal.size * 2))
    styles.append(
        el(
            "docDefaults",
            el(
                "rPrDefault",
                el(
                    "rPr",
                    el("rFonts", ascii=latin, hAnsi=latin, eastAsia=cjk, cs=latin),
                    el("sz", val=half),
                    el("szCs", val=half),
                    el("lang", val="en-US", eastAsia="zh-CN", bidi="ar-SA"),
                ),
            ),
            el("pPrDefault", el("pPr", el("spacing", after=0, line=240, lineRule="auto"))),
        )
    )

    # built-in defaults Word expects to find
    styles.append(
        el("style", el("name", val="Default Paragraph Font"), el("uiPriority", val=1),
           el("semiHidden"), el("unhideWhenUsed"),
           type="character", default="1", styleId="DefaultParagraphFont")
    )
    styles.append(
        el("style", el("name", val="Normal Table"), el("uiPriority", val=99),
           el("semiHidden"), el("unhideWhenUsed"),
           el("tblPr", el("tblInd", w=0, type="dxa"),
              el("tblCellMar", el("top", w=0, type="dxa"), el("left", w=108, type="dxa"),
                 el("bottom", w=0, type="dxa"), el("right", w=108, type="dxa"))),
           type="table", default="1", styleId="TableNormal")
    )
    styles.append(
        el("style", el("name", val="No List"), el("uiPriority", val=99),
           el("semiHidden"), el("unhideWhenUsed"),
           type="numbering", default="1", styleId="NoList")
    )
    # TOC entries are hyperlinks (\h); keep them looking like plain text.
    styles.append(
        el("style", el("name", val="Hyperlink"), el("basedOn", val="DefaultParagraphFont"),
           el("uiPriority", val=99), el("unhideWhenUsed"),
           type="character", styleId=HYPERLINK_ID)
    )

    body_id = STYLE_IDS["body"]
    for key, sid in STYLE_IDS.items():
        spec = profile.styles[key]
        if key == "normal":
            styles.append(_style(sid, spec, profile, default=True, based_on=None))
        elif key == "footnote_ref":
            styles.append(_style(sid, spec, profile, based_on="DefaultParagraphFont"))
        elif key == "header":
            ppr = _ppr(profile, spec, border_bottom=profile.header.border)
            styles.append(_style(sid, spec, profile, ppr=ppr))
        elif key.startswith("heading_"):
            styles.append(_style(sid, spec, profile, next_id=body_id))
        else:
            styles.append(_style(sid, spec, profile))

    for key in TEXT_KEYS:
        for (after_table, math), suffix in _VARIANT_SUFFIX.items():
            base = profile.styles[key]
            name = base.name + ("（表后）" if after_table else "") + ("（含行内公式）" if math else "")
            spec = base.model_copy(
                update={"before": profile.table.space_after if after_table else base.before, "name": name}
            )
            ppr = _ppr(profile, spec, at_least=math)
            styles.append(_style(STYLE_IDS[key] + suffix, spec, profile, ppr=ppr))

    gap = profile.styles["equation_cell"].model_copy(
        update={"name": "公式间隔", "size": 1.0, "line": Length(1, "pt"), "before": Length(0, "pt"), "after": Length(0, "pt")}
    )
    styles.append(_style(EQUATION_GAP_ID, gap, profile))

    base = profile.styles["reference"]
    for i, tier in enumerate(profile.references.tiers):
        spec = base.model_copy(update={"name": f"{base.name}{i + 1}"})
        # explicit tab stop at the hanging indent so the tab after "[n]" lands there
        ppr = _ppr(profile, spec, hanging=tier.indent, extra_tabs=[TabStop(pos=tier.indent)])
        styles.append(_style(reference_style_id(i), spec, profile, ppr=ppr))
```

**`src/thesis_format/layout/settings.py`**

```python
"""settings.xml: update-fields flag, compatibility mode and math font."""
from __future__ import annotations

from docx.document import Document
from docx.oxml import parse_xml

from thesis_format.profile import Profile

#: Word 2013+ layout. Section breaks (next page) keep the space-before of the
#: first paragraph in this mode; see the plan's research notes.
COMPAT_MODE = 15

_NS = (
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
)


def apply_settings(doc: Document, profile: Profile, *, footnotes: bool) -> None:
    """Rebuild settings.xml. Element order follows the CT_Settings schema."""
    parts = [
        '<w:zoom w:percent="100"/>',
        '<w:defaultTabStop w:val="420"/>',
        '<w:characterSpacingControl w:val="doNotCompress"/>',
    ]
    if profile.toc.update_fields_on_open:
        parts.append('<w:updateFields w:val="true"/>')
    if footnotes:
        parts.append('<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>')
    parts.append(
        "<w:compat>"
        '<w:useFELayout/>'
        f'<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{COMPAT_MODE}"/>'
        '<w:compatSetting w:name="overrideTableStyleFontSizeAndJustification" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>'
        '<w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>'
        '<w:compatSetting w:name="doNotFlipMirrorIndents" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>'
        "</w:compat>"
    )
    parts.append(f'<m:mathPr><m:mathFont m:val="{profile.fonts.math}"/></m:mathPr>')
    parts.append('<w:themeFontLang w:val="en-US" w:eastAsia="zh-CN"/>')
    parts.append('<w:decimalSymbol w:val="."/>')
    parts.append('<w:listSeparator w:val=","/>')
    new = parse_xml(f"<w:settings {_NS}>{''.join(parts)}</w:settings>")
    root = doc.settings.element
    for child in list(root):
        root.remove(child)
    for child in list(new):
        root.append(child)
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/test_layout_styles.py -q`
Expected: `17 passed`

再跑一遍全量测试，确认没有破坏前面的任务：

Run: `uv run pytest -q`
Expected: 全部通过，没有 `failed` 和 `error`（没有设置 `OOXML_XSD_DIR` 时有 1 个 `skipped`）

- [ ] **Step 5: 提交**


```bash
git add src/thesis_format/layout tests/test_layout_styles.py
git commit -m "feat(layout): add blank document, style sheet and settings writers" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```


### Task 5: 分节、页码格式、页眉、页脚

对应设计文档 §7 的「分节」「页眉」「页脚」。

要点：
- 每节的 `sectPr` 放进本节最后一个内容段落的 `pPr` 里，不额外插空段落（原因见后面「研究结论」第 1 条）。节以表格结尾时才补一个空段落，因为 Word 要求表格后面有段落。
- 每节写明 `w:pgNumType` 的 `fmt`；只有一组页码的第一节写 `start=1`，其余节续号。
- 每节单独的页眉部件和页脚部件，不链接到前一节。页眉是「左边固定文字 + 制表符 + 右边章名」，制表位和下边框都在 `Header` 样式里。页脚是居中段落里放一个 `PAGE` 域，没有文本框、没有缩进。
- 一个段落只能带一个 `sectPr`：如果本节没有任何内容、上一个段落已经带着 `sectPr`，就补一个新段落来放，不会在同一个 `pPr` 里写出两个 `sectPr`（违反 schema）。
- A4 的 twips 固定写 11906 × 16838（Word 自己写的值）。直接换算 297 mm 会得到 16839。
- 页眉右侧文字超过 `header.max_right_chars` 时往警告列表里加一条。
- `report.py` 里的 `BuildWarning` 是整个 build 过程共用的警告类型。

**Files:**
- Create: `src/thesis_format/report.py`
- Create: `src/thesis_format/layout/fields.py`
- Create: `src/thesis_format/layout/sections.py`
- Test: `tests/test_layout_sections.py`

- [ ] **Step 1: 写失败的测试**

把下面的文件原样写入：`tests/test_layout_sections.py`。

**`tests/test_layout_sections.py`**

```python
import pytest
from docx import Document
from docx.oxml.ns import qn

from thesis_format.layout.package import new_document, save_document
from thesis_format.layout.sections import SectionPlan, close_section
from thesis_format.layout.settings import apply_settings
from thesis_format.layout.styles import build_styles
from thesis_format.layout.xmlutil import el, new_paragraph, text_of, text_run
from thesis_format.profile import load_profile
from thesis_format.report import BuildWarning


@pytest.fixture(scope="module")
def profile():
    return load_profile("bigc")


def para(doc, text, style="ThesisBody"):
    p = new_paragraph(style)
    p.append(text_run(text))
    body = doc.element.body
    body.insert(len(body) - 1, p)  # before the body-level sectPr
    return p


def make(profile, warnings=None):
    doc = new_document()
    build_styles(doc, profile)
    apply_settings(doc, profile, footnotes=False)
    para(doc, "摘要内容")
    close_section(doc, SectionPlan("abstract", "摘要", "upperRoman", 1), profile, last=False, warnings=warnings)
    para(doc, "第一章内容")
    close_section(doc, SectionPlan("chapter", "绪论", "decimal", 1), profile, last=False, warnings=warnings)
    para(doc, "致谢内容")
    close_section(doc, SectionPlan("ack", "致谢", "decimal", None), profile, last=True, warnings=warnings)
    return doc


def test_three_sections_with_page_number_formats(profile, tmp_path):
    save_document(make(profile), tmp_path / "t.docx")
    doc = Document(tmp_path / "t.docx")
    assert len(doc.sections) == 3
    got = []
    for s in doc.sections:
        pg = s._sectPr.find(qn("w:pgNumType"))
        got.append((pg.get(qn("w:fmt")), pg.get(qn("w:start"))))
        assert s._sectPr.find(qn("w:type")).get(qn("w:val")) == "nextPage"
    assert got == [("upperRoman", "1"), ("decimal", "1"), ("decimal", None)]


def test_page_geometry(profile, tmp_path):
    save_document(make(profile), tmp_path / "t.docx")
    sect = Document(tmp_path / "t.docx").sections[0]._sectPr
    pg_sz, pg_mar = sect.find(qn("w:pgSz")), sect.find(qn("w:pgMar"))
    assert (pg_sz.get(qn("w:w")), pg_sz.get(qn("w:h"))) == ("11906", "16838")
    assert {k: pg_mar.get(qn(f"w:{k}")) for k in ("top", "bottom", "left", "right", "gutter", "header", "footer")} == {
        "top": "1701", "bottom": "1417", "left": "1417", "right": "1417",
        "gutter": "567", "header": "907", "footer": "850",
    }


def test_each_section_has_own_header_and_page_footer(profile, tmp_path):
    save_document(make(profile), tmp_path / "t.docx")
    doc = Document(tmp_path / "t.docx")
    rights = []
    for s in doc.sections:
        assert not s.header.is_linked_to_previous
        assert not s.footer.is_linked_to_previous
        p = s.header.paragraphs[0]
        assert p.style.style_id == "Header"
        assert p.text == "北京印刷学院硕士学位论文\t" + p.text.split("\t")[1]
        rights.append(p.text.split("\t")[1])
        assert "PAGE" in s.footer._element.xml
        assert s.footer.paragraphs[0].style.style_id == "Footer"
    assert rights == ["摘要", "绪论", "致谢"]
    assert len({s.header.part.partname for s in doc.sections}) == 3


def test_section_break_lives_in_the_last_paragraph_not_an_empty_one(profile, tmp_path):
    save_document(make(profile), tmp_path / "t.docx")
    doc = Document(tmp_path / "t.docx")
    texts = [p.text for p in doc.paragraphs]
    assert texts == ["摘要内容", "第一章内容", "致谢内容"]  # no empty paragraphs
    assert doc.paragraphs[0]._p.pPr.find(qn("w:sectPr")) is not None


def test_section_ending_with_a_table_gets_a_closing_paragraph(profile):
    doc = new_document()
    build_styles(doc, profile)
    para(doc, "x")
    body = doc.element.body
    body.insert(len(body) - 1, el("tbl"))
    close_section(doc, SectionPlan("symbols", "主要符号说明", "upperRoman", None), profile, last=False)
    tags = [c.tag.split("}")[1] for c in body]
    assert tags == ["p", "tbl", "p", "sectPr"]


def test_long_header_text_warns(profile):
    warnings: list[BuildWarning] = []
    doc = new_document()
    build_styles(doc, profile)
    para(doc, "x")
    close_section(doc, SectionPlan("chapter", "这是一个非常非常非常非常非常非常非常非常非常非常长的章名称啊啊啊", "decimal", 1), profile, last=True, warnings=warnings)
    assert [w.kind for w in warnings] == ["header"]


def test_an_empty_section_gets_its_own_paragraph_so_no_paragraph_carries_two_sect_prs(profile, tmp_path):
    doc = new_document()
    build_styles(doc, profile)
    para(doc, "内容")
    close_section(doc, SectionPlan("a", "甲", "decimal", 1), profile, last=False)
    close_section(doc, SectionPlan("b", "乙", "decimal", None), profile, last=False)  # nothing added in between
    close_section(doc, SectionPlan("c", "丙", "decimal", None), profile, last=True)
    paragraphs = doc.element.body.findall(qn("w:p"))
    assert [len(p.xpath("w:pPr/w:sectPr")) for p in paragraphs] == [1, 1]
    save_document(doc, tmp_path / "t.docx")
    assert [s.header.paragraphs[0].text.split("\t")[1] for s in Document(tmp_path / "t.docx").sections] == ["甲", "乙", "丙"]


def test_footer_is_a_complete_page_field_with_preserved_space(profile, tmp_path):
    save_document(make(profile), tmp_path / "t.docx")
    doc = Document(tmp_path / "t.docx")
    for section in doc.sections:
        (p,) = section.footer._element.findall(qn("w:p"))
        steps = []
        for run in p.findall(qn("w:r")):
            fld = run.find(qn("w:fldChar"))
            if fld is not None:
                steps.append(fld.get(qn("w:fldCharType")))
            elif run.find(qn("w:instrText")) is not None:
                instr = run.find(qn("w:instrText"))
                assert instr.get("{http://www.w3.org/XML/1998/namespace}space") == "preserve"
                steps.append("instr:" + instr.text.strip())
            else:
                steps.append("text:" + text_of(run))
        assert steps == ["begin", "instr:PAGE", "separate", "text:1", "end"]
        assert all(f.get(qn("w:dirty")) is None for f in p.xpath(".//w:fldChar"))  # PAGE updates by itself
        assert p.find(qn("w:pPr")).find(qn("w:ind")) is None
```

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest tests/test_layout_sections.py -q`
Expected: FAIL，`ModuleNotFoundError: No module named 'thesis_format.layout.sections'`

- [ ] **Step 3: 写实现**

把下面的文件原样写入：`src/thesis_format/report.py`、`src/thesis_format/layout/fields.py`、`src/thesis_format/layout/sections.py`。

**`src/thesis_format/report.py`**

```python
"""Warnings collected while building (shown to the user, never raised)."""
from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class BuildWarning:
    kind: str  # "math" | "header" | "table" | ...
    message: str
    location: str = ""  # e.g. "thesis.md:42"

    def __str__(self) -> str:
        where = f"{self.location}: " if self.location else ""
        return f"[{self.kind}] {where}{self.message}"
```

**`src/thesis_format/layout/fields.py`**

```python
"""Complex fields (begin / instruction / separate / result / end)."""
from __future__ import annotations

from lxml import etree

from thesis_format.layout.xmlutil import el, text_run


def _fld(kind: str, dirty: bool = False) -> etree._Element:
    return el("r", el("fldChar", fldCharType=kind, dirty="true" if dirty else None))


def tc_field(entry: str, level: int) -> list[etree._Element]:
    """Hidden ``TC`` field: the entry a ``TOC ... \\f`` field collects (it has no visible result)."""

    def hidden(child: etree._Element) -> etree._Element:
        return el("r", el("rPr", el("vanish")), child)

    instr = el("instrText")
    instr.text = f' TC "{entry}" \\l {level} '
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return [
        hidden(el("fldChar", fldCharType="begin")),
        hidden(instr),
        hidden(el("fldChar", fldCharType="end")),
    ]


def complex_field(instruction: str, placeholder: str, *, dirty: bool = False) -> list[etree._Element]:
    """Runs for a complete field. ``placeholder`` is the cached result text.

    ``dirty`` sets ``w:dirty="true"`` on the begin mark (CT_FldChar in ECMA-376): the
    result is stale and the application should update it when the file is opened.
    """
    instr = el("instrText")
    instr.text = f" {instruction} "
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return [
        _fld("begin", dirty),
        el("r", instr),
        _fld("separate"),
        text_run(placeholder),
        _fld("end"),
    ]
```

**`src/thesis_format/layout/sections.py`**

```python
"""Sections: page setup, page number format, header and footer.

Every section is closed explicitly with :func:`close_section`. The ``sectPr``
goes into the last paragraph of the section (not into an extra empty paragraph),
because an empty paragraph in front of the section break can change whether the
next page keeps the space-before of its first paragraph.
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Optional

from docx.document import Document
from docx.oxml.ns import qn
from docx.section import Section
from lxml import etree

from thesis_format.layout.fields import complex_field
from thesis_format.layout.styles import style_id
from thesis_format.layout.xmlutil import el, new_paragraph, tab_run, text_run
from thesis_format.profile import Profile
from thesis_format.report import BuildWarning


@dataclass
class SectionPlan:
    key: str                  # "abstract", "chapter", "references", ...
    header_right: str         # right-hand header text
    num_fmt: str              # "upperRoman" | "decimal" ...
    num_start: Optional[int]  # restart value; None continues the previous section


def page_twips(profile: Profile) -> tuple[int, int]:
    width, height = profile.page.width, profile.page.height
    if abs(width.mm() - 210) < 0.01 and abs(height.mm() - 297) < 0.01:
        return 11906, 16838  # the exact A4 values Word writes
    return width.twips(), height.twips()


def _sect_pr(plan: SectionPlan, profile: Profile) -> etree._Element:
    page = profile.page
    width, height = page_twips(profile)
    pg_num = {"fmt": plan.num_fmt}
    if plan.num_start is not None:
        pg_num["start"] = plan.num_start
    return el(
        "sectPr",
        el("type", val="nextPage"),
        el("pgSz", w=width, h=height),
        el(
            "pgMar",
            top=page.margin_top.twips(),
            right=page.margin_right.twips(),
            bottom=page.margin_bottom.twips(),
            left=page.margin_left.twips(),
            header=page.header_distance.twips(),
            footer=page.footer_distance.twips(),
            gutter=page.gutter.twips(),
        ),
        el("pgNumType", **pg_num),
        el("cols", space=720),
    )


def _fill_header(section: Section, profile: Profile, right_text: str) -> None:
    header = section.header
    header.is_linked_to_previous = False
    hdr = header._element
    for p in list(hdr):
        hdr.remove(p)
    p = new_paragraph(style_id("header"))
    p.append(text_run(profile.header.left_text))
    p.append(tab_run())
    p.append(text_run(right_text))
    hdr.append(p)


def _fill_footer(section: Section, profile: Profile) -> None:
    footer = section.footer
    footer.is_linked_to_previous = False
    ftr = footer._element
    for p in list(ftr):
        ftr.remove(p)
    p = new_paragraph(style_id("footer"))
    for run in complex_field("PAGE", "1"):
        p.append(run)
    ftr.append(p)


def close_section(doc: Document, plan: SectionPlan, profile: Profile, *,
                  last: bool, warnings: list[BuildWarning] | None = None) -> Section:
    """Finish the content added so far as one section and set it up."""
    body = doc.element.body
    sect_pr = _sect_pr(plan, profile)
    if last:
        old = body.find(qn("w:sectPr"))
        if old is not None:
            body.remove(old)
        body.append(sect_pr)
    else:
        content = [c for c in body if c.tag != qn("w:sectPr")]
        tail = content[-1] if content else None
        # a paragraph can carry only one sectPr: an empty section gets a paragraph of its own
        if tail is None or tail.tag != qn("w:p") or tail.find(qn("w:pPr") + "/" + qn("w:sectPr")) is not None:
            tail = new_paragraph()
            body.insert(len(content), tail)
        ppr = tail.find(qn("w:pPr"))
        if ppr is None:
            ppr = el("pPr")
            tail.insert(0, ppr)
        ppr.append(sect_pr)
    section = Section(sect_pr, doc.part)
    _fill_header(section, profile, plan.header_right)
    _fill_footer(section, profile)
    if warnings is not None and len(plan.header_right) > profile.header.max_right_chars:
        warnings.append(
            BuildWarning(
                "header",
                f"页眉右侧文字「{plan.header_right}」超过 {profile.header.max_right_chars} 个字，可能一行放不下",
            )
        )
    return section
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/test_layout_sections.py -q`
Expected: `8 passed`

再跑一遍全量测试，确认没有破坏前面的任务：

Run: `uv run pytest -q`
Expected: 全部通过，没有 `failed` 和 `error`（没有设置 `OOXML_XSD_DIR` 时有 1 个 `skipped`）

- [ ] **Step 5: 提交**


```bash
git add src/thesis_format/report.py src/thesis_format/layout/fields.py src/thesis_format/layout/sections.py tests/test_layout_sections.py
git commit -m "feat(layout): add sections, page number formats, headers and footers" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```


### Task 6: 目录域、图清单、表清单

对应设计文档 §7 的「目录」。

要点：
- 域写成完整结构：begin、域代码、separate、占位文字都在第一个段落里，`end` 单独放在下一个段落里。这是 Word 自己生成目录的布局，更新域时只会改写域结果，不会碰到后面的分节符。
- 主目录：`TOC \o "1-3" \h \z \u \f`。末尾的 `\f` 让目录同时收录 TC 域，声明页的那一项靠它进目录（见「研究结论」第 3 条）。声明页改用退路（`in_toc: true`）时不写 `\f`。图清单、表清单：`TOC \h \z \t "图题,1"`、`TOC \h \z \t "表题,1"`，样式名取自配置里 `figure_caption`、`table_caption` 的 `name`，保证和样式表里的名字完全一致。
- 目录、图清单、表清单的域，`begin` 上带 `w:dirty="true"`（ECMA-376 的 `CT_FldChar` 里有这个属性，意思是域结果已经过期，打开时应当更新）。它和 `settings.xml` 里的 `updateFields` 互为补充，见「研究结论」第 4 条。PAGE 域不带，它本来就随页码自动更新。
- 「目录」标题用 `TOC Heading` 样式，没有大纲级别，所以不进目录。图清单、表清单、主要符号说明的标题用 `Heading 1`，作为一级条目进目录（规范 4.5）。
- 条目套用 `toc 1` 的说法，来自对 `\t` 开关行为的调研，没有官方文档逐字确认，见「研究结论」第 2 条，最后一个任务里有实测项。

**Files:**
- Create: `src/thesis_format/layout/toc.py`
- Test: `tests/test_layout_toc.py`

- [ ] **Step 1: 写失败的测试**

把下面的文件原样写入：`tests/test_layout_toc.py`。

**`tests/test_layout_toc.py`**

```python
import pytest
from docx.oxml.ns import qn

from thesis_format.layout.xmlutil import text_of
from thesis_format.layout.package import new_document
from thesis_format.layout.toc import add_list, add_toc, list_instruction, main_toc_instruction
from thesis_format.profile import load_profile


@pytest.fixture(scope="module")
def profile():
    return load_profile("bigc")


def field_parts(p):
    kinds = []
    for run in p.findall(qn("w:r")):
        fld = run.find(qn("w:fldChar"))
        if fld is not None:
            kinds.append(fld.get(qn("w:fldCharType")))
        elif run.find(qn("w:instrText")) is not None:
            kinds.append("instr:" + run.find(qn("w:instrText")).text.strip())
        else:
            kinds.append("text:" + "".join(t.text for t in run.findall(qn("w:t"))))
    return kinds


def test_main_toc_is_a_complete_field(profile):
    doc = new_document()
    add_toc(doc, profile)
    title, first, last = doc.element.body.findall(qn("w:p"))
    assert title.xpath("string(w:pPr/w:pStyle/@w:val)") == "TOCHeading"
    assert text_of(title) == "目录"
    assert field_parts(first) == [
        "begin",
        'instr:TOC \\o "1-3" \\h \\z \\u \\f',
        "separate",
        "text:请右键更新域以生成目录",
    ]
    assert field_parts(last) == ["end"]  # the closing paragraph, like Word's own TOC


def test_figure_and_table_lists_use_style_name_switch(profile):
    assert list_instruction(profile, "figures") == 'TOC \\h \\z \\t "图题,1"'
    assert list_instruction(profile, "tables") == 'TOC \\h \\z \\t "表题,1"'
    # \f lets the TOC collect the declaration page's TC field
    assert main_toc_instruction(profile) == 'TOC \\o "1-3" \\h \\z \\u \\f'


def test_list_title_is_heading_1_so_it_is_listed_in_the_toc(profile):
    doc = new_document()
    add_list(doc, profile, "figures")
    title, first, last = doc.element.body.findall(qn("w:p"))
    assert title.xpath("string(w:pPr/w:pStyle/@w:val)") == "Heading1"
    assert text_of(title) == "图清单"
    assert field_parts(first)[1] == 'instr:TOC \\h \\z \\t "图题,1"'


def test_toc_and_list_fields_are_marked_dirty_so_they_update_when_opened(profile):
    doc = new_document()
    add_toc(doc, profile)
    add_list(doc, profile, "tables")
    begins = doc.element.body.xpath('.//w:fldChar[@w:fldCharType="begin"]')
    assert [b.get(qn("w:dirty")) for b in begins] == ["true", "true"]
    ends = doc.element.body.xpath('.//w:fldChar[@w:fldCharType="end"]')
    assert [e.get(qn("w:dirty")) for e in ends] == [None, None]


def test_table_list_uses_the_table_caption_style_name(profile):
    doc = new_document()
    add_list(doc, profile, "tables")
    title, first, last = doc.element.body.findall(qn("w:p"))
    assert text_of(title) == "表清单"
    assert title.xpath("string(w:pPr/w:pStyle/@w:val)") == "Heading1"
    assert field_parts(first) == ['begin', 'instr:TOC \\h \\z \\t "表题,1"', "separate", "text:请右键更新域以生成清单"]
    assert field_parts(last) == ["end"]
```

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest tests/test_layout_toc.py -q`
Expected: FAIL，`ModuleNotFoundError: No module named 'thesis_format.layout.toc'`

- [ ] **Step 3: 写实现**

把下面的文件原样写入：`src/thesis_format/layout/toc.py`。

**`src/thesis_format/layout/toc.py`**

```python
"""Table of contents and the figure / table lists, written as TOC fields.

A field is written complete (begin, instruction, separate, placeholder, end) so
the page is not blank before the user updates fields. ``settings.xml`` also asks
the application to update fields when the file is opened.
"""
from __future__ import annotations

from docx.document import Document

from thesis_format.layout.fields import complex_field
from thesis_format.layout.styles import style_id
from thesis_format.layout.xmlutil import append_to_body, new_paragraph, text_run
from thesis_format.profile import Profile

#: list keys -> the style (profile key) whose paragraphs they collect
LIST_STYLE_KEY = {"figures": "figure_caption", "tables": "table_caption"}


def main_toc_instruction(profile: Profile) -> str:
    """``\\f`` makes the TOC also collect TC fields (the declaration page entry)."""
    base = f'TOC \\o "1-{profile.toc.levels}" \\h \\z \\u'
    return base + (" \\f" if profile.declaration_toc_entry else "")


def list_instruction(profile: Profile, key: str) -> str:
    # The style name in \t must match the real style name exactly. The list
    # separator inside \t follows the system list separator (see research notes).
    name = profile.styles[LIST_STYLE_KEY[key]].name
    return f'TOC \\h \\z \\t "{name},1"'


def _add_field(doc: Document, profile: Profile, instruction: str, placeholder: str) -> None:
    """begin / instruction / separate / placeholder in one paragraph, ``end`` in the next.

    This is how Word itself lays out a TOC: the closing paragraph carries the
    field end (and, here, the section break), so updating the field never
    touches the section properties.
    """
    runs = complex_field(instruction, placeholder, dirty=True)
    first = new_paragraph(style_id("toc_1"))
    for run in runs[:-1]:
        first.append(run)
    last = new_paragraph(style_id("toc_1"))
    last.append(runs[-1])
    append_to_body(doc, first)
    append_to_body(doc, last)


def add_toc(doc: Document, profile: Profile) -> None:
    """Title ("目录", not itself listed) and the TOC field."""
    title = new_paragraph(style_id("toc_title"))
    title.append(text_run(profile.parts["toc"].title))
    append_to_body(doc, title)
    _add_field(doc, profile, main_toc_instruction(profile), profile.toc.placeholder)


def add_list(doc: Document, profile: Profile, key: str) -> None:
    """Title as a level-1 heading (it is listed in the TOC) and a ``\\t`` TOC field."""
    title = new_paragraph(style_id("heading_1"))
    title.append(text_run(profile.parts[key].title))
    append_to_body(doc, title)
    _add_field(doc, profile, list_instruction(profile, key), profile.toc.list_placeholder)
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/test_layout_toc.py -q`
Expected: `5 passed`

再跑一遍全量测试，确认没有破坏前面的任务：

Run: `uv run pytest -q`
Expected: 全部通过，没有 `failed` 和 `error`（没有设置 `OOXML_XSD_DIR` 时有 1 个 `skipped`）

- [ ] **Step 5: 提交**


```bash
git add src/thesis_format/layout/toc.py tests/test_layout_toc.py
git commit -m "feat(layout): add TOC field and figure/table list fields" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```


### Task 7: 三线表

对应设计文档 §7 的「三线表」。

要点：
- 表格边框和每个单元格的边框都写。单元格边框会盖过表格边框：只清表格边框，单元格边框照样显示；只在表格上画线，又会被单元格里的 `nil` 盖掉。
- 线宽按「水平分界线」算：顶线（第 0 行上面）1.5 磅，表头最后一行下面 0.75 磅，底线 1.5 磅，其他分界线不画。每个单元格的上边框取它上面那条分界线，下边框取它下面那条，所以相邻单元格的值互相一致。
- 多行表头：所有表头行都带 `tblHeader`（跨页重复），表头线画在最后一个表头行下面。合并单元格（`gridSpan`、`vMerge`）的续格也带同样的边框。
- 表格居中、固定布局、每行不跨页拆开（`cantSplit`）。

**Files:**
- Create: `src/thesis_format/layout/tables.py`
- Test: `tests/test_layout_tables.py`

- [ ] **Step 1: 写失败的测试**

把下面的文件原样写入：`tests/test_layout_tables.py`。

**`tests/test_layout_tables.py`**

```python
import pytest
from docx.oxml.ns import qn

from thesis_format.layout.package import new_document
from thesis_format.layout.tables import TableCell, add_three_line_table
from thesis_format.layout.xmlutil import text_of, text_run
from thesis_format.profile import load_profile


@pytest.fixture(scope="module")
def profile():
    return load_profile("bigc")


def cell(text, **kw):
    return TableCell([text_run(text)] if text else [], **kw)


def borders(tc):
    b = tc.find(qn("w:tcPr")).find(qn("w:tcBorders"))
    return {side.tag.split("}")[1]: (side.get(qn("w:val")), side.get(qn("w:sz"))) for side in b}


def simple(profile, header_rows=1):
    doc = new_document()
    rows = [[cell("项目"), cell("值")], [cell("a"), cell("1")], [cell("b"), cell("2")]]
    return add_three_line_table(doc, profile, rows, header_rows)


def test_rules_are_1_5_0_75_1_5_and_nothing_else(profile):
    tbl = simple(profile)
    rows = tbl.findall(qn("w:tr"))
    top = [borders(tc) for tc in rows[0].findall(qn("w:tc"))]
    mid = [borders(tc) for tc in rows[1].findall(qn("w:tc"))]
    last = [borders(tc) for tc in rows[2].findall(qn("w:tc"))]
    assert top[0] == {"top": ("single", "12"), "left": ("nil", None), "bottom": ("single", "6"), "right": ("nil", None)}
    assert mid[0] == {"top": ("single", "6"), "left": ("nil", None), "bottom": ("nil", None), "right": ("nil", None)}
    assert last[1] == {"top": ("nil", None), "left": ("nil", None), "bottom": ("single", "12"), "right": ("nil", None)}


def test_table_level_borders_have_only_top_and_bottom(profile):
    b = simple(profile).find(qn("w:tblPr")).find(qn("w:tblBorders"))
    got = {s.tag.split("}")[1]: s.get(qn("w:val")) for s in b}
    assert got == {"top": "single", "left": "nil", "bottom": "single", "right": "nil", "insideH": "nil", "insideV": "nil"}


def test_header_rows_repeat_and_table_is_centered_fixed(profile):
    tbl = simple(profile, header_rows=1)
    flags = [r.find(qn("w:trPr")).find(qn("w:tblHeader")) is not None for r in tbl.findall(qn("w:tr"))]
    assert flags == [True, False, False]
    assert tbl.find(qn("w:tblPr")).find(qn("w:jc")).get(qn("w:val")) == "center"
    assert [g.get(qn("w:w")) for g in tbl.find(qn("w:tblGrid"))] == ["4252", "4252"]
    assert all(tr.find(qn("w:trPr")).find(qn("w:cantSplit")) is not None for tr in tbl.findall(qn("w:tr")))


def test_multi_row_header_with_merged_cells(profile):
    doc = new_document()
    rows = [
        [cell("方法", vmerge="restart"), cell("误差", colspan=2), cell("耗时", vmerge="restart")],
        [cell("", vmerge="continue"), cell("均值"), cell("最大值"), cell("", vmerge="continue")],
        [cell("A"), cell("1"), cell("2"), cell("3")],
    ]
    tbl = add_three_line_table(doc, profile, rows, header_rows=2)
    trs = tbl.findall(qn("w:tr"))
    assert [t.find(qn("w:trPr")).find(qn("w:tblHeader")) is not None for t in trs] == [True, True, False]
    first = trs[0].findall(qn("w:tc"))
    assert first[1].find(qn("w:tcPr")).find(qn("w:gridSpan")).get(qn("w:val")) == "2"
    assert first[1].find(qn("w:tcPr")).find(qn("w:tcW")).get(qn("w:w")) == "4252"
    assert first[0].find(qn("w:tcPr")).find(qn("w:vMerge")).get(qn("w:val")) == "restart"
    second = trs[1].findall(qn("w:tc"))
    assert second[0].find(qn("w:tcPr")).find(qn("w:vMerge")) is not None
    # the header rule sits under the LAST header row, including the continued merge cells
    assert borders(second[0])["bottom"] == ("single", "6")
    assert borders(second[1])["bottom"] == ("single", "6")
    assert borders(first[1])["bottom"] == ("nil", None)  # no rule between header rows
    assert borders(trs[2].findall(qn("w:tc"))[0])["top"] == ("single", "6")


def test_cells_use_the_table_text_style_and_keep_content(profile):
    tbl = simple(profile)
    assert tbl.xpath("string(.//w:tc[1]/w:p/w:pPr/w:pStyle/@w:val)") == "TableText"
    assert text_of(tbl) == "项目值a1b2"


def test_explicit_widths_are_used(profile):
    doc = new_document()
    rows = [[cell("a"), cell("b"), cell("c")]]
    tbl = add_three_line_table(doc, profile, rows, 1, widths=[1000, 2000, 3000])
    assert [g.get(qn("w:w")) for g in tbl.find(qn("w:tblGrid"))] == ["1000", "2000", "3000"]
    assert tbl.find(qn("w:tblPr")).find(qn("w:tblW")).get(qn("w:w")) == "6000"


def test_table_level_rule_weights_are_1_5_pt(profile):
    b = simple(profile).find(qn("w:tblPr")).find(qn("w:tblBorders"))
    sizes = {s.tag.split("}")[1]: s.get(qn("w:sz")) for s in b}
    assert sizes == {"top": "12", "left": None, "bottom": "12", "right": None, "insideH": None, "insideV": None}
```

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest tests/test_layout_tables.py -q`
Expected: FAIL，`ModuleNotFoundError: No module named 'thesis_format.layout.tables'`

- [ ] **Step 3: 写实现**

把下面的文件原样写入：`src/thesis_format/layout/tables.py`。

**`src/thesis_format/layout/tables.py`**

```python
"""Three-line tables (顶线、表头线、底线), with repeating header rows.

Both the table borders and every cell border are written, because a cell-level
border overrides the table-level one: clearing only the table borders would
leave cell borders visible, and drawing rules only on the table would be
overridden by cell-level ``nil``.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Optional

from docx.document import Document
from lxml import etree

from thesis_format.layout.styles import style_id
from thesis_format.layout.xmlutil import append_to_body, el, new_paragraph
from thesis_format.profile import Length, Profile


@dataclass
class TableCell:
    nodes: list[etree._Element] = field(default_factory=list)  # runs for the cell paragraph
    colspan: int = 1
    vmerge: Optional[str] = None  # "restart" (first cell of a merge) | "continue"


def _eighths(length: Length) -> int:
    return int(round(length.pt() * 8))


def _edge(tag: str, eighths: int | None) -> etree._Element:
    if not eighths:
        return el(tag, val="nil")
    return el(tag, val="single", sz=eighths, space=0, color="auto")


def _boundaries(profile: Profile, n_rows: int, header_rows: int) -> list[int]:
    """Line weight (1/8 pt) on each horizontal boundary 0..n_rows; 0 = no line."""
    lines = [0] * (n_rows + 1)
    if 0 < header_rows < n_rows:
        lines[header_rows] = _eighths(profile.table.header_rule)
    lines[0] = _eighths(profile.table.top_rule)
    lines[n_rows] = _eighths(profile.table.bottom_rule)
    return lines


def add_three_line_table(doc: Document, profile: Profile, rows: list[list[TableCell]],
                         header_rows: int, widths: list[int] | None = None) -> etree._Element:
    n_cols = sum(c.colspan for c in rows[0])
    if widths is None:
        each = profile.page.text_width.twips() // n_cols
        widths = [each] * n_cols
    lines = _boundaries(profile, len(rows), header_rows)

    tbl = el(
        "tbl",
        el(
            "tblPr",
            el("tblW", w=sum(widths), type="dxa"),
            el("jc", val="center"),
            el(
                "tblBorders",
                _edge("top", lines[0]),
                _edge("left", None),
                _edge("bottom", lines[-1]),
                _edge("right", None),
                _edge("insideH", None),
                _edge("insideV", None),
            ),
            el("tblLayout", type="fixed"),
        ),
        el("tblGrid", *[el("gridCol", w=w) for w in widths]),
    )
    for r, cells in enumerate(rows):
        trpr = el("trPr", el("cantSplit"))
        if r < header_rows:
            trpr.append(el("tblHeader"))
        tr = el("tr", trpr)
        col = 0
        for cell in cells:
            width = sum(widths[col : col + cell.colspan])
            col += cell.colspan
            tcpr = el("tcPr", el("tcW", w=width, type="dxa"))
            if cell.colspan > 1:
                tcpr.append(el("gridSpan", val=cell.colspan))
            if cell.vmerge == "restart":
                tcpr.append(el("vMerge", val="restart"))
            elif cell.vmerge == "continue":
                tcpr.append(el("vMerge"))
            tcpr.append(
                el(
                    "tcBorders",
                    _edge("top", lines[r]),
                    _edge("left", None),
                    _edge("bottom", lines[r + 1]),
                    _edge("right", None),
                )
            )
            tcpr.append(el("vAlign", val="center"))
            p = new_paragraph(style_id("table_text"))
            for node in cell.nodes:
                p.append(node)
            tr.append(el("tc", tcpr, p))
        tbl.append(tr)
    append_to_body(doc, tbl)
    return tbl
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/test_layout_tables.py -q`
Expected: `7 passed`

再跑一遍全量测试，确认没有破坏前面的任务：

Run: `uv run pytest -q`
Expected: 全部通过，没有 `failed` 和 `error`（没有设置 `OOXML_XSD_DIR` 时有 1 个 `skipped`）

- [ ] **Step 5: 提交**


```bash
git add src/thesis_format/layout/tables.py tests/test_layout_tables.py
git commit -m "feat(layout): add three-line table writer" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```


### Task 8: 公式版式

对应设计文档 §7 的「公式」和 §6.3 里「转不了的公式保留原文并标红」。这里只调用 P1 的 `latex_to_omml`。

要点：
- 普通公式：一个段落，居中制表位（75 mm）和右对齐制表位（150 mm）都在 `ThesisEquation` 样式里，内容是「制表符、公式、制表符、编号」。样式是单倍行距，不能用正文的固定 20 磅，否则分式会被截断。
- 超宽公式：公式宽度超过半个版心（75 mm）时，居中制表位不再起作用，改用无边框的三列表格（左列空、中列公式、右列编号）。表格的单元格左右边距（`tblCellMar`）写成 0：默认每边留 108 twips（1.9 mm），右列 20 mm 只剩 16.2 mm，而最宽的编号「（10-12）」按 12 磅算约 18.3 mm（两个全角括号 24 磅，四个数字 24 磅，一个连字符 4 磅），放不下会折行；边距为 0 时右列有 20 mm，编号右端也正好落在版心右边界，和普通公式 150 mm 处的右制表位对齐。实际是否一行放得下，要在 WPS 里核对（Task 17 第 38 项）。
- 估宽时所有空白字符（空格、换行、制表符）都跳过，用 `str.isspace()` 判断。多行的 `aligned` 公式在源码里带缩进和换行，不跳过的话每个换行都会被算成一个符号，多行公式会被误判成超宽。
- 宽度没有渲染器就量不出来，所以用估算：把公式拆成「符号单位」，分式取分子分母较宽的一边，上下标按 0.7 个单位，多行取最宽的一行，乘以 `equation.est_char_width`（2.3 mm）。这是启发式，阈值附近的公式可能判错，需要在 WPS 里核对（见最后一个任务）。
- 转换时行间公式传 `display=True`（求和、积分的上下限在符号正上方、正下方），行内公式传 `display=False`（上下限在符号侧边）。公式放进带制表位的段落以后，Word 或 WPS 会不会把行间公式的上下限压到侧边，没有渲染器看不出来，放在人工检查点里。
- 两个超宽公式紧挨着时，中间要有一个段落：Word 会把两张紧挨着的表格合并成一张。我没法在这里验证这个行为，所以保留这个段落，但用 1 磅高的 `ThesisEquationGap` 样式，不会撑出一整行的空白。
- 估算器必须容忍不完整的输入（`\sqrt[3{x}`、结尾的反斜杠、没闭合的括号）：这类输入在转换失败、已经回退成红色原文之后不再估宽，直接保持普通版式，不会因为估宽抛异常而让整篇构建失败。
- `UnsupportedMath` 被捕获后：保留 LaTeX 原文（行间公式写成 `$$…$$`，行内公式写成 `$…$`），红色，并往警告列表加一条（位置、不支持的节点名、原文）。只捕获 `UnsupportedMath`，其他异常不吞，以免掩盖 P1 的 bug。

**Files:**
- Create: `src/thesis_format/layout/equations.py`
- Test: `tests/test_layout_equations.py`

- [ ] **Step 1: 写失败的测试**

把下面的文件原样写入：`tests/test_layout_equations.py`。

**`tests/test_layout_equations.py`**

```python
import pytest
from docx.oxml.ns import qn

from thesis_format.layout.xmlutil import text_of
from thesis_format.layout.equations import add_equation, estimate_width_mm, is_wide, units
from thesis_format.layout.package import new_document
from thesis_format.profile import load_profile


@pytest.fixture(scope="module")
def profile():
    return load_profile("bigc")


def test_units_frac_uses_wider_side_and_rows_use_widest_row():
    assert units("a+b") == 3
    assert units(r"\frac{abcd}{ef}") == 4
    assert units(r"x^{2}") == pytest.approx(1.7)
    assert units(r"\sqrt{ab}") == 3
    assert units(r"a+b \\ a+b+c+d") == 7
    assert units(r"\begin{aligned} a &= b \\ c &= d+e \end{aligned}") == 5
    assert units(r"\text{abc} + \alpha") == 5


def test_short_formula_is_not_wide_and_long_one_is(profile):
    assert not is_wide("E=mc^2", profile)
    long = "+".join(f"a_{{{i}}}x_{{{i}}}" for i in range(12))
    assert estimate_width_mm(long, profile) > 75
    assert is_wide(long, profile)


def test_normal_layout_uses_center_and_right_tabs(profile):
    doc = new_document()
    warnings = []
    add_equation(doc, profile, "E=mc^2", "（1-1）", location="t.md:5", warnings=warnings)
    (p,) = doc.element.body.findall(qn("w:p"))
    assert p.xpath("string(w:pPr/w:pStyle/@w:val)") == "ThesisEquation"
    kinds = [c.tag.split("}")[1] for c in p if c.tag != qn("w:pPr")]
    assert kinds == ["r", "oMath", "r", "r"]  # tab, formula, tab, number
    assert p.findall(qn("w:r"))[0].find(qn("w:tab")) is not None
    assert text_of(p) == "（1-1）"
    assert warnings == []


def test_display_formulas_are_converted_in_display_style(profile, monkeypatch):
    from thesis_format.layout import equations

    seen = []
    real = equations.latex_to_omml
    monkeypatch.setattr(equations, "latex_to_omml", lambda latex, display=True: seen.append(display) or real(latex))
    add_equation(new_document(), profile, "x=1", None, location="t.md:1", warnings=[])
    assert seen == [True]


def test_formula_without_number_has_only_the_centre_tab(profile):
    doc = new_document()
    add_equation(doc, profile, "E=mc^2", None, location="t.md:5", warnings=[])
    (p,) = doc.element.body.findall(qn("w:p"))
    assert [c.tag.split("}")[1] for c in p if c.tag != qn("w:pPr")] == ["r", "oMath"]


def test_wide_formula_goes_into_a_borderless_three_column_table(profile):
    doc = new_document()
    long = "+".join(f"a_{{{i}}}x_{{{i}}}" for i in range(12))
    add_equation(doc, profile, long, "（2-3）", location="t.md:9", warnings=[])
    (tbl,) = doc.element.body.findall(qn("w:tbl"))
    assert [g.get(qn("w:w")) for g in tbl.find(qn("w:tblGrid"))] == ["1134", "6236", "1134"]
    cells = tbl.findall(".//" + qn("w:tc"))
    assert len(cells) == 3
    assert cells[1].find(".//" + qn("m:oMath")) is not None
    assert text_of(cells[2]) == "（2-3）"
    assert cells[2].xpath("string(.//w:pPr/w:jc/@w:val)") == ""  # alignment comes from the style
    assert cells[2].xpath("string(.//w:pStyle/@w:val)") == "ThesisEquationNumber"
    borders = tbl.find(qn("w:tblPr")).find(qn("w:tblBorders"))
    assert {b.get(qn("w:val")) for b in borders} == {"nil"}
    for tc in cells:
        assert {b.get(qn("w:val")) for b in tc.find(qn("w:tcPr")).find(qn("w:tcBorders"))} == {"nil"}


def test_two_wide_formulas_in_a_row_are_separated_by_a_paragraph(profile):
    doc = new_document()
    long = "+".join(f"a_{{{i}}}x_{{{i}}}" for i in range(12))
    add_equation(doc, profile, long, None, location="a", warnings=[])
    add_equation(doc, profile, long, None, location="b", warnings=[])
    tags = [c.tag.split("}")[1] for c in doc.element.body]
    assert tags == ["tbl", "p", "tbl", "sectPr"]


def test_unsupported_latex_is_kept_in_red_and_reported(profile, fake_unsupported_math):
    doc = new_document()
    warnings = []
    add_equation(doc, profile, r"\unsupportedcmd{x}", "（1-2）", location="t.md:12", warnings=warnings)
    (p,) = doc.element.body.findall(qn("w:p"))
    red = p.xpath('.//w:r[w:rPr/w:color/@w:val="FF0000"]')
    assert len(red) == 1 and text_of(red[0]) == r"$$\unsupportedcmd{x}$$"
    assert len(warnings) == 1
    assert warnings[0].kind == "math" and warnings[0].location == "t.md:12"
    assert "unsupportedcmd" in warnings[0].message


@pytest.mark.parametrize(
    "broken",
    [r"\sqrt[3{x}", r"\frac{1}{", "{", "\\", r"\sqrt[", "x^", r"\begin{aligned", "a \\\\"],
)
def test_width_estimate_tolerates_incomplete_input(broken, profile):
    assert units(broken) >= 0
    assert isinstance(is_wide(broken, profile), bool)


MULTILINE = """\\begin{aligned}
    a &= b + c \\\\
    d &= e + f
\\end{aligned}"""


def test_whitespace_of_any_kind_is_ignored_by_the_width_estimate():
    one_line = r"\begin{aligned} a &= b + c \\ d &= e + f \end{aligned}"
    assert units(MULTILINE) == units(one_line) == 5  # not inflated by newlines and indentation
    assert units("\\frac\n{a}\t{bb}") == units(r"\frac{a}{bb}") == 2
    assert units("x^\n{2}") == units("x^{2}")
    assert units("a\t+\r\nb") == units("a+b") == 3


def test_a_tall_multiline_formula_is_not_wrongly_called_wide(profile):
    assert not is_wide(MULTILINE, profile)


def test_wide_equation_table_has_zero_cell_margins_and_a_fitting_number_column(profile):
    doc = new_document()
    long = "+".join(f"a_{{{i}}}x_{{{i}}}" for i in range(12))
    add_equation(doc, profile, long, "（10-12）", location="t.md:1", warnings=[])
    (tbl,) = doc.element.body.findall(qn("w:tbl"))
    margins = tbl.find(qn("w:tblPr")).find(qn("w:tblCellMar"))
    assert [(m.tag.split("}")[1], m.get(qn("w:w"))) for m in margins] == [("left", "0"), ("right", "0")]
    # The widest number "（10-12）" in 12 pt: two full-width brackets (24 pt), four digits (6 pt each)
    # and a hyphen (4 pt) = 52 pt = 18.3 mm. The right column is 20 mm wide, so it fits on one line
    # only because the margins are 0 (with the default 108 twips each side only 16.2 mm are left).
    right_column_mm = profile.equation.table_widths[2].mm()
    assert right_column_mm == pytest.approx(20)
    assert 52 * 25.4 / 72 < right_column_mm
    assert 52 * 25.4 / 72 > right_column_mm - 2 * 108 / 1440 * 25.4
    # the table is exactly as wide as the text block, so its right edge is the right tab stop
    assert tbl.find(qn("w:tblPr")).find(qn("w:tblW")).get(qn("w:w")) == "8504"


def test_adjacent_wide_equations_are_separated_by_a_one_point_paragraph(profile):
    doc = new_document()
    long = "+".join(f"a_{{{i}}}x_{{{i}}}" for i in range(12))
    add_equation(doc, profile, long, None, location="a", warnings=[])
    add_equation(doc, profile, long, None, location="b", warnings=[])
    gap = doc.element.body.findall(qn("w:p"))[0]
    assert gap.xpath("string(w:pPr/w:pStyle/@w:val)") == "ThesisEquationGap"
    assert text_of(gap) == ""


def test_the_number_survives_a_failed_conversion(profile, fake_unsupported_math):
    doc = new_document()
    warnings = []
    add_equation(doc, profile, r"\unsupportedcmd", "（1-2）", location="t.md:3", warnings=warnings)
    (p,) = doc.element.body.findall(qn("w:p"))
    parts = [c for c in p if not c.tag.endswith("pPr")]
    assert [("tab" if c.find(qn("w:tab")) is not None else text_of(c)) for c in parts] == [
        "tab", r"$$\unsupportedcmd$$", "tab", "（1-2）",
    ]
```

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest tests/test_layout_equations.py -q`
Expected: FAIL，`ModuleNotFoundError: No module named 'thesis_format.layout.equations'`

- [ ] **Step 3: 写实现**

把下面的文件原样写入：`src/thesis_format/layout/equations.py`。

**`src/thesis_format/layout/equations.py`**

```python
"""Display equations: centred formula with a right-aligned number.

Normal layout: one paragraph with a centre tab (75 mm) and a right tab (150 mm),
``<tab> formula <tab> number``. A formula wider than ``equation.wide_threshold``
no longer fits that layout, so it is placed in a borderless 3-column table
(empty | formula | number).
"""
from __future__ import annotations

import re

from docx.document import Document
from docx.oxml.ns import qn
from lxml import etree

from thesis_format.layout.styles import EQUATION_GAP_ID, style_id
from thesis_format.layout.xmlutil import append_to_body, el, new_paragraph, tab_run, text_run
from thesis_format.math.latex_to_omml import UnsupportedMath, latex_to_omml
from thesis_format.profile import Profile
from thesis_format.report import BuildWarning

RED = "FF0000"
_STYLED = {"text", "mathrm", "mathbf", "mathit", "mathcal", "mathbb", "operatorname", "boldsymbol", "bm"}
_FRAC = {"frac", "dfrac", "tfrac", "binom"}


# ----- width estimate (heuristic; the real width needs a renderer) ----------

def _group(s: str, i: int) -> tuple[str, int]:
    while i < len(s) and s[i].isspace():
        i += 1
    if i >= len(s):
        return "", i
    if s[i] != "{":
        return s[i], i + 1
    depth, j = 0, i
    while j < len(s):
        depth += {"{": 1, "}": -1}.get(s[j], 0)
        j += 1
        if depth == 0:
            return s[i + 1 : j - 1], j
    return s[i + 1 :], len(s)


def _row_units(s: str) -> float:
    i, total = 0, 0.0
    while i < len(s):
        c = s[i]
        if c == "\\":
            m = re.match(r"\\([A-Za-z]+|.)", s[i:])
            if m is None:  # a lone trailing backslash
                break
            name = m.group(1)
            i += len(m.group(0))
            if name in _FRAC:
                a, i = _group(s, i)
                b, i = _group(s, i)
                total += max(units(a), units(b))
            elif name == "sqrt":
                if i < len(s) and s[i] == "[":
                    close = s.find("]", i)
                    i = close + 1 if close != -1 else len(s)  # unclosed "[": ignore the rest
                a, i = _group(s, i)
                total += units(a) + 1
            elif name in _STYLED:
                a, i = _group(s, i)
                total += units(a)
            elif name in ("begin", "end"):
                _, i = _group(s, i)
            elif name in ("left", "right", "big", "Big", "bigg", "Bigg", ",", ";", ":", "!", " "):
                if name in ("left", "right"):
                    total += 0.5
            elif name == "quad":
                total += 1.5
            elif name == "qquad":
                total += 3
            else:
                total += 1
        elif c in "^_":
            a, i = _group(s, i + 1)
            total += 0.7 * units(a)
        elif c.isspace() or c in "{}&":
            i += 1
        else:
            total += 1
            i += 1
    return total


def units(latex: str) -> float:
    """Width of the widest row, in symbol units (one symbol = one unit)."""
    rows = re.split(r"\\\\", latex)
    return max(_row_units(r) for r in rows)


def estimate_width_mm(latex: str, profile: Profile) -> float:
    return units(latex) * profile.equation.est_char_width.mm()


def is_wide(latex: str, profile: Profile) -> bool:
    return estimate_width_mm(latex, profile) > profile.equation.wide_threshold.mm()


# ----- conversion with fallback ---------------------------------------------

def math_nodes(latex: str, *, display: bool, location: str,
               warnings: list[BuildWarning]) -> tuple[list[etree._Element], bool]:
    """``(nodes, converted)``: OMML for ``latex``, or on failure the original text in red and a warning."""
    try:
        return [latex_to_omml(latex, display=display)], True
    except UnsupportedMath as exc:
        warnings.append(
            BuildWarning(
                "math",
                f"公式无法转换（不支持 {exc.node}），已保留 LaTeX 原文并标红，请在 WPS 里手动输入：{latex.strip()}",
                location,
            )
        )
        shown = f"$${latex.strip()}$$" if display else f"${latex.strip()}$"
        return [text_run(shown, color=RED)], False


# ----- layout -----------------------------------------------------------------

def _no_border_table(widths_twips: list[int]) -> etree._Element:
    nil = {"val": "nil"}
    # zero left/right cell margins: the number in the right column then ends exactly at the
    # right edge of the text block (like the right tab stop) and a long number keeps its line
    no_margin = el("tblCellMar", el("left", w=0, type="dxa"), el("right", w=0, type="dxa"))
    return el(
        "tbl",
        el(
            "tblPr",
            el("tblW", w=sum(widths_twips), type="dxa"),
            el("jc", val="center"),
            el("tblBorders", *[el(side, **nil) for side in ("top", "left", "bottom", "right", "insideH", "insideV")]),
            el("tblLayout", type="fixed"),
            no_margin,
        ),
        el("tblGrid", *[el("gridCol", w=w) for w in widths_twips]),
    )


def _cell(width: int, style_key: str, nodes: list[etree._Element]) -> etree._Element:
    p = new_paragraph(style_id(style_key))
    for node in nodes:
        p.append(node)
    tc_borders = el("tcBorders", *[el(side, val="nil") for side in ("top", "left", "bottom", "right")])
    return el("tc", el("tcPr", el("tcW", w=width, type="dxa"), tc_borders, el("vAlign", val="center")), p)


def add_equation(doc: Document, profile: Profile, latex: str, number: str | None, *,
                 location: str, warnings: list[BuildWarning]) -> None:
    nodes, converted = math_nodes(latex, display=True, location=location, warnings=warnings)
    # the width estimate is meaningless for text that failed to convert: keep the normal layout
    if not (converted and is_wide(latex, profile)):
        p = new_paragraph(style_id("equation"))
        p.append(tab_run())
        for node in nodes:
            p.append(node)
        if number:
            p.append(tab_run())
            p.append(text_run(number))
        append_to_body(doc, p)
        return

    body = doc.element.body
    previous = [c for c in body if c.tag != qn("w:sectPr")][-1:] or [None]
    if previous[0] is not None and previous[0].tag == qn("w:tbl"):
        # two adjacent tables would be merged into one by Word: separate them with a 1 pt paragraph
        append_to_body(doc, new_paragraph(EQUATION_GAP_ID))
    widths = [w.twips() for w in profile.equation.table_widths]
    table = _no_border_table(widths)
    number_nodes = [text_run(number)] if number else []
    table.append(
        el(
            "tr",
            el("trPr", el("cantSplit")),
            _cell(widths[0], "equation_cell", []),
            _cell(widths[1], "equation_cell", nodes),
            _cell(widths[2], "equation_number", number_nodes),
        )
    )
    append_to_body(doc, table)
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/test_layout_equations.py -q`
Expected: `21 passed`

再跑一遍全量测试，确认没有破坏前面的任务：

Run: `uv run pytest -q`
Expected: 全部通过，没有 `failed` 和 `error`（没有设置 `OOXML_XSD_DIR` 时有 1 个 `skipped`）

- [ ] **Step 5: 提交**


```bash
git add src/thesis_format/layout/equations.py tests/test_layout_equations.py
git commit -m "feat(layout): add equation layout with wide-formula table fallback" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```


### Task 9: 引用上标、图、参考文献、声明页、脚注

对应设计文档 §7 的「图」「引用上标」「参考文献」「声明页」，以及 §2 的「保留脚注」。

要点：
- 引用：识别 `[1]`、`[1,3-5]`、`[1，3–5]`、`[1～3]` 和带页码的 `[1]15-19`（页码在方括号外面，一起设成上标）。编号从 1 开始（`[1-9]\d*`），所以 `a[0]`、`b[01]` 不会被当成引用。**句子成分里的引用不设上标**：`[n]` 紧跟在「文献」或「参考文献」后面（中间可以有空格，「文献」也可以在前一个 run 里），如「文献[12]提出」「由参考文献 [3,5] 可知」，保持正文字号；其余情况一律上标。`split_citations(text, preceding)` 的 `preceding` 参数就是为「文献」和 `[n]` 分在两个 run 里准备的。依据见「研究结论」第 5 条。同一个函数 P3 处理 Word 初稿时也会用。
- 图：图片段落居中、单倍行距、与下段同页（都在 `ThesisFigure` 样式里）；宽度不超过版心 150 mm，高度不超过「版心高度 242 mm 减去图前后的间距和两行图题」（约 216.8 mm），超过的按比例同时缩小，保持长宽比；题注写进图片的 `descr`。
- 参考文献：`[n]`、制表符、正文。按编号位数选悬挂缩进的档位（1～9 一档，10～99 一档，100 以上一档）。
- 声明页：按配置里的片段逐个生成。两个标题都用没有大纲级别的 `DeclarationTitle`，不会被 `\o`、`\u` 收进目录；第一个标题后面插一个隐藏的 TC 域 `TC "独创性声明和学位论文授权使用声明" \l 1`（三个带 `vanish` 的 run：begin、域代码、end），主目录的 `\f` 把它收成一项。签名行用制表位对齐，空白由 `space_before` 和全角空格控制。
- 脚注：python-docx 没有脚注支持，这里自己写 `footnotes.xml`（含分隔符条目 -1 和 0），挂到文档部件上；`settings.xml` 里同步写 `footnotePr`。没有脚注时不生成这个部件。脚注内容是一串 run 和公式节点，不是纯文字：支持加粗、斜体、行内代码、行内公式（转不了的标红并进警告）；不支持脚注里再放脚注、图片（analyze 报错并给出行号）；同一个脚注的多个段落用一个空格连起来；脚注里的 `[n]` 和正文用同一条规则。

**Files:**
- Create: `src/thesis_format/layout/citations.py`
- Create: `src/thesis_format/layout/figures.py`
- Create: `src/thesis_format/layout/references.py`
- Create: `src/thesis_format/layout/declaration.py`
- Create: `src/thesis_format/layout/footnotes.py`
- Test: `tests/test_citations.py`
- Test: `tests/test_layout_blocks.py`

- [ ] **Step 1: 写失败的测试**

把下面的文件原样写入：`tests/test_citations.py`、`tests/test_layout_blocks.py`。

**`tests/test_citations.py`**

```python
import pytest

from thesis_format.layout.citations import split_citations


@pytest.mark.parametrize(
    "text,expected",
    [
        ("解离作用[1]。", [("解离作用", False), ("[1]", True), ("。", False)]),
        ("作用[1,3-5]在", [("作用", False), ("[1,3-5]", True), ("在", False)]),
        ("作用[1，3–5]在", [("作用", False), ("[1，3–5]", True), ("在", False)]),
        ("过程[1]15-19。", [("过程", False), ("[1]15-19", True), ("。", False)]),
        ("没有引用", [("没有引用", False)]),
        ("数组 a[i] 和 [a,b]", [("数组 a[i] 和 [a,b]", False)]),
        ("[1][2]", [("[1][2]", True)]),  # neighbouring marks share one run
        ("见[1～3]。", [("见", False), ("[1～3]", True), ("。", False)]),
        ("数组 a[0] 和 b[01]", [("数组 a[0] 和 b[01]", False)]),
        ("[10]与[1,20]", [("[10]", True), ("与", False), ("[1,20]", True)]),
    ],
)
def test_split_citations(text, expected):
    assert split_citations(text) == expected



@pytest.mark.parametrize(
    "text,expected",
    [
        # a citation that is part of the sentence stays in the running text
        ("文献[12]提出", [("文献[12]提出", False)]),
        ("由文献[3,5]可知", [("由文献[3,5]可知", False)]),
        ("参考文献 [3-5] 中", [("参考文献 [3-5] 中", False)]),
        ("见文献\u3000[7]和文献  [8]。", [("见文献\u3000[7]和文献  [8]。", False)]),
        ("文献[1]15-19提出", [("文献[1]15-19提出", False)]),
        # everything else is a superscript mark
        ("研究[4]表明", [("研究", False), ("[4]", True), ("表明", False)]),
        ("见文献中的结论[4]", [("见文献中的结论", False), ("[4]", True)]),
        ("文献综述[2]", [("文献综述", False), ("[2]", True)]),
        ("文献[12]提出，另见[13]", [("文献[12]提出，另见", False), ("[13]", True)]),
        ("[5]在文献开头", [("[5]", True), ("在文献开头", False)]),
    ],
)
def test_a_citation_after_the_word_wenxian_is_not_a_superscript(text, expected):
    assert split_citations(text) == expected


def test_the_word_may_sit_in_a_run_before_the_text():
    assert split_citations("[12]提出", "这篇文献") == [("[12]提出", False)]
    assert split_citations("[12]提出", "这篇文献 ") == [("[12]提出", False)]
    assert split_citations("[12]提出", "这篇综述") == [("[12]", True), ("提出", False)]
```

**`tests/test_layout_blocks.py`**

```python
import pytest
from docx import Document
from docx.oxml.ns import qn
from lxml import etree

from thesis_format.layout.declaration import add_declaration
from thesis_format.layout.figures import add_caption, add_figure
from thesis_format.layout.footnotes import FootnoteCollector, attach_footnotes
from thesis_format.layout.package import new_document, save_document
from thesis_format.layout.references import add_reference
from thesis_format.layout.styles import build_styles
from thesis_format.layout.xmlutil import text_of, text_run
from thesis_format.profile import load_profile


@pytest.fixture(scope="module")
def profile():
    return load_profile("bigc")


@pytest.fixture()
def doc(profile):
    d = new_document()
    build_styles(d, profile)
    return d


def test_figure_is_scaled_to_the_text_width(doc, profile, tmp_path, write_png):
    wide = tmp_path / "wide.png"
    small = tmp_path / "small.png"
    write_png(wide, 1600, 900)
    write_png(small, 100, 50)
    add_figure(doc, profile, wide, "宽图")
    add_figure(doc, profile, small, "小图")
    save_document(doc, tmp_path / "t.docx")
    shapes = Document(tmp_path / "t.docx").inline_shapes
    assert shapes[0].width == pytest.approx(150 * 36000, abs=2)
    assert shapes[0].height == pytest.approx(150 * 36000 * 900 / 1600, abs=2)
    assert shapes[1].width < 150 * 36000
    paragraphs = doc.element.body.findall(qn("w:p"))
    assert paragraphs[0].xpath("string(w:pPr/w:pStyle/@w:val)") == "ThesisFigure"
    assert "宽图" in paragraphs[0].xpath("string(.//wp:docPr/@descr)")


def test_caption_uses_its_style(doc):
    add_caption(doc, "figure_caption", [text_run("图1-1 系统结构")])
    p = doc.element.body.find(qn("w:p"))
    assert p.xpath("string(w:pPr/w:pStyle/@w:val)") == "FigureCaption"
    assert text_of(p) == "图1-1 系统结构"


def test_reference_entry_label_tab_text_and_tier(doc, profile):
    add_reference(doc, profile, 3, [text_run("张三. 论文[J]. 期刊, 2020.")])
    add_reference(doc, profile, 12, [text_run("李四. 书[M].")])
    add_reference(doc, profile, 100, [text_run("王五.")])
    ps = doc.element.body.findall(qn("w:p"))
    assert [p.xpath("string(w:pPr/w:pStyle/@w:val)") for p in ps] == [
        "ThesisReference1", "ThesisReference2", "ThesisReference3",
    ]
    assert [text_of(p)[:5] for p in ps] == ["[3]张三", "[12]李", "[100]"]
    runs = ps[0].findall(qn("w:r"))
    assert runs[1].find(qn("w:tab")) is not None  # tab right after the label


def test_declaration_page_follows_the_fragments(doc, profile):
    add_declaration(doc, profile)
    ps = doc.element.body.findall(qn("w:p"))
    styles = [p.xpath("string(w:pPr/w:pStyle/@w:val)") for p in ps]
    assert styles == [
        "DeclarationTitle", "DeclarationBody", "DeclarationBody", "DeclarationBody", "DeclarationLine",
        "DeclarationTitle", "DeclarationBody", "DeclarationBody", "DeclarationBody",
        "DeclarationLine", "DeclarationLine",
    ]
    assert text_of(ps[0]) == "独创性声明"
    # hidden TC field (level 1) on the first title: one TOC entry for the whole page
    tc = ps[0].xpath('.//w:instrText[contains(., "TC ")]/text()')
    assert [t.strip() for t in tc] == ['TC "独创性声明和学位论文授权使用声明" \\l 1']
    assert len(ps[0].xpath(".//w:r[w:rPr/w:vanish]")) == 3
    assert ps[5].xpath(".//w:instrText") == []
    assert text_of(ps[5]) == "学位论文授权使用声明"
    sign = ps[4]
    assert sign.xpath("string(w:pPr/w:tabs/w:tab/@w:pos)") == "4734"  # 83.5 mm
    assert sign.xpath("string(w:pPr/w:spacing/@w:before)") == "800"
    assert len(sign.xpath("w:r[w:tab]")) == 1
    assert text_of(sign) == "学位论文作者签名：签字日期：　　　年　　月　　日"


def test_footnotes_part_is_written_and_related(doc, profile, tmp_path):
    collector = FootnoteCollector()
    fid = collector.add([text_run("这是脚注。"), text_run("加粗", bold=True)])
    assert fid == 1
    p = doc.add_paragraph()._p
    p.append(collector.reference_run(fid))
    attach_footnotes(doc, collector)
    save_document(doc, tmp_path / "t.docx")
    import zipfile

    z = zipfile.ZipFile(tmp_path / "t.docx")
    root = etree.fromstring(z.read("word/footnotes.xml"))
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    notes = {n.get(f"{{{W}}}id"): n for n in root.findall(f"{{{W}}}footnote")}
    assert sorted(notes) == ["-1", "0", "1"]
    assert notes["-1"].get(f"{{{W}}}type") == "separator" and notes["-1"].find(f".//{{{W}}}separator") is not None
    assert notes["0"].get(f"{{{W}}}type") == "continuationSeparator"
    assert notes["0"].find(f".//{{{W}}}continuationSeparator") is not None
    real = notes["1"]
    assert real.xpath("string(w:p/w:pPr/w:pStyle/@w:val)", namespaces={"w": W}) == "FootnoteText"
    mark = real.find(f".//{{{W}}}footnoteRef")
    assert mark.getparent().xpath("string(w:rPr/w:rStyle/@w:val)", namespaces={"w": W}) == "FootnoteReference"
    assert "".join(real.xpath(".//w:t/text()", namespaces={"w": W})) == " 这是脚注。加粗"
    assert real.xpath("count(.//w:r[w:rPr/w:b])", namespaces={"w": W}) == 1  # rich text survives
    assert "footnotes.xml" in z.read("word/_rels/document.xml.rels").decode()
    assert "footnotes+xml" in z.read("[Content_Types].xml").decode()
    body = Document(tmp_path / "t.docx").paragraphs[0]._p
    assert body.xpath(".//w:footnoteReference/@w:id") == ["1"]
    assert body.xpath("string(.//w:rStyle/@w:val)") == "FootnoteReference"


def test_no_footnotes_means_no_part(doc, tmp_path):
    attach_footnotes(doc, FootnoteCollector())
    save_document(doc, tmp_path / "t.docx")
    import zipfile

    assert "word/footnotes.xml" not in zipfile.ZipFile(tmp_path / "t.docx").namelist()


def test_declaration_fallback_makes_the_first_title_a_heading(doc, profile):
    from thesis_format.layout.toc import main_toc_instruction
    from thesis_format.profile import Declaration, DeclTitle

    fallback = profile.model_copy(deep=True)
    fragments = list(fallback.declaration.fragments)
    fragments[0] = DeclTitle(kind="title", text="独创性声明", in_toc=True)
    fallback.declaration = Declaration(fragments=fragments)
    assert fallback.declaration_toc_entry is None
    assert main_toc_instruction(fallback) == 'TOC \\o "1-3" \\h \\z \\u'  # no \f without TC fields

    add_declaration(doc, fallback)
    first, *_, last = doc.element.body.findall(qn("w:p"))
    assert first.xpath("string(w:pPr/w:pStyle/@w:val)") == "Heading1"
    assert first.xpath(".//w:instrText") == []


def test_tall_pictures_are_limited_in_height_too(doc, profile, tmp_path, write_png):
    from thesis_format.layout.figures import max_figure_size_mm

    max_w, max_h = max_figure_size_mm(profile)
    assert max_w == pytest.approx(150)
    # text height 242 mm minus 20 pt + 20 pt spacing and two caption lines (2 x 1.5 x 10.5 pt)
    assert max_h == pytest.approx(242 - (40 + 31.5) * 25.4 / 72)
    tall, wide, small = tmp_path / "tall.png", tmp_path / "wide.png", tmp_path / "small.png"
    write_png(tall, 400, 2000)
    write_png(wide, 1600, 900)
    write_png(small, 100, 50)
    for path in (tall, wide, small):
        add_figure(doc, profile, path, path.stem)
    save_document(doc, tmp_path / "t.docx")
    shapes = Document(tmp_path / "t.docx").inline_shapes
    emu = 36000
    assert shapes[0].height == pytest.approx(max_h * emu, abs=3)  # height is the binding limit
    assert shapes[0].width == pytest.approx(max_h * emu * 400 / 2000, abs=3)  # same proportions
    assert shapes[1].width == pytest.approx(150 * emu, abs=3)  # width is the binding limit
    assert shapes[1].height / shapes[1].width == pytest.approx(900 / 1600, abs=1e-3)
    assert shapes[2].width < 150 * emu and shapes[2].height < max_h * emu  # small stays as it is
```

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest tests/test_citations.py tests/test_layout_blocks.py -q`
Expected: FAIL，`ModuleNotFoundError: No module named 'thesis_format.layout.citations'`

- [ ] **Step 3: 写实现**

把下面的文件原样写入：`src/thesis_format/layout/citations.py`、`src/thesis_format/layout/figures.py`、`src/thesis_format/layout/references.py`、`src/thesis_format/layout/declaration.py`、`src/thesis_format/layout/footnotes.py`。

**`src/thesis_format/layout/citations.py`**

```python
"""Citation marks such as [1], [1,3-5] and [1]15-19 (set as superscript)."""
from __future__ import annotations

import re

_DASH = "-–—~～"
_NUM = rf"[1-9]\d*(?:\s*[{_DASH}]\s*[1-9]\d*)?"  # reference numbers start at 1: a[0] is not a citation
#: "[1]", "[1,3-5]", "[1，3–5]" and the page form "[1]15-19" (pages directly after "]")
CITATION_RE = re.compile(rf"\[\s*{_NUM}(?:\s*[,，]\s*{_NUM})*\s*\](?:\d+(?:[{_DASH}]\d+)?)?")


#: A citation that is part of the sentence ("文献[12]提出", "由参考文献 [3,5]可知") is not a
#: superscript mark (GB/T 7714-2015, numeric style): it follows the word 文献 (also the end of
#: 参考文献), spaces allowed in between, and has the size of the running text.
SENTENCE_LEAD = "文献"


def split_citations(text: str, preceding: str = "") -> list[tuple[str, bool]]:
    """Split ``text`` into ``(segment, is_superscript)`` pieces, in order.

    ``preceding`` is the text just before ``text`` in the same paragraph (it may sit in
    another run), so that ``**文献**[12]`` is recognised too.
    """
    out: list[tuple[str, bool]] = []

    def add(piece: str, superscript: bool) -> None:
        if out and out[-1][1] == superscript:
            out[-1] = (out[-1][0] + piece, superscript)
        else:
            out.append((piece, superscript))

    pos = 0
    for match in CITATION_RE.finditer(text):
        before = (preceding + text[:match.start()]).rstrip()
        add(text[pos:match.start()], False) if match.start() > pos else None
        add(match.group(0), not before.endswith(SENTENCE_LEAD))
        pos = match.end()
    if pos < len(text):
        add(text[pos:], False)
    return out
```

**`src/thesis_format/layout/figures.py`**

```python
"""Figures and captions."""
from __future__ import annotations

from pathlib import Path

from docx.document import Document
from docx.shared import Emu
from docx.text.paragraph import Paragraph
from lxml import etree

from thesis_format.layout.styles import style_id
from thesis_format.layout.xmlutil import append_to_body, new_paragraph
from thesis_format.profile import Profile


def max_figure_size_mm(profile: Profile) -> tuple[float, float]:
    """Largest picture that still fits on one page together with its caption.

    Width: the text width. Height: the text height minus the space around the picture
    and caption (their spacing from the styles, plus room for two caption lines).
    """
    page = profile.page
    text_height = page.height.mm() - page.margin_top.mm() - page.margin_bottom.mm()
    picture, caption = profile.styles["figure"], profile.styles["figure_caption"]
    reserved_pt = (
        picture.before.pt() + picture.after.pt() + caption.before.pt() + caption.after.pt()
        + 2 * 1.5 * caption.size
    )
    return profile.page.text_width.mm(), text_height - reserved_pt * 25.4 / 72


def add_figure(doc: Document, profile: Profile, image_path: Path, alt: str) -> None:
    """Centred picture paragraph (single line spacing, keep with the caption).

    A picture larger than the limits of :func:`max_figure_size_mm` is scaled down
    in proportion; a smaller one keeps its size.
    """
    p = new_paragraph(style_id("figure"))
    append_to_body(doc, p)
    shape = Paragraph(p, doc._body).add_run().add_picture(str(image_path))
    max_w, max_h = (Emu(int(round(mm * 36000))) for mm in max_figure_size_mm(profile))
    ratio = min(1.0, max_w / shape.width, max_h / shape.height)
    if ratio < 1.0:
        shape.width, shape.height = Emu(int(shape.width * ratio)), Emu(int(shape.height * ratio))
    shape._inline.docPr.set("descr", alt)


def add_caption(doc: Document, style_key: str, nodes: list[etree._Element]) -> None:
    """``style_key`` is ``figure_caption`` or ``table_caption``."""
    p = new_paragraph(style_id(style_key))
    for node in nodes:
        p.append(node)
    append_to_body(doc, p)
```

**`src/thesis_format/layout/references.py`**

```python
"""Reference list entries: ``[n]`` + tab + text, hanging indent by number of digits."""
from __future__ import annotations

from docx.document import Document
from lxml import etree

from thesis_format.layout.styles import reference_style_id
from thesis_format.layout.xmlutil import append_to_body, new_paragraph, tab_run, text_run
from thesis_format.profile import Profile


def add_reference(doc: Document, profile: Profile, n: int, nodes: list[etree._Element]) -> None:
    tier = profile.references.tier_index(n)
    p = new_paragraph(reference_style_id(tier))
    p.append(text_run(profile.references.label.format(n=n)))
    p.append(tab_run())  # first line and wrapped lines start at the same position
    for node in nodes:
        p.append(node)
    append_to_body(doc, p)
```

**`src/thesis_format/layout/declaration.py`**

```python
"""The declaration page, built from the structured fragments of the profile."""
from __future__ import annotations

from docx.document import Document

from thesis_format.layout.fields import tc_field
from thesis_format.layout.styles import style_id
from thesis_format.layout.xmlutil import add_to_ppr, append_to_body, el, new_paragraph, tab_run, text_run
from thesis_format.profile import DeclLine, DeclPara, DeclTitle, Profile


def add_declaration(doc: Document, profile: Profile) -> None:
    for fragment in profile.declaration.fragments:
        if isinstance(fragment, DeclTitle):
            # normally both titles have no outline level and the TOC entry comes from a TC field;
            # with in_toc (fallback) the title itself is a level-1 heading
            p = new_paragraph(style_id("heading_1" if fragment.in_toc else "decl_title"))
            p.append(text_run(fragment.text))
            if fragment.toc_entry:
                for run in tc_field(fragment.toc_entry, 1):
                    p.append(run)
        elif isinstance(fragment, DeclPara):
            p = new_paragraph(style_id("decl_body"))
            p.append(text_run(fragment.text))
        else:
            assert isinstance(fragment, DeclLine)
            p = new_paragraph(style_id("decl_line"))
            if fragment.tabs:
                add_to_ppr(
                    p,
                    el("tabs", *[el("tab", val=t.align, pos=t.pos.twips()) for t in fragment.tabs]),
                )
            if fragment.space_before.value:
                add_to_ppr(p, el("spacing", before=fragment.space_before.twips()))
            for i, piece in enumerate(fragment.text.split("\t")):
                if i:
                    p.append(tab_run())
                if piece:
                    p.append(text_run(piece))
        append_to_body(doc, p)
```

**`src/thesis_format/layout/footnotes.py`**

```python
"""Footnotes: collect while building, write ``footnotes.xml`` at the end."""
from __future__ import annotations

from docx.document import Document
from docx.opc.constants import CONTENT_TYPE, RELATIONSHIP_TYPE
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from lxml import etree

from thesis_format.layout.styles import style_id
from thesis_format.layout.xmlutil import M_NS, el, text_run

_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


class FootnoteCollector:
    def __init__(self) -> None:
        self.entries: list[list[etree._Element]] = []

    def add(self, nodes: list[etree._Element]) -> int:
        """Register a footnote (its runs and formulas) and return its id (ids start at 1)."""
        self.entries.append(list(nodes))
        return len(self.entries)

    def reference_run(self, footnote_id: int) -> etree._Element:
        return el(
            "r",
            el("rPr", el("rStyle", val=style_id("footnote_ref"))),
            el("footnoteReference", id=footnote_id),
        )

    def __bool__(self) -> bool:
        return bool(self.entries)


def _separator(kind: str, fid: int) -> etree._Element:
    mark = el("separator") if kind == "separator" else el("continuationSeparator")
    p = el("p", el("pPr", el("spacing", after=0, line=240, lineRule="auto")), el("r", mark))
    return el("footnote", p, type=kind, id=fid)


def attach_footnotes(doc: Document, collector: FootnoteCollector) -> None:
    """Create the footnotes part and relate it to the document (no-op when empty)."""
    if not collector:
        return
    root = etree.Element(f"{{{_W}}}footnotes", nsmap={"w": _W, "m": M_NS})
    root.append(_separator("separator", -1))
    root.append(_separator("continuationSeparator", 0))
    for i, nodes in enumerate(collector.entries, start=1):
        p = el(
            "p",
            el("pPr", el("pStyle", val=style_id("footnote_text"))),
            el("r", el("rPr", el("rStyle", val=style_id("footnote_ref"))), el("footnoteRef")),
            text_run(" "),
        )
        for node in nodes:
            p.append(node)
        root.append(el("footnote", p, id=i))
    blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    package = doc.part.package
    part = Part(PackURI("/word/footnotes.xml"), CONTENT_TYPE.WML_FOOTNOTES, blob, package)
    doc.part.relate_to(part, RELATIONSHIP_TYPE.FOOTNOTES)
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/test_citations.py tests/test_layout_blocks.py -q`
Expected: `29 passed`

再跑一遍全量测试，确认没有破坏前面的任务：

Run: `uv run pytest -q`
Expected: 全部通过，没有 `failed` 和 `error`（没有设置 `OOXML_XSD_DIR` 时有 1 个 `skipped`）

- [ ] **Step 5: 提交**


```bash
git add src/thesis_format/layout tests/test_citations.py tests/test_layout_blocks.py
git commit -m "feat(layout): add citations, figures, references, declaration page and footnotes" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```


### Task 10: Markdown 解析和 analyze：生成 structure.json

对应设计文档 §6.2。`parse_markdown` 是 analyze 和 build 共用的：analyze 把解析结果写成 `structure.json`；build 重新解析同一个源文件，再套用 `structure.json` 里（可能被人改过的）角色。

Markdown 约定（设计文档 §6.2，加上三处补充，用 ★ 标出）：

| 写法 | 含义 |
|---|---|
| 文件开头 `---` 包起来的 YAML | `abstract`、`keywords`、`abstract_en`、`keywords_en` 必填，`lists` 可选（`figures`、`tables`、`symbols`）。摘要写多段时用 YAML 的多行文本写法，段与段之间空一行；关键词用 `；` 或 `;` 分隔 |
| `#` / `##` / `###` | 一到三级标题，不写编号（写了会报错） |
| `# 结论`、`# 参考文献`、`# 致谢`、`# 附录A 标题`、`# 主要符号说明` | 按标题名识别。摘要、ABSTRACT、目录不能写成标题 |
| `![图题](路径){#fig:id}` | 图，单独成段，路径相对于 Markdown 文件，文件必须存在 |
| `Table: 表题 {#tbl:id}` 紧接着竖线表格 | 表。★ 多行表头：`{#tbl:id header=2}`，表头里单元格写 `<` 并入左边、写 `^` 并入上边 |
| `$$ … $$ {#eq:id}` | 行间公式，前后各空一行；可以跨行。`{#eq:id}` 可省略 |
| `[@fig:id]` `[@tbl:id]` `[@eq:id]` | 交叉引用，id 不存在会报错并给出行号 |
| `[^1]` 和 `[^1]: …` | 脚注 |
| `1.` `-` 列表 | ★ 按层级生成 (1)、1)、① 序号，当作正文段落 |
| 参考文献下每行 `[n] …`，或列表 `- [n] …` | ★ 一个段落里可以连续写多行，每行一条；写了 `[n]` 就必须等于它的顺序号，列表项里的 `[n]` 也会被去掉并检查，不会出现两个编号 |

★ 多行表头的写法是设计文档没有给出的：竖线表格只有一行表头，而示例论文需要多行表头，所以补了这套约定。

「# 主要符号说明」下面没有表格会报错（不会被悄悄当成第 1 章）。图题、表题保留行内内容（斜体、公式）：表题要去掉开头的 `Table:` 和结尾的 `{#tbl:…}`，图题取图片 alt 的行内内容。把 `body` 改成 `list_item` 之后，列表序号在 `apply_structure` 里重新计算：解析器给过序号的保持原样，改出来的接着前面那一串往下数（不会出现 `(0)`）。

其他检查：公式只有一个时不编号，此时引用它会报错；标识重复报错；三级以上标题、代码块、引用块等暂不支持的写法报错并给出行号；标题里有 `[1]` 这类引用也是错误（只看普通文字：`$a[1]$` 公式和 `` `arr[1]` `` 代码里的方括号不算引用）（「各级标题里不能有引用标注」，带行号，不生成 `structure.json`）。

元数据区的类型要先校验：`lists: 1`、`lists: 0`、`lists: false`、`lists: ""`、`abstract: [a, b]` 这类写法报中文错误和行号，不会泄漏 `TypeError`，也不会被当成空列表放过（只有 `lists:` 留空和 `lists: []` 算空）。摘要的段落行号如果没法确定（例如写成带 `\n\n` 的双引号单行），报错并让作者改用 `abstract: |` 的多行写法，不再猜一个可能和下一个键撞车的行号。摘要每一段的 `index` 是它在文件里真实的物理行号（用于 `structure.json` 对号入座，也让报错能指到正确的行）。

`analyze` 的输出路径如果就是输入文件（包括符号链接、`./` 之类的另一种写法），写文件之前就拒绝，原文件一个字节都不会动（`errors.refuse_overwrite`，Task 13 的 build 也用它）。

示例论文 `examples/bigc-sample/thesis.md` 在这个任务里创建，后面所有端到端测试都用它。它覆盖：摘要和关键词、ABSTRACT、主要符号说明表、三章（含二级、三级标题）、结论、两张图（一张宽度超过版心）、三张表（含一张两行表头并带合并单元格）、三个公式（一个超宽）、引用（含范围 `[4-6]`）、脚注、12 条参考文献（覆盖 1～9 和 10～99 两档悬挂缩进）、附录 A、致谢。

**Files:**
- Create: `src/thesis_format/errors.py`
- Create: `src/thesis_format/analyze/__init__.py`
- Create: `src/thesis_format/analyze/markdown_analyzer.py`
- Create: `examples/bigc-sample/thesis.md`
- Test: `tests/test_markdown_analyzer.py`

- [ ] **Step 1: 写失败的测试**

把下面的文件原样写入：`tests/test_markdown_analyzer.py`。

**`tests/test_markdown_analyzer.py`**

````python
import shutil
from pathlib import Path

import pytest

from thesis_format.analyze.markdown_analyzer import (
    analyze_markdown,
    apply_structure,
    parse_markdown,
)
from thesis_format.errors import MarkdownError
from thesis_format.structure import StructureError, load_structure

FRONT = """---
abstract: 摘要内容。
keywords: 甲；乙
abstract_en: Abstract text.
keywords_en: a; b
---
"""


def write(tmp_path: Path, body: str, front: str = FRONT) -> Path:
    path = tmp_path / "t.md"
    path.write_text(front + "\n" + body, encoding="utf-8")
    return path


def roles(parsed):
    return [(b.role, b.text) for b in parsed.blocks if b.index > 6]


@pytest.fixture()
def sample(tmp_path, root, make_figures):
    shutil.copy(root / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    return tmp_path / "thesis.md"


def test_sample_is_analyzed_into_the_expected_roles(sample, tmp_path):
    structure = analyze_markdown(sample, tmp_path / "out" / "structure.json")
    kinds = [b.role for b in structure.blocks]
    for role in ("abstract", "keywords", "abstract_en", "keywords_en", "symbol_table", "heading_1",
                 "heading_2", "heading_3", "list_item", "figure", "table_caption", "table",
                 "equation", "conclusion", "references_heading", "reference_item",
                 "appendix_heading", "acknowledgement", "body"):
        assert role in kinds, role
    assert kinds.count("reference_item") == 12
    assert kinds.count("equation") == 3
    assert structure.options.lists == ["figures", "tables", "symbols"]
    assert len({b.index for b in structure.blocks}) == len(structure.blocks)
    assert all(b.confidence == 1.0 and not b.confirmed for b in structure.blocks)
    saved = load_structure(tmp_path / "out" / "structure.json")
    assert saved.source == "../thesis.md"
    assert len(saved.sha256) == 64


def test_front_matter_paragraphs_and_keywords(tmp_path):
    front = FRONT.replace("abstract: 摘要内容。", "abstract: |\n  第一段。\n\n  第二段。")
    parsed = parse_markdown(write(tmp_path, "# 引言\n\n正文。\n", front))
    abstracts = [b for b in parsed.blocks if b.role == "abstract"]
    # real physical lines: key on line 2, first paragraph on line 3, a blank line, second paragraph on line 5
    assert [(b.index, b.text) for b in abstracts] == [(3, "第一段。"), (5, "第二段。")]
    keywords = next(b for b in parsed.blocks if b.role == "keywords")
    assert [t.content for t in keywords.tokens] == ["甲", "乙"]


def test_headings_and_special_titles(tmp_path):
    body = "# 引言\n\n## 背景\n\n### 细节\n\n# 结论\n\n# 参考文献\n\n[1] 甲. 乙[J].\n\n# 附录A 数据\n\n# 致谢\n\n谢谢。\n"
    parsed = parse_markdown(write(tmp_path, body))
    assert [r for r, _ in roles(parsed)] == [
        "heading_1", "heading_2", "heading_3", "conclusion", "references_heading",
        "reference_item", "appendix_heading", "acknowledgement", "body",
    ]


def test_figure_table_equation_attributes(tmp_path, write_png):
    write_png(tmp_path / "a.png", 8, 8)
    body = (
        "# 引言\n\n![图题](a.png){#fig:a}\n\n"
        "Table: 表题 {#tbl:t1}\n| a | b |\n|---|---|\n| 1 | 2 |\n\n"
        "$$ x=1 $$ {#eq:e1}\n\n"
        "$$\ny=2\n$$ {#eq:e2}\n\n"
        "见[@fig:a]、[@tbl:t1]、[@eq:e1]和[@eq:e2]。\n"
    )
    parsed = parse_markdown(write(tmp_path, body))
    fig = next(b for b in parsed.blocks if b.role == "figure")
    assert (fig.ident, fig.caption, fig.src.name) == ("a", "图题", "a.png")
    cap = next(b for b in parsed.blocks if b.role == "table_caption")
    assert (cap.ident, cap.caption, cap.header_rows) == ("t1", "表题", 1)
    eqs = [b for b in parsed.blocks if b.role == "equation"]
    assert [(e.latex, e.ident) for e in eqs] == [("x=1", "e1"), ("y=2", "e2")]
    assert eqs[1].index == 19  # line of the opening $$


def test_multi_row_header_merges(tmp_path):
    body = (
        "# 引言\n\nTable: 表 {#tbl:t header=2}\n"
        "| 方法 | 误差 | < | 耗时 |\n|---|---|---|---|\n| ^ | 均值 | 最大 | ^ |\n| A | 1 | 2 | 3 |\n"
    )
    parsed = parse_markdown(write(tmp_path, body))
    rows = next(b for b in parsed.blocks if b.role == "table").rows
    assert [(c.text, c.colspan, c.vmerge) for c in rows[0]] == [("方法", 1, "restart"), ("误差", 2, None), ("耗时", 1, "restart")]
    assert [(c.text, c.colspan, c.vmerge) for c in rows[1]] == [("^", 1, "continue"), ("均值", 1, None), ("最大", 1, None), ("^", 1, "continue")]
    assert len(rows[2]) == 4


def test_list_items_get_depth_and_number(tmp_path):
    parsed = parse_markdown(write(tmp_path, "# 引言\n\n- 甲\n  - 乙\n- 丙\n"))
    items = [b for b in parsed.blocks if b.role == "list_item"]
    assert [(b.text, b.level, b.number) for b in items] == [("甲", 0, 1), ("乙", 1, 1), ("丙", 0, 2)]


@pytest.mark.parametrize(
    "body,line,message",
    [
        ("# 引言\n\n见[@fig:nope]。\n", 10, "不存在的 fig:nope"),
        ("# 引言\n\n$$ x $$ {#eq:a}\n\n见[@eq:a]。\n", 12, "只有一个公式"),
        ("# 引言\n\n#### 太深\n", 10, "三级标题"),
        ("# 第1章 引言\n", 8, "不要手写编号"),
        ("# 引言\n\n## 1.1 背景\n", 10, "不要手写编号"),
        ("# 引言\n\n## 关于[1]的研究\n", 10, "不能有引用"),
        ("## 背景\n", 8, "一级标题"),
        ("正文\n", 8, "某个一级标题"),
        ("# 摘要\n", 8, "元数据区"),
        ("# 引言\n\n| a | b |\n|---|---|\n| 1 | 2 |\n", 10, "表题"),
        ("# 引言\n\nTable: 表 {#tbl:x}\n\n正文\n", 10, "紧跟一张表格"),
        ("# 引言\n\n![图](missing.png)\n", 10, "找不到图片"),
        ("# 引言\n\n文字 ![图](a.png) 文字\n", 10, "单独成段"),
        ("# 引言\n\n```\ncode\n```\n", 10, "代码块"),
        ("# 引言\n\n脚注[^x]。\n", 10, "没有对应的脚注定义"),
        ("# 引言\n\n$$ a\n", 10, "没有找到"),
        ("# 引言\n\n$$ a $$ 文字\n", 10, "只能写"),
        ("# 引言\n\n文字\n$$ a $$\n", 10, "前后各空一行"),
        ("# 参考文献\n\n[1] 甲.\n\n[3] 乙.\n", 12, "应为 [2]"),
        ("# 主要符号说明\n\n正文\n", 10, "只能放一张表格"),
    ],
)
def test_errors_name_the_line(tmp_path, write_png, body, line, message):
    write_png(tmp_path / "a.png", 8, 8)
    with pytest.raises(MarkdownError) as info:
        parse_markdown(write(tmp_path, body))
    assert info.value.line == line, str(info.value)
    assert message in info.value.message


def test_duplicate_ids_are_rejected(tmp_path, write_png):
    write_png(tmp_path / "a.png", 8, 8)
    body = "# 引言\n\n![甲](a.png){#fig:a}\n\n![乙](a.png){#fig:a}\n"
    with pytest.raises(MarkdownError, match="重复"):
        parse_markdown(write(tmp_path, body))


def test_missing_front_matter_and_keys(tmp_path):
    path = tmp_path / "t.md"
    path.write_text("# 引言\n", encoding="utf-8")
    with pytest.raises(MarkdownError, match="元数据区"):
        parse_markdown(path)
    with pytest.raises(MarkdownError, match="缺少 abstract_en"):
        parse_markdown(write(tmp_path, "# 引言\n", FRONT.replace("abstract_en: Abstract text.\n", "")))


def test_symbols_listed_without_table_is_an_error(tmp_path):
    front = FRONT.replace("keywords_en: a; b", "keywords_en: a; b\nlists: [symbols]")
    with pytest.raises(MarkdownError, match="symbols"):
        parse_markdown(write(tmp_path, "# 引言\n", front))


def test_apply_structure_roles(sample, tmp_path):
    out = tmp_path / "structure.json"
    structure = analyze_markdown(sample, out)
    parsed = parse_markdown(sample)
    first_body = next(b for b in structure.blocks if b.role == "body")
    first_body.role = "list_item"
    discarded = next(b for b in structure.blocks if b.role == "acknowledgement")
    discarded.role = "discard"
    kept = apply_structure(parsed, structure)
    assert next(b for b in kept if b.index == first_body.index).role == "list_item"
    assert all(b.index != discarded.index for b in kept)

    bad = next(b for b in structure.blocks if b.role == "heading_1")
    bad.role = "figure"
    with pytest.raises(StructureError, match="不能把 heading_1 改成 figure"):
        apply_structure(parse_markdown(sample), structure)


def test_apply_structure_rejects_a_structure_from_another_file(sample, tmp_path):
    structure = analyze_markdown(sample, tmp_path / "s.json")
    structure.blocks.pop()
    with pytest.raises(StructureError, match="重新运行 analyze"):
        apply_structure(parse_markdown(sample), structure)


def test_front_matter_indexes_are_real_file_lines(tmp_path):
    front = (
        "---\n"
        "title: 随便\n"
        "abstract: |\n"
        "  第一段第一行\n"
        "  第一段第二行\n"
        "\n"
        "  第二段\n"
        "\n"
        "\n"
        "  第三段\n"
        "keywords: 甲；乙\n"
        "abstract_en: Single line abstract.\n"
        "keywords_en: a; b\n"
        "---\n"
    )
    path = tmp_path / "t.md"
    path.write_text(front + "\n# 引言\n\n正文。\n", encoding="utf-8")
    lines = path.read_text(encoding="utf-8").split("\n")
    parsed = parse_markdown(path)
    for block in parsed.blocks:
        if block.role in ("abstract", "abstract_en"):
            first_words = block.text[:4]
            assert first_words in lines[block.index - 1], (block.index, block.text)
    assert [b.index for b in parsed.blocks if b.role == "abstract"] == [4, 7, 10]
    assert [b.index for b in parsed.blocks if b.role == "abstract_en"] == [12]


@pytest.mark.parametrize(
    "front_extra,message",
    [
        ("lists: 1", "lists 要写成列表"),
        ("lists: figures", "lists 要写成列表"),
        ("lists: [figures, 3]", "lists 要写成列表"),
        ("lists: [pictures]", "lists 要写成列表"),
    ],
)
def test_lists_type_errors_are_reported_in_chinese(tmp_path, front_extra, message):
    front = FRONT.replace("keywords_en: a; b", "keywords_en: a; b\n" + front_extra)
    with pytest.raises(MarkdownError, match=message) as info:
        parse_markdown(write(tmp_path, "# 引言\n", front))
    assert info.value.line == 6


@pytest.mark.parametrize(
    "replacement,message",
    [
        ("abstract: [一, 二]", "abstract 要写成文字"),
        ("abstract: 12", "abstract 要写成文字"),
        ("keywords: 3", "keywords 要写成一行文字"),
        ("keywords: {a: 1}", "keywords 要写成一行文字"),
    ],
)
def test_front_matter_value_type_errors(tmp_path, replacement, message):
    key = replacement.split(":")[0]
    front = "\n".join(replacement if line.startswith(key + ":") else line for line in FRONT.split("\n"))
    with pytest.raises(MarkdownError, match=message) as info:
        parse_markdown(write(tmp_path, "# 引言\n", front))
    assert info.value.line is not None


def test_citation_in_a_heading_is_rejected_at_the_citation_line(tmp_path):
    path = write(tmp_path, "# 引言\n\n## 方法[1]\n")
    with pytest.raises(MarkdownError, match="不能有引用") as info:
        parse_markdown(path)
    assert info.value.line == 10


@pytest.mark.parametrize("heading", ["## 数组 $a[1]$ 的用法", "## 函数 `arr[1]` 的说明", "## 方法 $x_{[2]}$"])
def test_brackets_inside_formulas_and_code_in_headings_are_not_citations(tmp_path, heading):
    parsed = parse_markdown(write(tmp_path, f"# 引言\n\n{heading}\n"))
    assert [b.role for b in parsed.blocks if b.index > 6] == ["heading_1", "heading_2"]


def test_a_citation_next_to_a_formula_in_a_heading_is_still_rejected(tmp_path):
    with pytest.raises(MarkdownError, match="不能有引用"):
        parse_markdown(write(tmp_path, "# 引言\n\n## 数组 $a$ 的用法[2]\n"))


def test_a_markdown_list_under_references_is_stripped_and_checked_like_lines(tmp_path):
    body = "# 参考文献\n\n- [1] 甲. 乙[J].\n- [2] 丙. 丁[M].\n- 戊. 己[D].\n"
    refs = [b for b in parse_markdown(write(tmp_path, body)).blocks if b.role == "reference_item"]
    assert [(b.number, "".join(t.content for t in b.tokens)) for b in refs] == [
        (1, "甲. 乙[J]."), (2, "丙. 丁[M]."), (0, "戊. 己[D].")
    ]  # no second "[1]" is left in the text
    with pytest.raises(MarkdownError, match=r"应为 \[2\]"):
        parse_markdown(write(tmp_path, "# 参考文献\n\n- [1] 甲.\n- [5] 乙.\n"))


@pytest.mark.parametrize("value", ["0", "false", '""', "{}"])
def test_falsy_lists_values_are_type_errors_not_an_empty_list(tmp_path, value):
    front = FRONT.replace("keywords_en: a; b", "keywords_en: a; b\nlists: " + value)
    with pytest.raises(MarkdownError, match="lists 要写成列表"):
        parse_markdown(write(tmp_path, "# 引言\n", front))


def test_empty_and_missing_lists_are_fine(tmp_path):
    for extra in ("lists: []", "lists:", ""):
        front = FRONT.replace("keywords_en: a; b", "keywords_en: a; b\n" + extra if extra else "keywords_en: a; b")
        assert parse_markdown(write(tmp_path, "# 引言\n", front)).lists == []


def test_abstract_whose_paragraph_lines_cannot_be_determined_is_an_error(tmp_path):
    front = FRONT.replace("abstract: 摘要内容。", 'abstract: "第一段\\n\\n第二段"')
    with pytest.raises(MarkdownError, match="没法确定每一段在第几行") as info:
        parse_markdown(write(tmp_path, "# 引言\n", front))
    assert info.value.line == 2  # the key's own line, so no index can collide with the next key


def test_symbols_heading_without_a_table_is_an_error(tmp_path):
    with pytest.raises(MarkdownError, match="必须有一张三列表格") as info:
        parse_markdown(write(tmp_path, "# 主要符号说明\n\n# 引言\n\n正文。\n"))
    assert info.value.line == 8
    with pytest.raises(MarkdownError, match="必须有一张三列表格"):
        parse_markdown(write(tmp_path, "# 引言\n\n正文。\n\n# 主要符号说明\n"))


def test_caption_tokens_keep_formulas_and_italics_without_the_markers(tmp_path, write_png):
    write_png(tmp_path / "a.png", 8, 8)
    body = (
        "# 引言\n\n![指标 *F* 与 $F_1$](a.png){#fig:a}\n\n"
        "Table: 数据 $x$ 的统计 {#tbl:t header=1}\n| a | b |\n|---|---|\n| 1 | 2 |\n"
    )
    blocks = parse_markdown(write(tmp_path, body)).blocks
    fig = next(b for b in blocks if b.role == "figure")
    assert [t.type for t in fig.tokens] == ["text", "em_open", "text", "em_close", "text", "math_inline"]
    cap = next(b for b in blocks if b.role == "table_caption")
    assert [(t.type, t.content) for t in cap.tokens] == [("text", "数据 "), ("math_inline", "x"), ("text", " 的统计")]
    assert cap.header_rows == 1 and cap.ident == "t"


def test_edited_list_items_are_renumbered(tmp_path):
    path = write(tmp_path, "# 引言\n\n- 甲\n- 乙\n\n丙段落\n\n丁段落\n")
    structure = analyze_markdown(path, tmp_path / "s.json")
    for block in structure.blocks:
        if block.text in ("丙段落", "丁段落"):
            block.role = "list_item"  # body -> list_item, directly after a real list
    kept = apply_structure(parse_markdown(path), structure)
    assert [(b.text, b.level, b.number) for b in kept if b.role == "list_item"] == [
        ("甲", 0, 1), ("乙", 0, 2), ("丙段落", 0, 3), ("丁段落", 0, 4),  # continues the list, never "(0)"
    ]
    # edited paragraphs far away from any list start at 1
    path = write(tmp_path, "# 引言\n\n甲段\n\n乙段\n\n## 节\n\n丙段\n")
    structure = analyze_markdown(path, tmp_path / "u.json")
    for block in structure.blocks:
        if block.text.endswith("段"):
            block.role = "list_item"
    kept = apply_structure(parse_markdown(path), structure)
    assert [(b.text, b.number) for b in kept if b.role == "list_item"] == [("甲段", 1), ("乙段", 2), ("丙段", 1)]
````

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest tests/test_markdown_analyzer.py -q`
Expected: FAIL，`ModuleNotFoundError: No module named 'thesis_format.analyze'`

- [ ] **Step 3: 写实现**

```bash
mkdir -p src/thesis_format/analyze && touch src/thesis_format/analyze/__init__.py
```

把下面的文件原样写入：`src/thesis_format/errors.py`、`src/thesis_format/analyze/markdown_analyzer.py`、`examples/bigc-sample/thesis.md`。

**`src/thesis_format/errors.py`**

```python
"""Errors shown to the user with a source location."""
from __future__ import annotations

import os
from pathlib import Path


class MarkdownError(Exception):
    """Problem in the Markdown input; ``line`` is 1-based (None when unknown)."""

    def __init__(self, line: int | None, message: str):
        self.line = line
        self.message = message
        super().__init__(f"第 {line} 行：{message}" if line else message)


class BuildError(Exception):
    """The input cannot be turned into a document (shown to the user as is)."""


def refuse_overwrite(output: Path, *inputs: Path) -> None:
    """Refuse to write ``output`` when it is (or links to) one of the ``inputs``."""
    for source in inputs:
        same = output.resolve() == source.resolve()
        if not same and output.exists() and source.exists():
            same = os.path.samefile(output, source)
        if same:
            raise BuildError(f"输出文件 {output} 就是输入文件 {source.name}，写入会覆盖原文件，已拒绝")
```

**`src/thesis_format/analyze/markdown_analyzer.py`**

````python
"""Markdown -> blocks with roles -> structure.json.

``parse_markdown`` is shared by ``analyze`` (writes structure.json) and by
``build`` (re-parses the source, then applies the roles stored in structure.json).
Block ``index`` is the 1-based line number of the block in the Markdown file; for
front matter items it is the line of the key plus the paragraph number.
"""
from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

import yaml
from markdown_it import MarkdownIt
from markdown_it.token import Token
from mdit_py_plugins.attrs import attrs_plugin
from mdit_py_plugins.dollarmath import dollarmath_plugin
from mdit_py_plugins.footnote import footnote_plugin
from mdit_py_plugins.front_matter import front_matter_plugin

from thesis_format.errors import MarkdownError, refuse_overwrite
from thesis_format.layout.citations import CITATION_RE
from thesis_format.structure import Block, Options, Structure, save_structure, sha256_of

ID = r"[A-Za-z0-9_-]+"
XREF_RE = re.compile(rf"\[@(fig|tbl|eq):({ID})\]")
_CAPTION_RE = re.compile(rf"^Table:\s*(?P<cap>.*?)\s*(?:\{{#tbl:(?P<id>{ID})(?P<attrs>[^}}]*)\}})?\s*$")
_EQ_TAIL_RE = re.compile(rf"^\s*(?:\{{#eq:(?P<id>{ID})\}})?\s*$")
APPENDIX_RE = re.compile(r"^附录\s*([A-Z])(?:\s+(.*\S))?\s*$")
_REF_LABEL_RE = re.compile(r"^\[(\d+)\]\s*")
_PLACEHOLDER = "THESISEQ{}END"
_PLACEHOLDER_RE = re.compile(r"THESISEQ(\d+)END")
_FOOTNOTE_LEFTOVER_RE = re.compile(r"\[\^[^\]]+\]")


@dataclass
class MdCell:
    tokens: list[Token]
    text: str
    colspan: int = 1
    vmerge: Optional[str] = None  # "restart" | "continue"


@dataclass
class MdBlock:
    index: int
    kind: str  # paragraph | table | figure | equation
    role: str
    text: str
    level: int = 0  # list nesting depth (0 = outermost)
    number: int = 0  # list item number / explicit [n] of a reference
    tokens: list[Token] = field(default_factory=list)  # inline children
    # figure
    src: Optional[Path] = None
    ident: Optional[str] = None
    # table
    rows: list[list[MdCell]] = field(default_factory=list)
    header_rows: int = 1
    # equation
    latex: str = ""
    # table caption
    caption: str = ""


@dataclass
class ParsedMarkdown:
    path: Path
    lists: list[str]
    blocks: list[MdBlock]
    footnotes: dict[str, list[Token]]  # label -> inline tokens


def make_parser() -> MarkdownIt:
    return (
        MarkdownIt("commonmark", {"html": False})
        .enable("table")
        .use(front_matter_plugin)
        .use(footnote_plugin)
        .use(dollarmath_plugin, allow_space=True, double_inline=False)
        .use(attrs_plugin, spans=False, allowed=["id"])
    )


def _short(text: str, limit: int = 40) -> str:
    text = " ".join(text.split())
    return text if len(text) <= limit else text[: limit - 1] + "…"


# ----- display equations ($$ ... $$ {#eq:id}) ---------------------------------

def _extract_equations(lines: list[str]) -> tuple[list[str], list[tuple[int, str, Optional[str]]]]:
    """Replace each display equation with a one-line placeholder (same line count)."""
    out = list(lines)
    found: list[tuple[int, str, Optional[str]]] = []
    in_fence = False
    i = 0
    while i < len(lines):
        stripped = lines[i].strip()
        if stripped.startswith("```"):
            in_fence = not in_fence
        if in_fence or not stripped.startswith("$$"):
            i += 1
            continue
        first = stripped[2:]
        chunks, end = [], i
        if "$$" in first:
            head, tail = first.split("$$", 1)
            chunks.append(head)
        else:
            chunks.append(first)
            end = i + 1
            while end < len(lines) and "$$" not in lines[end]:
                chunks.append(lines[end])
                end += 1
            if end >= len(lines):
                raise MarkdownError(i + 1, "公式的结束符 $$ 没有找到")
            head, tail = lines[end].split("$$", 1)
            chunks.append(head)
        match = _EQ_TAIL_RE.match(tail)
        if not match:
            raise MarkdownError(end + 1, "公式结束符 $$ 后面只能写 {#eq:标识}")
        found.append((i + 1, "\n".join(chunks).strip(), match.group("id")))
        out[i] = _PLACEHOLDER.format(len(found) - 1)
        for k in range(i + 1, end + 1):
            out[k] = ""
        i = end + 1
    return out, found


# ----- front matter ------------------------------------------------------------

_FM_KEYS = (("abstract", "abstract"), ("keywords", "keywords"),
            ("abstract_en", "abstract_en"), ("keywords_en", "keywords_en"))


def _key_line(content_lines: list[str], key: str, offset: int) -> int:
    for i, line in enumerate(content_lines):
        if re.match(rf"^{key}\s*:", line):
            return offset + i + 1
    return offset + 1


def _paragraph_lines(content_lines: list[str], key: str, offset: int) -> list[int]:
    """Physical file line of the first line of each paragraph of the value of ``key``."""
    start = next((i for i, line in enumerate(content_lines) if re.match(rf"^{key}\s*:", line)), None)
    if start is None:
        return []
    end = next((j for j in range(start + 1, len(content_lines)) if re.match(r"^[^\s#]", content_lines[j])),
               len(content_lines))
    first = content_lines[start].split(":", 1)[1].strip()
    inline = bool(first) and not re.fullmatch(r"[|>][+-]?\d*", first)  # text on the key line itself
    lines = [offset + start + 1] if inline else []
    after_blank = not inline
    for idx in range(start + 1, end):
        if not content_lines[idx].strip():
            after_blank = True
        elif after_blank:
            lines.append(offset + idx + 1)
            after_blank = False
    return lines


def _front_matter_blocks(parser: MarkdownIt, token: Token) -> tuple[list[MdBlock], list[str]]:
    offset = token.map[0] + 1  # 1-based file line of the first content line, minus one
    content = token.content
    try:
        meta = yaml.safe_load(content) or {}
    except yaml.YAMLError as exc:
        mark = getattr(exc, "problem_mark", None)
        raise MarkdownError(offset + (mark.line if mark else 0) + 1, f"文件开头的元数据区不是合法的 YAML：{exc}") from exc
    if not isinstance(meta, dict):
        raise MarkdownError(offset + 1, "文件开头的元数据区必须是键值对")
    unknown = sorted(set(meta) - {k for k, _ in _FM_KEYS} - {"lists", "title"})
    if unknown:
        raise MarkdownError(offset + 1, f"元数据区里有不认识的键：{unknown}")
    content_lines = content.split("\n")
    blocks: list[MdBlock] = []
    for key, role in _FM_KEYS:
        if not meta.get(key):
            raise MarkdownError(offset + 1, f"元数据区缺少 {key}")
        line = _key_line(content_lines, key, offset)
        value = meta[key]
        if role.startswith("keywords"):
            if isinstance(value, str):
                words = re.split(r"[;；]", value)
            elif isinstance(value, list) and all(isinstance(w, (str, int, float)) for w in value):
                words = [str(w) for w in value]
            else:
                raise MarkdownError(line, f"{key} 要写成一行文字（用分号分隔）或一个列表")
            words = [w.strip() for w in words if w.strip()]
            if not words:
                raise MarkdownError(line, f"{key} 不能为空")
            blocks.append(MdBlock(line, "paragraph", role, "；".join(words), tokens=[_plain(w) for w in words]))
        else:
            if not isinstance(value, str):
                raise MarkdownError(line, f"{key} 要写成文字；分多段时用 | 的多行写法，段与段之间空一行")
            paragraphs = [p.strip() for p in re.split(r"\n\s*\n", value) if p.strip()]
            starts = _paragraph_lines(content_lines, key, offset)
            if len(starts) != len(paragraphs):
                raise MarkdownError(line, f"{key} 的写法太特殊，没法确定每一段在第几行：请改用 {key}: | 加缩进的多行写法")
            for n, para in enumerate(paragraphs):
                children = parser.parseInline(" ".join(para.split("\n")))[0].children
                para_line = starts[n]
                blocks.append(MdBlock(para_line, "paragraph", role, _short(para), tokens=children))
    lists = meta.get("lists")
    lists = [] if lists is None else lists  # an empty value is fine; 0, false and "" are type errors
    allowed = ("figures", "tables", "symbols")
    if not isinstance(lists, list) or any(not isinstance(x, str) or x not in allowed for x in lists):
        raise MarkdownError(_key_line(content_lines, "lists", offset), "lists 要写成列表，只能取 figures、tables、symbols，例如 lists: [figures, tables]")
    return blocks, list(lists)


def _plain(text: str) -> Token:
    token = Token("text", "", 0)
    token.content = text
    return token


# ----- body --------------------------------------------------------------------

class _Walker:
    """Turn markdown-it block tokens into :class:`MdBlock` objects."""

    def __init__(self, parser: MarkdownIt, tokens: list[Token], equations, base_dir: Path):
        self.parser = parser
        self.tokens = tokens
        self.equations = equations
        self.base_dir = base_dir
        self.blocks: list[MdBlock] = []
        self.footnotes: dict[str, list[Token]] = {}
        self.section = "chapter"  # chapter | references | appendix | acknowledgement | symbols
        self.have_chapter = False
        self.pending_caption: Optional[MdBlock] = None
        self.symbols_heading: Optional[int] = None  # line of an "# 主要符号说明" still waiting for its table

    # -- helpers
    @staticmethod
    def _line(token: Token) -> int:
        return token.map[0] + 1

    def _check_inline(self, inline: Token, line: int, *, heading: bool = False,
                      allow_image: bool = False) -> list[Token]:
        children = inline.children or []
        for child in children:
            # only plain text: "$a[1]$" (formula) and "`arr[1]`" (code) are not citations
            if heading and child.type == "text" and CITATION_RE.search(child.content):
                raise MarkdownError(line, "各级标题里不能有引用标注")
            if child.type == "text" and _FOOTNOTE_LEFTOVER_RE.search(child.content):
                raise MarkdownError(line, f"脚注标记 {child.content.strip()} 没有对应的脚注定义")
            if child.type == "image" and not allow_image:
                raise MarkdownError(line, "图片必须单独成段，不能写在文字中间")
        return children

    def _add(self, block: MdBlock) -> MdBlock:
        self.blocks.append(block)
        return block

    # -- entry
    def run(self) -> None:
        tokens, i = self.tokens, 0
        while i < len(tokens):
            tok = tokens[i]
            if tok.type == "front_matter":
                i += 1
            elif tok.type == "heading_open":
                self._heading(tokens[i + 1], int(tok.tag[1]), self._line(tok))
                i += 3
            elif tok.type == "paragraph_open":
                i = self._paragraph(i)
            elif tok.type == "table_open":
                i = self._table(i)
            elif tok.type in ("bullet_list_open", "ordered_list_open"):
                i = self._list(i, 0)
            elif tok.type == "footnote_block_open":
                i = self._footnotes(i)
            else:
                what = {"fence": "代码块", "code_block": "代码块", "blockquote_open": "引用块",
                        "hr": "分隔线", "html_block": "HTML"}.get(tok.type, tok.type)
                raise MarkdownError(self._line(tok) if tok.map else None, f"暂不支持 {what}")
        self._close_symbols()
        if self.pending_caption is not None:
            raise MarkdownError(self.pending_caption.index, "表题（Table: …）后面必须紧跟一张表格")

    def _close_symbols(self) -> None:
        if self.symbols_heading is not None:
            raise MarkdownError(self.symbols_heading, "「# 主要符号说明」下面必须有一张三列表格（符号、含义、单位）；不需要这张表就把标题删掉")

    # -- headings
    _HAND_NUMBERED = re.compile(r"^(?:第\s*[\d一二三四五六七八九十]+\s*章|\d+(?:\.\d+)*(?:\s|、|\.\s))")

    def _heading(self, inline: Token, level: int, line: int) -> None:
        self._close_symbols()
        text = inline.content.strip()
        children = self._check_inline(inline, line, heading=True)
        if level > 3:
            raise MarkdownError(line, "只支持到三级标题（###）")
        if level == 1:
            role = self._level1_role(text, line)
        else:
            if self.section != "chapter":
                raise MarkdownError(line, "参考文献、附录、致谢、主要符号说明下面不能再分二级、三级标题")
            if not self.have_chapter:
                raise MarkdownError(line, "二级标题之前必须先有一级标题（#）")
            role = f"heading_{level}"
        if role in ("heading_1", "heading_2", "heading_3") and self._HAND_NUMBERED.match(text):
            raise MarkdownError(line, f"标题「{text}」不要手写编号，程序会自动编号")
        self._add(MdBlock(line, "paragraph", role, text, level=level, tokens=children))

    def _level1_role(self, text: str, line: int) -> str:
        if text in ("摘要", "ABSTRACT", "目录"):
            raise MarkdownError(line, f"「{text}」不用写成标题：摘要和 ABSTRACT 写在文件开头的元数据区，目录由程序生成")
        appendix = APPENDIX_RE.match(text)
        table = {
            "结论": ("conclusion", "chapter"),
            "参考文献": ("references_heading", "references"),
            "致谢": ("acknowledgement", "acknowledgement"),
            "主要符号说明": ("heading_1", "symbols"),
        }
        if text in table:
            role, self.section = table[text]
            if text == "主要符号说明":
                self.symbols_heading = line
        elif appendix:
            role, self.section = "appendix_heading", "appendix"
        else:
            role, self.section = "heading_1", "chapter"
        if self.section == "chapter":
            self.have_chapter = True
        return role

    # -- paragraphs
    def _paragraph(self, i: int) -> int:
        tokens = self.tokens
        inline = tokens[i + 1]
        line = self._line(tokens[i])
        text = inline.content.strip()
        children = self._check_inline(inline, line, allow_image=True)
        found = _PLACEHOLDER_RE.search(text)
        if found:
            if text != found.group(0):
                raise MarkdownError(line, "公式前后各空一行，公式所在的行里不能夹带文字")
            eq_line, latex, ident = self.equations[int(found.group(1))]
            if not latex:
                raise MarkdownError(eq_line, "公式是空的")
            self._add(MdBlock(eq_line, "equation", "equation", _short(latex), latex=latex, ident=ident))
            return i + 3
        if any(c.type == "image" for c in children):
            self._figure(children, line)
            return i + 3
        if text.startswith("Table:"):
            self._table_caption(text, children, line, tokens[i + 3] if i + 3 < len(tokens) else None)
            return i + 3
        self._require_chapter(line)
        if self.section == "symbols":
            raise MarkdownError(line, "「主要符号说明」下面只能放一张表格")
        if self.section == "references":
            self._reference_entries(children, line)
        else:
            self._add(MdBlock(line, "paragraph", "body", _short(text), tokens=children))
        return i + 3

    def _reference_entries(self, children: list[Token], line: int) -> None:
        """One paragraph may hold several "[n] ..." lines; every soft break starts a new entry."""
        groups: list[list[Token]] = [[]]
        for child in children:
            if child.type == "softbreak":
                groups.append([])
            else:
                groups[-1].append(child)
        for n, group in enumerate(groups):
            if not group:
                continue
            number = 0
            if group[0].type == "text":
                label = _REF_LABEL_RE.match(group[0].content)
                if label:
                    number = int(label.group(1))
                    group[0].content = group[0].content[label.end():]
            text = "".join(t.content for t in group if t.type == "text")
            self._add(MdBlock(line + n, "paragraph", "reference_item", _short(text), number=number, tokens=group))

    def _require_chapter(self, line: int) -> None:
        if self.section == "chapter" and not self.have_chapter:
            raise MarkdownError(line, "正文必须写在某个一级标题（#）下面")

    def _figure(self, children: list[Token], line: int) -> None:
        if len(children) != 1:
            raise MarkdownError(line, "图片必须单独成段：![图题](路径){#fig:标识}")
        img = children[0]
        self._require_chapter(line)
        if self.section in ("symbols", "references"):
            raise MarkdownError(line, "这里不能放图")
        alt = img.content.strip()
        if not alt:
            raise MarkdownError(line, "图缺少图题，写在 ![ ] 里面")
        src = str(img.attrGet("src") or "")
        if re.match(r"^[a-z]+://", src):
            raise MarkdownError(line, "图片路径必须是本地文件，相对于 Markdown 文件所在目录")
        path = (self.base_dir / src).resolve()
        if not path.is_file():
            raise MarkdownError(line, f"找不到图片 {src}")
        ident = img.attrGet("id")
        if ident is not None:
            if not re.fullmatch(rf"fig:{ID}", str(ident)):
                raise MarkdownError(line, "图的标识要写成 {#fig:名称}")
            ident = str(ident)[4:]
        self._add(MdBlock(line, "figure", "figure", alt, src=path, ident=ident, caption=alt, tokens=list(img.children or [])))

    @staticmethod
    def _caption_tokens(children: list[Token]) -> list[Token]:
        """The caption's inline tokens without the leading "Table:" and the trailing "{#tbl:…}"."""
        tokens = list(children)
        if tokens and tokens[0].type == "text":
            tokens[0].content = re.sub(r"^Table:\s*", "", tokens[0].content)
        if tokens and tokens[-1].type == "text":
            tokens[-1].content = re.sub(r"\s*\{#tbl:[^}]*\}\s*$", "", tokens[-1].content)
            if not tokens[-1].content:
                tokens.pop()
        return tokens

    def _table_caption(self, text: str, children: list[Token], line: int, following: Optional[Token]) -> None:
        match = _CAPTION_RE.match(text)
        if not match or not match.group("cap"):
            raise MarkdownError(line, "表题要写成：Table: 表题 {#tbl:标识}")
        if following is None or following.type != "table_open":
            raise MarkdownError(line, "表题（Table: …）后面必须紧跟一张表格")
        attrs = match.group("attrs") or ""
        header = re.search(r"\bheader=(\d+)", attrs)
        rest = re.sub(r"\bheader=\d+", "", attrs).strip()
        if rest:
            raise MarkdownError(line, f"表题花括号里不认识的内容：{rest}")
        block = MdBlock(
            line, "paragraph", "table_caption", match.group("cap"),
            ident=match.group("id"), caption=match.group("cap"), tokens=self._caption_tokens(children),
            header_rows=int(header.group(1)) if header else 1,
        )
        self._require_chapter(line)
        self.pending_caption = self._add(block)

    # -- tables
    def _table(self, i: int) -> int:
        tokens = self.tokens
        line = self._line(tokens[i])
        j = i
        rows: list[list[MdCell]] = []
        while tokens[j].type != "table_close":
            tok = tokens[j]
            if tok.type == "tr_open":
                rows.append([])
            elif tok.type in ("th_open", "td_open"):
                inline = tokens[j + 1]
                self._check_inline(inline, line)
                rows[-1].append(MdCell(inline.children or [], inline.content.strip()))
            j += 1
        caption = self.pending_caption
        self.pending_caption = None
        if self.section == "symbols":
            if caption is not None:
                raise MarkdownError(line, "主要符号说明表不需要表题")
            if any(b.role == "symbol_table" for b in self.blocks):
                raise MarkdownError(line, "主要符号说明下只能放一张表格")
            if len(rows[0]) != 3:
                raise MarkdownError(line, "主要符号说明表必须是三列：符号、含义、单位")
            self.symbols_heading = None
            self._add(MdBlock(line, "table", "symbol_table", _short(" ".join(c.text for c in rows[0])), rows=rows))
            return j + 1
        if caption is None:
            raise MarkdownError(line, "表格上方必须有一行表题：Table: 表题 {#tbl:标识}")
        if not 1 <= caption.header_rows < len(rows):
            raise MarkdownError(caption.index, f"header={caption.header_rows} 超出范围：表头行数要至少 1 行，并且小于总行数 {len(rows)}")
        self._merge_header_cells(rows, caption.header_rows, line)
        self._add(MdBlock(line, "table", "table", _short(caption.caption), rows=rows, header_rows=caption.header_rows))
        return j + 1

    @staticmethod
    def _merge_header_cells(rows: list[list[MdCell]], header_rows: int, line: int) -> None:
        """In header rows, a cell "<" joins the cell on its left and "^" the cell above."""
        for r in range(header_rows):
            merged: list[MdCell] = []
            for cell in rows[r]:
                if cell.text == "<":
                    if not merged:
                        raise MarkdownError(line, "表头第一列的单元格不能写 <")
                    merged[-1].colspan += 1
                else:
                    merged.append(cell)
            rows[r] = merged
        for r in range(1, header_rows):
            above, col = {}, 0
            for cell in rows[r - 1]:
                above[col] = cell
                col += cell.colspan
            col = 0
            for cell in rows[r]:
                if cell.text == "^":
                    origin = above.get(col)
                    if origin is None or origin.colspan != cell.colspan:
                        raise MarkdownError(line, "表头里的 ^ 必须和正上方的单元格宽度一致")
                    if origin.vmerge is None:
                        origin.vmerge = "restart"
                    cell.vmerge = "continue"
                col += cell.colspan
        widths = {sum(c.colspan for c in row) for row in rows}
        if len(widths) != 1:
            raise MarkdownError(line, "表头合并后，各行的列数不一致")

    # -- lists
    def _list(self, i: int, depth: int) -> int:
        tokens = self.tokens
        i += 1
        number = 0
        while tokens[i].type not in ("bullet_list_close", "ordered_list_close"):
            if tokens[i].type != "list_item_open":
                raise MarkdownError(self._line(tokens[i]) if tokens[i].map else None, "列表里有暂不支持的内容")
            number += 1
            i += 1
            first = True
            while tokens[i].type != "list_item_close":
                tok = tokens[i]
                if tok.type == "paragraph_open":
                    inline, line = tokens[i + 1], self._line(tok)
                    children = self._check_inline(inline, line)
                    self._require_chapter(line)
                    if self.section == "symbols":
                        raise MarkdownError(line, "「主要符号说明」下面只能放一张表格")
                    if self.section == "references":
                        # "- [1] ..." works like a "[1] ..." line: the label is removed and checked
                        self._reference_entries(children, line)
                    else:
                        role = "list_item" if first else "body"
                        self._add(MdBlock(line, "paragraph", role, _short(inline.content), level=depth,
                                          number=number if role == "list_item" else 0, tokens=children))
                    first = False
                    i += 3
                elif tok.type in ("bullet_list_open", "ordered_list_open"):
                    i = self._list(i, depth + 1)
                else:
                    raise MarkdownError(self._line(tok) if tok.map else None, "列表里有暂不支持的内容")
            i += 1
        return i + 1

    # -- footnotes
    def _footnotes(self, i: int) -> int:
        tokens = self.tokens
        j, label, parts = i + 1, "", []
        while tokens[j].type != "footnote_block_close":
            tok = tokens[j]
            if tok.type == "footnote_open":
                label, parts = tok.meta["label"], []
            elif tok.type == "inline":
                line = tok.map[0] + 1 if tok.map else None
                children = self._check_inline(tok, line or 0)
                if any(c.type == "footnote_ref" for c in children):
                    raise MarkdownError(line, "脚注里不能再放脚注")
                if parts:
                    parts.append(_plain(" "))  # several paragraphs of one footnote are joined by a space
                parts.extend(children)
            elif tok.type == "footnote_close":
                self.footnotes[label] = parts
            j += 1
        return j + 1


# ----- whole document --------------------------------------------------------------

def parse_markdown(path: Path) -> ParsedMarkdown:
    text = path.read_text(encoding="utf-8").replace("\r\n", "\n")
    lines, equations = _extract_equations(text.split("\n"))
    parser = make_parser()
    tokens = parser.parse("\n".join(lines))
    if not tokens or tokens[0].type != "front_matter":
        raise MarkdownError(1, "文件开头缺少元数据区：用 --- 包起来的 YAML，写 abstract、keywords、abstract_en、keywords_en")
    front, lists = _front_matter_blocks(parser, tokens[0])
    walker = _Walker(parser, tokens, equations, path.parent)
    walker.run()
    blocks = front + walker.blocks
    has_symbols = any(b.role == "symbol_table" for b in blocks)
    if "symbols" in lists and not has_symbols:
        raise MarkdownError(1, "lists 里写了 symbols，但正文里没有「# 主要符号说明」表格")
    if has_symbols and "symbols" not in lists:
        lists.append("symbols")
    parsed = ParsedMarkdown(path, lists, blocks, walker.footnotes)
    validate(parsed)
    return parsed


def _xref_uses(block: MdBlock) -> list[tuple[str, str]]:
    texts: list[str] = [t.content for t in block.tokens if t.type == "text"]
    texts.append(block.caption)
    for row in block.rows:
        for cell in row:
            texts.extend(t.content for t in cell.tokens if t.type == "text")
    return [(m.group(1), m.group(2)) for t in texts for m in XREF_RE.finditer(t)]


def validate(parsed: ParsedMarkdown) -> None:
    """Cross-reference ids must exist and be unique; [n] labels must be in order."""
    defined: dict[tuple[str, str], int] = {}
    equations = [b for b in parsed.blocks if b.kind == "equation"]
    for b in parsed.blocks:
        kind = {"figure": "fig", "table_caption": "tbl", "equation": "eq"}.get(b.role)
        if kind and b.ident:
            if (kind, b.ident) in defined:
                raise MarkdownError(b.index, f"标识 {kind}:{b.ident} 重复（第 {defined[(kind, b.ident)]} 行已经用过）")
            defined[(kind, b.ident)] = b.index
    for b in parsed.blocks:
        for kind, ident in _xref_uses(b):
            if (kind, ident) not in defined:
                raise MarkdownError(b.index, f"引用了不存在的 {kind}:{ident}")
            if kind == "eq" and len(equations) < 2:
                raise MarkdownError(b.index, "全文只有一个公式时公式不编号，不能用 [@eq:…] 引用")
    position = 0
    for b in parsed.blocks:
        if b.role == "reference_item":
            position += 1
            if b.number and b.number != position:
                raise MarkdownError(b.index, f"参考文献编号应为 [{position}]，这里写的是 [{b.number}]")


def _block_to_structure(block_id: int, b: MdBlock) -> Block:
    return Block(id=block_id, kind=b.kind, index=b.index, role=b.role, text=b.text)


def analyze_markdown(source: Path, output: Path) -> Structure:
    refuse_overwrite(output, source)
    parsed = parse_markdown(source)
    output.parent.mkdir(parents=True, exist_ok=True)
    structure = Structure(
        source=Path(os.path.relpath(source.resolve(), output.resolve().parent)).as_posix(),
        sha256=sha256_of(source),
        options=Options(lists=parsed.lists),
        blocks=[_block_to_structure(n, b) for n, b in enumerate(parsed.blocks, start=1)],
    )
    save_structure(structure, output)
    return structure


_PARAGRAPH_ROLES = {"body", "list_item", "reference_item"}
_HEADING_ROLES = {"heading_1", "heading_2", "heading_3"}


def apply_structure(parsed: ParsedMarkdown, structure: Structure) -> list[MdBlock]:
    """Apply the (possibly edited) roles of ``structure`` and drop discarded blocks."""
    from thesis_format.structure import StructureError

    by_index = {b.index: b for b in structure.blocks}
    if len(by_index) != len(structure.blocks) or set(by_index) != {b.index for b in parsed.blocks}:
        raise StructureError("structure.json 的块和 Markdown 对不上，请重新运行 analyze")
    kept: list[MdBlock] = []
    for block in parsed.blocks:
        role = by_index[block.index].role
        if role != block.role:
            allowed = {block.role, "discard"}
            if block.role in _PARAGRAPH_ROLES:
                allowed |= _PARAGRAPH_ROLES
            if block.role in _HEADING_ROLES:
                allowed |= _HEADING_ROLES
            if role not in allowed:
                raise StructureError(f"第 {block.index} 行：不能把 {block.role} 改成 {role}")
            block.role = role
        if block.role != "discard":
            kept.append(block)
    _renumber_list_items(kept)
    return kept


def _renumber_list_items(blocks: list[MdBlock]) -> None:
    """Give list items that came from an edited role (``body`` -> ``list_item``) a number.

    Items the parser numbered keep their number; an edited one (number 0, depth 0)
    continues the count of its run of consecutive list items.
    """
    counters: dict[int, int] = {}
    for block in blocks:
        if block.role != "list_item":
            counters = {}
            continue
        if block.number == 0:
            block.number = counters.get(block.level, 0) + 1
        counters[block.level] = block.number
        for deeper in [d for d in counters if d > block.level]:
            del counters[deeper]
````

**`examples/bigc-sample/thesis.md`**

```markdown
---
abstract: |
  针对印刷品表面缺陷检测中漏检率高、调参依赖人工经验的问题，本文设计了一套基于机器视觉的检测流程。首先对采集的图像做灰度归一化和降噪，然后用轻量卷积网络提取特征，最后按加权得分判定缺陷等级。

  在自建数据集上的实验表明，所提方法的平均检测准确率达到 96.2%，比对比方法提高 3.5 个百分点，单张图像处理时间低于 40 ms，能够满足在线检测的节拍要求。
keywords: 印刷品；缺陷检测；机器视觉；轻量卷积网络
abstract_en: |
  To reduce the missed-detection rate and the dependence on manual tuning in surface defect inspection of printed products, a machine-vision pipeline is designed in this thesis. Images are normalized and denoised first, features are then extracted by a lightweight convolutional network, and the defect grade is finally decided by a weighted score.

  Experiments on a self-built dataset show that the average accuracy reaches 96.2%, which is 3.5 percentage points higher than the compared method, and the processing time per image is below 40 ms, which meets the takt time of online inspection.
keywords_en: printed products; defect detection; machine vision; lightweight CNN
lists: [figures, tables]
---

# 主要符号说明

| 符号 | 含义 | 单位 |
|---|---|---|
| $s_i$ | 第 $i$ 项检测得分 | 无 |
| $R$ | 召回率 | % |
| $N$ | 样本数量 | 个 |
| $P$ | 精确率 | % |

# 引言

## 研究背景

印刷品在生产过程中容易出现墨点、划痕、套印偏差等表面缺陷，传统的人工目检效率低，并且受检测人员状态影响较大[1]。随着机器视觉技术的发展，基于图像的自动检测逐渐成为主流[2,3]。

近年来，深度学习方法在缺陷检测任务中取得了明显进展[4-6]，但是模型体积较大，难以部署到产线工控机上[7]。

## 研究内容

本文的研究内容包括以下几个方面：

1. 图像预处理方法的设计，包括灰度归一化和降噪；
2. 轻量卷积网络的结构设计；
3. 加权得分判定规则的建立；
4. 在自建数据集上的实验验证。

### 技术路线

整体技术路线如[@fig:flow]所示。图中各模块的详细设计见第 2 章。

![整体技术路线](figures/fig-system.png){#fig:flow}

# 方法设计

## 图像预处理

设采集到的灰度图像为 $I$，其均值为 $\mu$，标准差为 $\sigma$，归一化后的图像记为 $\hat{I}$，则有

$$ \hat{I} = \frac{I - \mu}{\sigma} $$ {#eq:norm}

式中的统计量按单幅图像计算[8]。归一化之后再做中值滤波，滤波窗口取 $3 \times 3$。

## 缺陷判定

各项检测得分记为 $s_i$，权重记为 $\alpha_i$，综合得分由[@eq:score]给出：

$$
\mathrm{score} = \alpha_1 s_1 + \alpha_2 s_2 + \alpha_3 s_3 + \alpha_4 s_4 + \alpha_5 s_5 + \alpha_6 s_6 + \alpha_7 s_7 + \alpha_8 s_8 + \alpha_9 s_9 + \alpha_{10} s_{10}
$$ {#eq:score}

训练时的损失函数采用均方误差，见[@eq:mse]。

$$ L = \frac{1}{N}\sum_{i=1}^{N}\left(y_i - \hat{y}_i\right)^2 $$ {#eq:mse}

权重的取值由验证集上的网格搜索确定[9]。[@eq:norm]、[@eq:score]和[@eq:mse]分别对应预处理、判定和训练三个环节。

### 实现细节

网络在 PyTorch 框架下实现，优化器选用 Adam[10]，初始学习率为 0.001。需要说明的是，所有实验均在同一台工作站上完成[^hw]。

[^hw]: 工作站配置为 16 核 CPU、64 GB 内存和一块 24 GB 显存的 GPU。

# 实验与分析

## 数据集与评价指标

数据集共包含 4 200 张图像，按 7:2:1 划分为训练集、验证集和测试集，各类缺陷的数量见[@tbl:data]。

Table: 数据集中各类缺陷的数量 {#tbl:data}
| 缺陷类型 | 训练集 | 验证集 | 测试集 |
|---|---:|---:|---:|
| 墨点 | 980 | 280 | 140 |
| 划痕 | 1 120 | 320 | 160 |
| 套印偏差 | 840 | 240 | 120 |

评价指标采用精确率 $P$、召回率 $R$ 和二者的调和平均 $F_1$。

## 实验结果

各方法的对比结果见[@tbl:compare]，所提方法在准确率上优于其他方法[11]。

Table: 不同方法的检测结果对比 {#tbl:compare header=2}
| 方法 | 准确率/% | < | 耗时/ms |
|---|---|---|---|
| ^ | 平均 | 最低 | ^ |
| 传统阈值法 | 88.4 | 80.1 | 12 |
| 文献[12]方法 | 92.7 | 85.3 | 95 |
| 本文方法 | 96.2 | 91.0 | 38 |

典型样本的检测效果如[@fig:result]所示。

![典型样本的检测效果](figures/fig-result.png){#fig:result}

# 结论

本文设计了基于机器视觉的印刷品缺陷检测流程，实验结果表明该方法在准确率和速度上均满足在线检测的要求。后续工作将扩充缺陷类型，并研究模型在不同产线之间的迁移。

# 参考文献

[1] 张三, 李四. 印刷品质量检测技术综述[J]. 包装工程, 2020, 41(3): 1-9.
[2] 王五, 赵六. 基于机器视觉的表面缺陷检测研究进展[J]. 中国图象图形学报, 2019, 24(12): 2037-2052.
[3] Smith J, Brown K. A survey on visual inspection of printed materials[J]. Pattern Recognition, 2018, 80: 1-15.
[4] 刘洋. 深度学习在工业缺陷检测中的应用[D]. 北京: 北京印刷学院, 2021.
[5] He K, Zhang X, Ren S, et al. Deep residual learning for image recognition[C]//Proceedings of CVPR. Las Vegas: IEEE, 2016: 770-778.
[6] Howard A G, Zhu M, Chen B, et al. MobileNets: efficient convolutional neural networks for mobile vision applications[EB/OL]. (2017-04-17)[2026-11-01]. https://arxiv.org/abs/1704.04861.
[7] 陈明. 工业现场边缘计算平台的设计与实现[M]. 北京: 机械工业出版社, 2020: 45-67.
[8] 周杰. 数字图像处理[M]. 3 版. 北京: 电子工业出版社, 2017.
[9] Bergstra J, Bengio Y. Random search for hyper-parameter optimization[J]. Journal of Machine Learning Research, 2012, 13: 281-305.
[10] Kingma D P, Ba J. Adam: a method for stochastic optimization[C]//Proceedings of ICLR. San Diego, 2015.
[11] 孙强, 吴敏. 轻量网络在印刷缺陷检测中的对比研究[J]. 印刷与数字媒体技术研究, 2022, 3(1): 55-62.
[12] 郑伟. 印刷品表面缺陷的自动检测方法研究[D]. 上海: 上海理工大学, 2019.

# 附录A 网络结构参数

附录中给出轻量卷积网络各层的主要参数，详见[@tbl:layers]。

Table: 网络各层的主要参数 {#tbl:layers}
| 层 | 卷积核 | 输出通道 |
|---|---|---|
| Conv1 | $3 \times 3$ | 16 |
| Conv2 | $3 \times 3$ | 32 |
| Conv3 | $3 \times 3$ | 64 |

# 致谢

感谢导师在课题研究和论文写作过程中给予的悉心指导，感谢实验室同学在数据采集和实验中提供的帮助，感谢家人一直以来的支持。
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/test_markdown_analyzer.py -q`
Expected: `55 passed`

再跑一遍全量测试，确认没有破坏前面的任务：

Run: `uv run pytest -q`
Expected: 全部通过，没有 `failed` 和 `error`（没有设置 `OOXML_XSD_DIR` 时有 1 个 `skipped`）

- [ ] **Step 5: 提交**


```bash
git add src/thesis_format/errors.py src/thesis_format/analyze examples/bigc-sample/thesis.md tests/test_markdown_analyzer.py
git commit -m "feat(analyze): parse Markdown into role-annotated blocks and add the sample thesis" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```


### Task 11: 命令行：analyze 子命令

把 P1 的 `cli.py`（只有 `--version`）整个替换成带 `analyze` 子命令的版本。P1 的 `build_parser()` 和 `--version`（打印 `thesis-format 0.1.0`）保持原样。不带子命令时打印帮助并返回 0，P1 的冒烟测试 `test_cli_without_args_returns_zero` 不受影响。

`analyze` 目前只支持 Markdown；`.docx` 输入返回退出码 2 并提示（Word 初稿在 P3 做）。出错（Markdown 语法问题、文件读写问题）打印「错误：第 N 行：…」并返回 1。

**Files:**
- Modify: `src/thesis_format/cli.py`（整个替换）
- Test: `tests/test_cli_analyze.py`

- [ ] **Step 1: 写失败的测试**

把下面的文件原样写入：`tests/test_cli_analyze.py`。

**`tests/test_cli_analyze.py`**

```python
import json
import shutil

from thesis_format.cli import main


def test_analyze_writes_structure_json(root, tmp_path, capsys, make_figures):
    shutil.copy(root / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    code = main(["analyze", str(tmp_path / "thesis.md"), "-o", str(tmp_path / "structure.json")])
    assert code == 0
    data = json.loads((tmp_path / "structure.json").read_text(encoding="utf-8"))
    assert data["source"] == "thesis.md"
    assert data["options"] == {"lists": ["figures", "tables", "symbols"]}
    assert data["blocks"][0] == {
        "id": 1, "kind": "paragraph", "index": 3, "role": "abstract",
        "text": data["blocks"][0]["text"], "confidence": 1.0, "confirmed": False,
    }
    assert "已写入" in capsys.readouterr().out


def test_analyze_reports_markdown_errors_with_line(tmp_path, capsys):
    (tmp_path / "bad.md").write_text("# 引言\n", encoding="utf-8")
    code = main(["analyze", str(tmp_path / "bad.md"), "-o", str(tmp_path / "s.json")])
    assert code == 1
    assert "第 1 行" in capsys.readouterr().err


def test_analyze_rejects_word_input_for_now(tmp_path, capsys):
    (tmp_path / "a.docx").write_bytes(b"x")
    assert main(["analyze", str(tmp_path / "a.docx"), "-o", str(tmp_path / "s.json")]) == 2
    assert "Markdown" in capsys.readouterr().err


def test_no_command_prints_help(capsys):
    assert main([]) == 0
    assert "analyze" in capsys.readouterr().out


def test_version_flag_still_works(capsys):
    import pytest

    with pytest.raises(SystemExit) as info:
        main(["--version"])
    assert info.value.code == 0
    assert "thesis-format 0.1.0" in capsys.readouterr().out


def test_citation_in_a_heading_is_an_error_with_the_line_and_writes_nothing(md_file, tmp_path, capsys):
    path = md_file("# 引言\n\n## 方法[1]\n")
    assert main(["analyze", str(path), "-o", str(tmp_path / "s.json")]) == 1
    assert "第 10 行：各级标题里不能有引用标注" in capsys.readouterr().err
    assert not (tmp_path / "s.json").exists()


def test_analyze_refuses_to_overwrite_its_input(md_file, capsys):
    path = md_file("# 引言\n\n正文。\n")
    before = path.read_bytes()
    assert main(["analyze", str(path), "-o", str(path)]) == 1
    assert "覆盖原文件" in capsys.readouterr().err
    assert path.read_bytes() == before
```

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest tests/test_cli_analyze.py -q`
Expected: FAIL，`SystemExit: 2`（P1 的 `cli.py` 不认识 `analyze`，argparse 报错退出）

- [ ] **Step 3: 写实现**

把下面的文件原样写入：`src/thesis_format/cli.py`。

**`src/thesis_format/cli.py`**

```python
"""Command line entry point for thesis-format."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from thesis_format import __version__
from thesis_format.analyze.markdown_analyzer import analyze_markdown
from thesis_format.errors import BuildError, MarkdownError
from thesis_format.structure import StructureError


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="thesis-format",
        description="Format Chinese degree theses in Word (docx).",
    )
    parser.add_argument(
        "--version", action="version", version=f"%(prog)s {__version__}"
    )
    sub = parser.add_subparsers(dest="command")

    analyze = sub.add_parser("analyze", help="识别每一块是什么角色，输出 structure.json")
    analyze.add_argument("input", help="Markdown 文件")
    analyze.add_argument("-o", "--output", required=True, help="structure.json 的输出路径")

    return parser


def _analyze(args) -> int:
    source = Path(args.input)
    if source.suffix.lower() in (".md", ".markdown"):
        structure = analyze_markdown(source, Path(args.output))
    elif source.suffix.lower() == ".docx":
        print("错误：Word 初稿的识别还没有实现，目前 analyze 只支持 Markdown。", file=sys.stderr)
        return 2
    else:
        print(f"错误：不支持的输入类型 {source.suffix}，目前只支持 .md", file=sys.stderr)
        return 2
    print(f"已写入 {args.output}：{len(structure.blocks)} 个块，清单：{', '.join(structure.options.lists) or '无'}")
    review = structure.needs_review()
    if review:
        print(f"有 {len(review)} 个块置信度低于 0.8，请逐个确认：")
        for block in review:
            print(f"  第 {block.index} 行 {block.role}：{block.text}")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    if args.command is None:
        parser.print_help()
        return 0
    try:
        return _analyze(args)
    except (MarkdownError, StructureError, BuildError, OSError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/test_cli_analyze.py -q`
Expected: `7 passed`

再跑一遍全量测试，确认没有破坏前面的任务：

Run: `uv run pytest -q`
Expected: 全部通过，没有 `failed` 和 `error`（没有设置 `OOXML_XSD_DIR` 时有 1 个 `skipped`）

- [ ] **Step 5: 提交**


```bash
git add src/thesis_format/cli.py tests/test_cli_analyze.py
git commit -m "feat(cli): add the analyze command" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```


### Task 12: 自动编号和行内内容渲染

- `numbering.py`：章（`第1章`）、节（`1.1`）、小节（`1.1.1`）、附录（`附录A`，要求按 A、B、C 顺序）、图（`图1-1`）、表（`表1-1`）、公式（`（1-1）`）。图表公式的第一个数字是章号，附录里是字母（`图A-1`）。「# 主要符号说明」不算章。全文只有一个公式时公式不编号。
- `inline.py`：把 markdown-it 的行内记号变成 Word 的文字片段（run）；脚注的内容也走这里，所以脚注里的加粗、斜体、公式都保留。直接格式只用于有语义的东西：加粗、斜体、上标（引用角标、脚注编号）、红色（转不了的公式）、行内代码用 Courier New。`[@fig:id]` 换成编号文字；`$…$` 换成 OMML（行内公式传 `display=False`；转不了的公式整段保留 LaTeX 原文标红）；脚注登记到 `FootnoteCollector`。段内换行（softbreak）在中文后面不加空格，在英文单词之间加一个空格。

**Files:**
- Create: `src/thesis_format/build/__init__.py`
- Create: `src/thesis_format/build/numbering.py`
- Create: `src/thesis_format/build/inline.py`
- Test: `tests/test_numbering.py`
- Test: `tests/test_inline.py`

- [ ] **Step 1: 写失败的测试**

把下面的文件原样写入：`tests/test_numbering.py`、`tests/test_inline.py`。

**`tests/test_numbering.py`**

```python
import pytest

from thesis_format.analyze.markdown_analyzer import MdBlock
from thesis_format.build.numbering import number_blocks, split_appendix
from thesis_format.errors import MarkdownError
from thesis_format.profile import load_profile


def blk(index, role, text="", **kw):
    return MdBlock(index, "paragraph", role, text, **kw)


@pytest.fixture(scope="module")
def profile():
    return load_profile("bigc")


def test_headings_figures_tables_equations_and_references(profile):
    blocks = [
        blk(10, "heading_1", "引言"), blk(11, "heading_2", "背景"), blk(12, "heading_3", "细节"),
        blk(13, "heading_2", "目的"), blk(14, "figure", "图", ident="a"),
        blk(15, "table_caption", "表", ident="t"), blk(16, "equation", ident="e1"),
        blk(20, "heading_1", "方法"), blk(21, "figure", "图", ident="b"), blk(22, "equation", ident="e2"),
        blk(30, "conclusion", "结论"), blk(31, "heading_2", "小结"),
        blk(40, "appendix_heading", "附录A 数据"), blk(41, "figure", "图"), blk(42, "table_caption", "表", ident="u"),
        blk(50, "appendix_heading", "附录B"),
    ]
    num = number_blocks(blocks, profile)
    assert [num.labels[i] for i in (10, 11, 12, 13, 20, 30, 31)] == [
        "第1章", "1.1", "1.1.1", "1.2", "第2章", "第3章", "3.1",
    ]
    assert (num.labels[14], num.labels[15], num.labels[21]) == ("图1-1", "表1-1", "图2-1")
    assert (num.labels[16], num.labels[22]) == ("（1-1）", "（2-1）")
    assert num.refs == {
        "fig:a": "图1-1", "tbl:t": "表1-1", "eq:e1": "式（1-1）", "fig:b": "图2-1", "eq:e2": "式（2-1）",
        "tbl:u": "表A-1",
    }
    assert (num.labels[40], num.labels[41], num.labels[50]) == ("附录A", "图A-1", "附录B")


def test_single_equation_is_not_numbered(profile):
    blocks = [blk(1, "heading_1", "引言"), blk(2, "equation", ident="e")]
    num = number_blocks(blocks, profile)
    assert 2 not in num.labels and num.refs == {} and not num.equations_numbered


def test_symbol_heading_does_not_count_as_a_chapter(profile):
    blocks = [
        blk(1, "heading_1", "主要符号说明"), MdBlock(3, "table", "symbol_table", "t"),
        blk(5, "heading_1", "引言"),
    ]
    num = number_blocks(blocks, profile)
    assert 1 not in num.labels and num.labels[5] == "第1章"


def test_appendix_letters_must_be_in_order(profile):
    with pytest.raises(MarkdownError, match="应为附录B"):
        number_blocks([blk(1, "appendix_heading", "附录A"), blk(9, "appendix_heading", "附录C")], profile)


def test_split_appendix():
    assert split_appendix("附录A 数据表") == ("A", "数据表")
    assert split_appendix("附录B") == ("B", "")
```

**`tests/test_inline.py`**

```python
import pytest
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from markdown_it.token import Token

from thesis_format.layout.xmlutil import text_of
from thesis_format.analyze.markdown_analyzer import make_parser
from thesis_format.build.inline import InlineContext, render_inline
from thesis_format.errors import MarkdownError
from thesis_format.layout.footnotes import FootnoteCollector


def _text_token(text):
    token = Token("text", "", 0)
    token.content = text
    return token


def make_ctx(**kw):
    ctx = dict(
        refs={"fig:a": "图1-1", "eq:e": "式（2-1）"},
        footnote_tokens={"1": [_text_token("脚注内容")]},
        collector=FootnoteCollector(),
        warnings=[],
        source_name="t.md",
    )
    ctx.update(kw)
    return InlineContext(**ctx)


def render(text, ctx=None, **kw):
    ctx = ctx or make_ctx()
    p = OxmlElement("w:p")
    # parse as a whole document so footnote definitions are known to the parser
    tokens = next(t for t in make_parser().parse(text + "\n\n[^1]: x") if t.type == "inline").children
    render_inline(p, tokens, ctx, 5, **kw)
    return p, ctx


def runs(p):
    return [(text_of(r), r.find(qn("w:rPr")) is not None and r.find(qn("w:rPr")).find(qn("w:vertAlign")) is not None)
            for r in p.findall(qn("w:r")) if r.find(qn("w:t")) is not None]


def test_citations_become_superscript_runs():
    p, _ = render("作用[1,3-5]在，见[2]15-19。")
    assert runs(p) == [("作用", False), ("[1,3-5]", True), ("在，见", False), ("[2]15-19", True), ("。", False)]


def test_citations_can_be_switched_off():
    p, _ = render("作用[1]在", citations=False)
    assert runs(p) == [("作用[1]在", False)]


def test_cross_reference_is_replaced_by_the_number():
    p, _ = render("如[@fig:a]所示，见[@eq:e]。")
    assert text_of(p) == "如图1-1所示，见式（2-1）。"


def test_unknown_cross_reference_is_an_error_with_the_line():
    with pytest.raises(MarkdownError) as info:
        render("见[@fig:zzz]")
    assert info.value.line == 5


def test_bold_italic_and_code():
    p, _ = render("普通**粗**和*斜*以及`code`")
    rs = p.findall(qn("w:r"))
    assert [text_of(r) for r in rs] == ["普通", "粗", "和", "斜", "以及", "code"]
    assert rs[1].find(qn("w:rPr")).find(qn("w:b")) is not None
    assert rs[3].find(qn("w:rPr")).find(qn("w:i")) is not None
    assert rs[5].find(qn("w:rPr")).find(qn("w:rFonts")).get(qn("w:ascii")) == "Courier New"
    assert rs[0].find(qn("w:rPr")) is None  # no direct format on plain text


def test_inline_math_becomes_omml():
    p, ctx = render("设 $x^2$ 为")
    assert len(p.findall(qn("m:oMath"))) == 1
    assert ctx.warnings == []


def test_inline_math_is_converted_in_inline_style(monkeypatch):
    from thesis_format.layout import equations

    seen = []
    real = equations.latex_to_omml
    monkeypatch.setattr(equations, "latex_to_omml", lambda latex, display=True: seen.append(display) or real(latex))
    render("设 $x^2$ 为")
    assert seen == [False]


def test_unsupported_inline_math_is_red_and_reported(fake_unsupported_math):
    p, ctx = render(r"设 $\unsupportedcmd$ 为")
    red = p.xpath('.//w:r[w:rPr/w:color/@w:val="FF0000"]')
    assert [text_of(r) for r in red] == [r"$\unsupportedcmd$"]
    assert [(w.kind, w.location) for w in ctx.warnings] == [("math", "t.md:5")]


def test_footnote_reference_registers_the_text():
    p, ctx = render("正文[^1]。")
    assert [text_of(el_) for entry in ctx.collector.entries for el_ in entry] == ["脚注内容"]
    assert p.xpath("string(.//w:footnoteReference/@w:id)") == "1"
    assert p.xpath("string(.//w:rStyle/@w:val)") == "FootnoteReference"


def test_undefined_footnote_label_is_an_error():
    token = Token("footnote_ref", "", 0)
    token.meta = {"label": "9"}
    with pytest.raises(MarkdownError, match="没有定义"):
        render_inline(OxmlElement("w:p"), [token], make_ctx(), 5)


def test_soft_break_adds_a_space_only_between_latin_words():
    p, _ = render("abc\ndef")
    assert text_of(p) == "abc def"
    p, _ = render("中文\n继续")
    assert text_of(p) == "中文继续"


def test_footnotes_keep_bold_italic_and_inline_formulas():
    from thesis_format.analyze.markdown_analyzer import make_parser

    inlines = [t for t in make_parser().parse("见[^1]\n\n[^1]: **粗**和*斜*以及 $x^2$ 公式。") if t.type == "inline"]
    ctx = make_ctx(footnote_tokens={"1": inlines[1].children})
    render_inline(OxmlElement("w:p"), inlines[0].children, ctx, 5)
    (entry,) = ctx.collector.entries
    assert [c.tag.split("}")[1] for c in entry] == ["r", "r", "r", "r", "oMath", "r"]
    assert entry[0].find(qn("w:rPr")).find(qn("w:b")) is not None
    assert entry[2].find(qn("w:rPr")).find(qn("w:i")) is not None
    assert ctx.warnings == []


def test_wenxian_citations_are_plain_in_every_context():
    p, _ = render("文献[12]提出，**文献**[3]和 `x` 文献 [4]；研究[5]表明")
    assert runs(p)[0] == ("文献[12]提出，", False)
    texts = runs(p)
    assert [t for t, sup in texts if sup] == ["[5]"]  # only the one that is not part of a sentence
    assert "".join(t for t, _ in texts) == "文献[12]提出，文献[3]和 x 文献 [4]；研究[5]表明"


def test_footnotes_follow_the_same_citation_rule():
    from thesis_format.analyze.markdown_analyzer import make_parser

    inlines = [t for t in make_parser().parse("见[^1]\n\n[^1]: 参考文献[7]指出，另见[8]。") if t.type == "inline"]
    ctx = make_ctx(footnote_tokens={"1": inlines[1].children})
    render_inline(OxmlElement("w:p"), inlines[0].children, ctx, 5)
    (entry,) = ctx.collector.entries
    got = [(text_of(r), r.find(qn("w:rPr")) is not None and r.find(qn("w:rPr")).find(qn("w:vertAlign")) is not None) for r in entry]
    assert got == [("参考文献[7]指出，另见", False), ("[8]", True), ("。", False)]
```

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest tests/test_numbering.py tests/test_inline.py -q`
Expected: FAIL，`ModuleNotFoundError: No module named 'thesis_format.build'`

- [ ] **Step 3: 写实现**

```bash
mkdir -p src/thesis_format/build && touch src/thesis_format/build/__init__.py
```

把下面的文件原样写入：`src/thesis_format/build/numbering.py`、`src/thesis_format/build/inline.py`。

**`src/thesis_format/build/numbering.py`**

```python
"""Automatic numbers: headings, figures, tables, equations and their references."""
from __future__ import annotations

from dataclasses import dataclass, field

from thesis_format.analyze.markdown_analyzer import APPENDIX_RE, MdBlock
from thesis_format.errors import MarkdownError
from thesis_format.profile import Profile


@dataclass
class Numbered:
    #: block index -> label ("第1章", "1.1", "图1-1", "表1-1", "（1-1）", "附录A")
    labels: dict[int, str] = field(default_factory=dict)
    #: "fig:id" / "tbl:id" / "eq:id" -> text used by [@kind:id]
    refs: dict[str, str] = field(default_factory=dict)
    #: equations are numbered only when the thesis has two or more
    equations_numbered: bool = False


def is_symbol_heading(blocks: list[MdBlock], i: int) -> bool:
    """The "# 主要符号说明" heading is the heading_1 right before the symbol table."""
    return blocks[i].role == "heading_1" and i + 1 < len(blocks) and blocks[i + 1].role == "symbol_table"


def split_appendix(text: str) -> tuple[str, str]:
    """"附录A 数据" -> ("A", "数据")."""
    match = APPENDIX_RE.match(text)
    assert match, text
    return match.group(1), match.group(2) or ""


def number_blocks(blocks: list[MdBlock], profile: Profile) -> Numbered:
    n = profile.numbering
    out = Numbered()
    out.equations_numbered = sum(1 for b in blocks if b.role == "equation") >= 2
    chapter = section = subsection = 0
    scope = ""  # "3" for chapter 3, "A" for appendix A
    counters = {"fig": 0, "tbl": 0, "eq": 0}
    last_letter = ""
    for i, b in enumerate(blocks):
        if b.role in ("heading_1", "conclusion") and not is_symbol_heading(blocks, i):
            chapter += 1
            section = subsection = 0
            scope = str(chapter)
            counters = dict.fromkeys(counters, 0)
            out.labels[b.index] = n.chapter.format(n=chapter)
        elif b.role == "heading_2":
            section += 1
            subsection = 0
            out.labels[b.index] = n.section.format(chapter=chapter, n=section)
        elif b.role == "heading_3":
            subsection += 1
            out.labels[b.index] = n.subsection.format(chapter=chapter, section=section, n=subsection)
        elif b.role == "appendix_heading":
            letter, _ = split_appendix(b.text)
            expected = chr(ord(last_letter) + 1) if last_letter else "A"
            if letter != expected:
                raise MarkdownError(b.index, f"附录要按 A、B、C 的顺序编号，这里应为附录{expected}")
            last_letter = scope = letter
            counters = dict.fromkeys(counters, 0)
            out.labels[b.index] = n.appendix.format(letter=letter)
        elif b.role == "figure":
            counters["fig"] += 1
            label = n.figure.format(chapter=scope, n=counters["fig"])
            out.labels[b.index] = label
            if b.ident:
                out.refs[f"fig:{b.ident}"] = label
        elif b.role == "table_caption":
            counters["tbl"] += 1
            label = n.table.format(chapter=scope, n=counters["tbl"])
            out.labels[b.index] = label
            if b.ident:
                out.refs[f"tbl:{b.ident}"] = label
        elif b.role == "equation" and out.equations_numbered:
            counters["eq"] += 1
            label = n.equation.format(chapter=scope, n=counters["eq"])
            out.labels[b.index] = label
            if b.ident:
                out.refs[f"eq:{b.ident}"] = n.equation_ref.format(number=label)
    return out
```

**`src/thesis_format/build/inline.py`**

```python
"""Render markdown-it inline tokens into runs.

Direct run formatting is limited to what carries meaning: bold, italic,
superscript (citations, footnote marks), red (failed LaTeX) and a monospace
font for inline code.
"""
from __future__ import annotations

from dataclasses import dataclass

from lxml import etree
from markdown_it.token import Token

from thesis_format.analyze.markdown_analyzer import XREF_RE
from thesis_format.errors import MarkdownError
from thesis_format.layout.citations import split_citations
from thesis_format.layout.equations import math_nodes
from thesis_format.layout.footnotes import FootnoteCollector
from thesis_format.layout.xmlutil import el, text_run
from thesis_format.report import BuildWarning

CODE_FONT = "Courier New"


@dataclass
class InlineContext:
    refs: dict[str, str]          # "fig:id" -> "图1-1"
    footnote_tokens: dict[str, list[Token]]  # markdown label -> inline tokens of the footnote
    collector: FootnoteCollector
    warnings: list[BuildWarning]
    source_name: str = ""

    def where(self, line: int) -> str:
        return f"{self.source_name}:{line}" if self.source_name else f"第 {line} 行"


@dataclass
class _Marks:
    bold: int = 0
    italic: int = 0
    tail: str = ""  # the last characters written before the current text (for "文献[12]")


def _text(p: etree._Element, text: str, marks: _Marks, ctx: InlineContext, line: int,
          *, citations: bool) -> None:
    """Plain text with ``[@kind:id]`` cross references and (optionally) citation marks."""
    pos = 0
    for match in XREF_RE.finditer(text):
        _plain(p, text[pos:match.start()], marks, citations)
        key = f"{match.group(1)}:{match.group(2)}"
        if key not in ctx.refs:
            raise MarkdownError(line, f"引用了没有编号的 {key}")
        p.append(text_run(ctx.refs[key], bold=bool(marks.bold), italic=bool(marks.italic)))
        marks.tail = ctx.refs[key]
        pos = match.end()
    _plain(p, text[pos:], marks, citations)


def _plain(p: etree._Element, text: str, marks: _Marks, citations: bool) -> None:
    if not text:
        return
    pieces = split_citations(text, marks.tail) if citations else [(text, False)]
    for piece, is_citation in pieces:
        p.append(text_run(piece, bold=bool(marks.bold), italic=bool(marks.italic), superscript=is_citation))
    marks.tail = (marks.tail + text)[-40:]


def render_inline(p: etree._Element, tokens: list[Token], ctx: InlineContext, line: int,
                  *, citations: bool = True) -> None:
    """Append the runs for ``tokens`` to paragraph ``p``."""
    marks = _Marks()
    last_char = ""
    for tok in tokens:
        kind = tok.type
        if kind == "text":
            _text(p, tok.content, marks, ctx, line, citations=citations)
            last_char = tok.content[-1:] or last_char
        elif kind == "softbreak":
            # a line break inside a paragraph: Chinese text needs no space, Latin text does
            if last_char and last_char.isascii() and not last_char.isspace():
                p.append(text_run(" "))
        elif kind == "hardbreak":
            p.append(el("r", el("br")))
        elif kind == "strong_open":
            marks.bold += 1
        elif kind == "strong_close":
            marks.bold -= 1
        elif kind == "em_open":
            marks.italic += 1
        elif kind == "em_close":
            marks.italic -= 1
        elif kind == "code_inline":
            p.append(text_run(tok.content, font=CODE_FONT))
            marks.tail = ""
        elif kind in ("link_open", "link_close"):
            continue
        elif kind == "math_inline":
            nodes, _ = math_nodes(tok.content, display=False, location=ctx.where(line), warnings=ctx.warnings)
            for node in nodes:
                p.append(node)
            marks.tail = ""
        elif kind == "footnote_ref":
            label = tok.meta["label"]
            if label not in ctx.footnote_tokens:
                raise MarkdownError(line, f"脚注 [^{label}] 没有定义")
            body = el("p")  # footnotes keep bold, italic, inline formulas and the same citation rule
            render_inline(body, ctx.footnote_tokens[label], ctx, line, citations=True)
            p.append(ctx.collector.reference_run(ctx.collector.add(list(body))))
            marks.tail = ""
        else:
            raise MarkdownError(line, f"行内内容暂不支持：{kind}")
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/test_numbering.py tests/test_inline.py -q`
Expected: `19 passed`

再跑一遍全量测试，确认没有破坏前面的任务：

Run: `uv run pytest -q`
Expected: 全部通过，没有 `failed` 和 `error`（没有设置 `OOXML_XSD_DIR` 时有 1 个 `skipped`）

- [ ] **Step 5: 提交**


```bash
git add src/thesis_format/build tests/test_numbering.py tests/test_inline.py
git commit -m "feat(build): add automatic numbering and inline rendering" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```


### Task 13: 从 Markdown 生成 docx，加最小自检

把前面所有的部件串起来（设计文档 §4 的 build、§7 的整体顺序）。

流程：读 `structure.json` → 核对源文件 sha256 → 重新解析 Markdown → 套用 `structure.json` 里的角色（`discard` 的块丢掉；只允许在同类角色之间改，例如 `body` 改成 `list_item`，`heading_1` 改成 `heading_2`；其他改动报错）→ 编号 → 从空白文档开始，按「前置部分、各章、后置部分」的顺序逐节生成 → 保存 → 自检。

分节顺序由配置里的 `front_order` 和 `back_order` 决定，不由 Markdown 里的先后决定。图清单、表清单、主要符号说明三节只在 `lists` 里选了才生成；`lists` 先取 `structure.json` 里的值，命令行 `--lists` 可以覆盖。每个部分各自一节，页眉右边写：摘要、ABSTRACT、目录、图清单、表清单、主要符号说明、各章章名（不带「第N章」）、结论、参考文献、附录标题（没有标题就写「附录A」）、致谢、声明页标题。

标题文字来自配置里的 `parts`，不来自 Markdown（Markdown 里的 `# 参考文献` 只用来识别）。

最小自检（`selfcheck.py`）：用 python-docx 重新打开生成的文件，断言样式齐全、关键样式的字体和字号、节数、每节 `pgNumType`、每节页眉文字，以及域和设置。域和设置按命名空间读取，不搜字符串：每节页脚要有一个完整的 `PAGE` 复杂域（begin、`instrText`、separate、end 都在），正文里要有完整的 `TOC \o` 域，声明页要有对应的 TC 域并且目录域带 `\f`，`w:updateFields` 要存在且 `w:val` 不是 false。每一节的页脚都不能链接到前一节（链接了的话 python-docx 会读到上一节的页脚，PAGE 检查会假通过），启用了图清单、表清单时要有各自完整的 `TOC \t` 域，`settings.xml` 里不能有 `attachedTemplate`。页脚里写着普通文字「PAGE」、正文里写着普通文字「TOC \o」、`updateFields` 设成 false，都必须被逐项报错（测试里有反例）。完整的 check 在 P4 做。

符号表在 build 时按符号的英文字母顺序排序（规范 3.4），整行一起移动；排序键是符号里的字母和数字（`$\alpha$` 按 alpha，`$s_i$` 按 si），不分大小写，先去掉只起修饰作用的命令（`\hat`、`\bar`、`\vec`、`\tilde`、`\dot`、`\mathbf`、`\mathrm`、`\text` 等：`$\hat{I}$` 按 i，`$\mathbf{x}$` 按 x）。表头行不动。

「紧跟表格之后」的状态只在一节之内有效：每一节开头都清零，所以以表格结尾的附录后面，致谢的第一段不会错套「表后正文」样式。图题、表题通过 `render_inline` 渲染，行内公式和斜体都保留；正文、表格单元格、图题、表题、脚注用同一条引用规则：`[n]` 紧跟在「文献」「参考文献」后面不设上标，其余设上标（摘要里不放引用）。示例论文里表3-2 的「文献[12]方法」因此保持正文字号。

含行内公式的正文段落用 `Math` 派生样式（最小值 20 磅），没有行内公式的仍然固定 20 磅；转不了的公式是红色文字，不算公式，不改行距。

`build_from_markdown` 同样拒绝覆盖输入：输出路径不能是 `structure.json`，也不能是 Markdown 源文件（含符号链接）。

`test_xml_order.py` 是个补充：Word 对 OOXML 子元素顺序很严格（顺序错了会提示文件损坏），本机没有 Word，所以用一张顺序表检查我们写出的 `pPr`、`rPr`、`sectPr`、`tcPr`、`tblPr`、`style`、`settings` 等元素的子元素顺序。这张表只覆盖 `w:` 命名空间，不看 `m:` 公式节点，也查不出悬空的关系 id，所以另外有两个测试：

- `test_package_relations.py`：每节的页眉页脚引用、每张图的 `r:embed`，都要指向真实存在、类型正确的部件；每个部件都有内容类型。
- `test_schema_validation.py`（可选）：用 ECMA-376 Transitional 的 `wml.xsd` 校验文档、样式表、设置、页眉页脚、脚注（含 `m:oMath` 公式）。XSD 文件不进仓库，用环境变量 `OOXML_XSD_DIR` 指向放着 `wml.xsd` 的目录（P1 做公式校验时下载过同一套文件）；没有设置时自动跳过，不要求进 CI。校验前去掉 python-docx 页眉模板带的 `mc:Ignorable` 属性（Word 在校验前就会处理它）。

如果 `test_sample_builds_clean` 报 `math` 警告：说明示例论文里的某个公式 P1 转不了。把示例论文里的公式改成 P1 验证报告里支持的写法，不要改 P2 的代码。

**Files:**
- Create: `src/thesis_format/build/selfcheck.py`
- Create: `src/thesis_format/build/from_markdown.py`
- Test: `tests/test_build_markdown.py`
- Test: `tests/test_selfcheck.py`
- Test: `tests/test_xml_order.py`
- Test: `tests/test_overwrite_guard.py`
- Test: `tests/test_package_relations.py`
- Test: `tests/test_schema_validation.py`

- [ ] **Step 1: 写失败的测试**

把下面的文件原样写入：`tests/test_build_markdown.py`、`tests/test_selfcheck.py`、`tests/test_xml_order.py`、`tests/test_overwrite_guard.py`、`tests/test_package_relations.py`、`tests/test_schema_validation.py`。

**`tests/test_build_markdown.py`**

```python
import shutil
import zipfile

import pytest
from docx import Document
from docx.oxml.ns import qn
from lxml import etree

from thesis_format.analyze.markdown_analyzer import analyze_markdown
from thesis_format.build.from_markdown import build_from_markdown
from thesis_format.layout.xmlutil import text_of
from thesis_format.profile import load_profile
from thesis_format.structure import StructureError, load_structure, save_structure


def body_paragraphs(docx_path):
    doc = Document(str(docx_path))
    return doc, [(p.style.style_id, p.text) for p in doc.paragraphs]


def test_sample_builds_clean(built_sample):
    work, profile, result = built_sample
    assert result.warnings == []
    assert result.problems == []
    assert (work / "thesis.docx").stat().st_size > 10_000


def test_sections_headers_and_page_number_formats(built_sample):
    work, profile, result = built_sample
    doc = Document(str(work / "thesis.docx"))
    rows = []
    for s in doc.sections:
        pg = s._sectPr.find(qn("w:pgNumType"))
        rows.append((s.header.paragraphs[0].text.split("\t")[1], pg.get(qn("w:fmt")), pg.get(qn("w:start"))))
    assert rows == [
        ("摘要", "upperRoman", "1"), ("ABSTRACT", "upperRoman", None), ("目录", "upperRoman", None),
        ("图清单", "upperRoman", None), ("表清单", "upperRoman", None), ("主要符号说明", "upperRoman", None),
        ("引言", "decimal", "1"), ("方法设计", "decimal", None), ("实验与分析", "decimal", None),
        ("结论", "decimal", None), ("参考文献", "decimal", None), ("网络结构参数", "decimal", None),
        ("致谢", "decimal", None), ("独创性声明和学位论文授权使用声明", "decimal", None),
    ]


def test_headings_numbering_and_captions(built_sample):
    work, _, _ = built_sample
    _, paragraphs = body_paragraphs(work / "thesis.docx")
    headings = [t for s, t in paragraphs if s in ("Heading1", "Heading2", "Heading3")]
    assert headings == [
        "摘要", "ABSTRACT", "图清单", "表清单", "主要符号说明",
        "第1章  引言", "1.1  研究背景", "1.2  研究内容", "1.2.1  技术路线",
        "第2章  方法设计", "2.1  图像预处理", "2.2  缺陷判定", "2.2.1  实现细节",
        "第3章  实验与分析", "3.1  数据集与评价指标", "3.2  实验结果",
        "第4章  结论", "参考文献", "附录A", "致谢",
    ]
    captions = [t for s, t in paragraphs if s in ("FigureCaption", "TableCaption")]
    assert captions == [
        "图1-1 整体技术路线", "表3-1 数据集中各类缺陷的数量", "表3-2 不同方法的检测结果对比",
        "图3-1 典型样本的检测效果", "表A-1 网络各层的主要参数",
    ]
    assert ("AppendixTitle", "网络结构参数") in paragraphs


def test_cross_references_and_list_markers(built_sample):
    work, _, _ = built_sample
    _, paragraphs = body_paragraphs(work / "thesis.docx")
    text = "\n".join(t for _, t in paragraphs)
    assert "整体技术路线如图1-1所示" in text
    assert "综合得分由式（2-2）给出" in text
    assert "见式（2-3）" in text
    assert "各方法的对比结果见表3-2" in text
    assert "[@" not in text
    items = [t for s, t in paragraphs if s == "ThesisBody" and t[:1] == "(" and t[2:3] == ")"]
    assert [t[:3] for t in items] == ["(1)", "(2)", "(3)", "(4)"]


def test_citations_are_superscript_and_not_in_headings(built_sample):
    work, _, _ = built_sample
    doc = Document(str(work / "thesis.docx"))
    sup = [r.text for p in doc.paragraphs for r in p.runs if r.font.superscript]
    assert sup == ["[1]", "[2,3]", "[4-6]", "[7]", "[8]", "[9]", "[10]", "[11]"]
    for p in doc.paragraphs:
        if p.style.style_id.startswith("Heading"):
            assert not any(r.font.superscript for r in p.runs)


def test_references_use_three_digit_tiers_and_a_tab(built_sample):
    work, _, _ = built_sample
    doc, paragraphs = body_paragraphs(work / "thesis.docx")
    refs = [(s, t) for s, t in paragraphs if s.startswith("ThesisReference")]
    assert len(refs) == 12
    assert [s for s, _ in refs[:9]] == ["ThesisReference1"] * 9
    assert [s for s, _ in refs[9:]] == ["ThesisReference2"] * 3
    assert refs[0][1].startswith("[1]\t张三")
    assert refs[9][1].startswith("[10]\tKingma")


def test_equations_normal_and_wide(built_sample):
    work, _, _ = built_sample
    doc = Document(str(work / "thesis.docx"))
    eq_paragraphs = [p for p in doc.paragraphs if p.style.style_id == "ThesisEquation"]
    assert [p.text for p in eq_paragraphs] == ["\t\t（2-1）", "\t\t（2-3）"]  # tab, formula, tab, number
    tables = doc.element.body.findall(qn("w:tbl"))
    wide = [t for t in tables if t.xpath(".//w:pStyle[@w:val='ThesisEquationNumber']")]
    assert len(wide) == 1 and text_of(wide[0]).endswith("（2-2）")


def test_three_line_tables_and_merged_header(built_sample):
    work, _, _ = built_sample
    doc = Document(str(work / "thesis.docx"))
    tables = [t for t in doc.element.body.findall(qn("w:tbl")) if not t.xpath(".//w:pStyle[@w:val='ThesisEquationNumber']")]
    assert len(tables) == 4  # symbols, data, compare, layers
    compare = tables[2]
    flags = [r.find(qn("w:trPr")).find(qn("w:tblHeader")) is not None for r in compare.findall(qn("w:tr"))]
    assert flags == [True, True, False, False, False]
    first = compare.findall(qn("w:tr"))[0].findall(qn("w:tc"))
    assert first[1].find(qn("w:tcPr")).find(qn("w:gridSpan")).get(qn("w:val")) == "2"
    assert first[0].find(qn("w:tcPr")).find(qn("w:vMerge")).get(qn("w:val")) == "restart"


def test_paragraph_after_a_table_uses_the_spaced_style(built_sample):
    work, _, _ = built_sample
    _, paragraphs = body_paragraphs(work / "thesis.docx")
    index = next(i for i, (s, t) in enumerate(paragraphs) if t.startswith("评价指标采用"))
    # this paragraph also holds inline formulas, hence the "Math" variant of the after-table style
    assert paragraphs[index][0] == "ThesisBodyAfterTableMath"
    assert not paragraphs[index + 1][0].startswith("ThesisBodyAfterTable")


def test_footnote_and_figures(built_sample):
    work, _, _ = built_sample
    doc = Document(str(work / "thesis.docx"))
    with zipfile.ZipFile(work / "thesis.docx") as z:
        assert "24 GB 显存" in z.read("word/footnotes.xml").decode("utf-8")
    assert len(doc.inline_shapes) == 2
    assert all(s.width <= 150 * 36000 + 2 for s in doc.inline_shapes)


def test_declaration_is_the_last_section_with_two_titles(built_sample):
    work, _, _ = built_sample
    _, paragraphs = body_paragraphs(work / "thesis.docx")
    tail = paragraphs[-11:]
    assert tail[0] == ("DeclarationTitle", "独创性声明")
    assert tail[5] == ("DeclarationTitle", "学位论文授权使用声明")
    assert not any(s.startswith("Heading") for s, _ in tail)  # neither title is an outline-level heading


def test_build_is_deterministic(built_sample, tmp_path):
    work, profile, _ = built_sample
    build_from_markdown(work / "structure.json", profile, tmp_path / "again.docx")
    assert (tmp_path / "again.docx").read_bytes() == (work / "thesis.docx").read_bytes()


def test_lists_option_overrides_structure(built_sample, tmp_path):
    work, profile, _ = built_sample
    result = build_from_markdown(work / "structure.json", profile, tmp_path / "a.docx", lists=["tables"])
    assert [p.header_right for p in result.plans][:5] == ["摘要", "ABSTRACT", "目录", "表清单", "引言"]
    assert any("symbols" in w.message for w in result.warnings)
    assert result.problems == []


def test_unsupported_math_stays_red_and_is_reported(built_sample, tmp_path, fake_unsupported_math):
    work, profile, _ = built_sample
    src = tmp_path / "t.md"
    src.write_text(
        (work / "thesis.md").read_text(encoding="utf-8").replace("$3 \\times 3$ | 16", "$\\unsupportedcmd$ | 16"),
        encoding="utf-8",
    )
    shutil.copytree(work / "figures", tmp_path / "figures")
    analyze_markdown(src, tmp_path / "s.json")
    result = build_from_markdown(tmp_path / "s.json", profile, tmp_path / "o.docx")
    assert [w.kind for w in result.warnings] == ["math"]
    table_line = next(i for i, line in enumerate(src.read_text(encoding="utf-8").split("\n"), 1) if "unsupportedcmd" in line)
    first_table_line = max(i for i in range(1, table_line) if src.read_text(encoding="utf-8").split("\n")[i - 1].startswith("Table:")) + 1
    assert result.warnings[0].location == f"t.md:{first_table_line}"  # first line of the table that holds the formula
    doc = Document(str(tmp_path / "o.docx"))
    red = doc.element.body.xpath('.//w:r[w:rPr/w:color/@w:val="FF0000"]')
    assert [text_of(r) for r in red] == ["$\\unsupportedcmd$"]


def test_changed_source_is_refused(built_sample, tmp_path):
    work, profile, _ = built_sample
    shutil.copytree(work, tmp_path / "w")
    with open(tmp_path / "w" / "thesis.md", "a", encoding="utf-8") as fh:
        fh.write("\n追加。\n")
    with pytest.raises(StructureError, match="sha256"):
        build_from_markdown(tmp_path / "w" / "structure.json", profile, tmp_path / "o.docx")


def test_discarded_blocks_are_left_out(built_sample, tmp_path):
    work, profile, _ = built_sample
    shutil.copytree(work, tmp_path / "w")
    structure = load_structure(tmp_path / "w" / "structure.json")
    for b in structure.blocks:
        if b.text.startswith("感谢导师"):
            b.role = "discard"
    save_structure(structure, tmp_path / "w" / "structure.json")
    build_from_markdown(tmp_path / "w" / "structure.json", profile, tmp_path / "o.docx")
    _, paragraphs = body_paragraphs(tmp_path / "o.docx")
    assert not any(t.startswith("感谢导师") for _, t in paragraphs)
    assert ("Heading1", "致谢") in paragraphs


def test_paragraphs_with_inline_formulas_use_the_at_least_line_height(built_sample):
    work, _, _ = built_sample
    doc, paragraphs = body_paragraphs(work / "thesis.docx")
    style_of = lambda prefix: next(s for s, t in paragraphs if t.startswith(prefix))  # noqa: E731
    assert style_of("设采集到的灰度图像为") == "ThesisBodyMath"  # has $I$, $\mu$, ...
    assert style_of("印刷品在生产过程中") == "ThesisBody"  # no formula: still exactly 20 pt
    lines = {
        s.get(qn("w:styleId")): s.find(qn("w:pPr")).find(qn("w:spacing")).get(qn("w:lineRule"))
        for s in doc.styles.element.findall(qn("w:style"))
        if s.find(qn("w:pPr")) is not None and s.find(qn("w:pPr")).find(qn("w:spacing")) is not None
    }
    assert (lines["ThesisBody"], lines["ThesisBodyMath"]) == ("exact", "atLeast")


def test_a_failed_formula_does_not_change_the_line_height(md_file, build_md, fake_unsupported_math):
    path = md_file(r"# 引言" "\n\n" r"只有一个转不了的公式 $\unsupportedcmd$ 在这里。" "\n\n" "普通 $x$ 公式。\n")
    docx, result = build_md(path)
    styles = [s for s, t in body_paragraphs(docx)[1] if "公式" in t]
    assert styles == ["ThesisBody", "ThesisBodyMath"]  # red text is not a formula object


def test_symbol_table_is_sorted_by_letter_and_rows_move_whole(md_file, build_md):
    body = (
        "# 主要符号说明\n\n| 符号 | 含义 | 单位 |\n|---|---|---|\n"
        "| z | 第四个 | m |\n| $\\alpha$ | 第二个 | rad |\n| a | 第一个 | s |\n| B | 第三个 | kg |\n\n"
        "# 引言\n\n正文。\n"
    )
    docx, _ = build_md(md_file(body))
    symbols = Document(str(docx)).tables[0]
    rows = [[c.text for c in row.cells] for row in symbols.rows]
    assert rows[0] == ["符号", "含义", "单位"]
    # alpha's symbol is an equation object, so its cell text is empty; the rest of the row travels with it
    assert [r[1:] for r in rows[1:]] == [["第一个", "s"], ["第二个", "rad"], ["第三个", "kg"], ["第四个", "m"]]
    assert [r[0] for r in rows[1:]] == ["a", "", "B", "z"]


def test_sample_symbol_table_is_sorted_even_though_the_source_is_not(built_sample):
    work, _, _ = built_sample
    symbols = Document(str(work / "thesis.docx")).tables[0]
    meanings = [row.cells[1].text for row in symbols.rows]
    assert meanings == ["含义", "样本数量", "精确率", "召回率", "第  项检测得分"]  # N, P, R, s_i (the formula object between the spaces is not text)


def test_malformed_formula_that_fails_to_convert_does_not_break_the_build(md_file, build_md, fake_unsupported_math):
    path = md_file("# 引言\n\n$$ \\sqrt[3{x} \\unsupportedcmd $$\n\n正文。\n")
    docx, result = build_md(path)  # used to raise ValueError inside the width estimate
    assert [(w.kind, w.location) for w in result.warnings] == [("math", "t.md:10")]
    doc = Document(str(docx))
    red = doc.element.body.xpath('.//w:r[w:rPr/w:color/@w:val="FF0000"]')
    assert [text_of(r) for r in red] == ["$$\\sqrt[3{x} \\unsupportedcmd$$"]
    assert doc.element.body.findall(qn("w:tbl")) == []  # kept in the normal one-paragraph layout
    assert red[0].getparent().xpath("string(w:pPr/w:pStyle/@w:val)") == "ThesisEquation"


def test_citation_in_a_table_caption_is_superscript(md_file, build_md):
    body = "# 引言\n\nTable: 数据来自[3] {#tbl:a}\n| a | b |\n|---|---|\n| 1 | 2 |\n"
    docx, _ = build_md(md_file(body))
    caption = next(p for p in Document(str(docx)).paragraphs if p.style.style_id == "TableCaption")
    assert [(r.text, bool(r.font.superscript)) for r in caption.runs] == [
        ("表1-1 ", False), ("数据来自", False), ("[3]", True),
    ]


def test_declaration_fallback_builds_and_passes_the_self_check(built_sample, tmp_path):
    from thesis_format.profile import Declaration, DeclTitle

    work, profile, _ = built_sample
    fallback = profile.model_copy(deep=True)
    fragments = list(fallback.declaration.fragments)
    fragments[0] = DeclTitle(kind="title", text="独创性声明", in_toc=True)
    fallback.declaration = Declaration(fragments=fragments)
    result = build_from_markdown(work / "structure.json", fallback, tmp_path / "f.docx")
    assert result.problems == []
    _, paragraphs = body_paragraphs(tmp_path / "f.docx")
    assert ("Heading1", "独创性声明") in paragraphs
    with zipfile.ZipFile(tmp_path / "f.docx") as z:
        xml = z.read("word/document.xml").decode("utf-8")
    assert " TC " not in xml and "\\f " not in xml


def test_first_paragraph_after_a_table_ending_section_is_plain_body(built_sample):
    work, _, _ = built_sample
    _, paragraphs = body_paragraphs(work / "thesis.docx")
    i = paragraphs.index(("Heading1", "致谢"))  # the appendix before it ends with a table
    assert paragraphs[i + 1][0] == "ThesisBody"
    assert paragraphs[i - 1][0] != "ThesisBody"  # i.e. the appendix really does end with a table block


def test_abstract_and_keywords_labels_are_bold_and_words_are_separated(built_sample):
    work, _, _ = built_sample
    doc = Document(str(work / "thesis.docx"))
    by_style = [p for p in doc.paragraphs if p.style.style_id == "ThesisKeywords"]
    zh, en = by_style
    assert [(r.text, bool(r.font.bold)) for r in zh.runs] == [
        ("关键词：", True), ("印刷品；缺陷检测；机器视觉；轻量卷积网络", False)
    ]
    assert [(r.text, bool(r.font.bold)) for r in en.runs] == [
        ("KEYWORDS：", True), ("printed products; defect detection; machine vision; lightweight CNN", False)
    ]
    abstracts = [p.text for p in doc.paragraphs[:3]]
    assert abstracts[0] == "摘要" and abstracts[1].startswith("针对印刷品表面缺陷检测")


def test_appendix_text_after_a_table_uses_the_appendix_after_table_styles(md_file, build_md):
    body = (
        "# 引言\n\n正文。\n\n# 附录A 数据\n\n"
        "Table: 表一 {#tbl:a}\n| a | b |\n|---|---|\n| 1 | 2 |\n\n表后的附录正文。\n\n"
        "Table: 表二 {#tbl:b}\n| a | b |\n|---|---|\n| 1 | 2 |\n\n含公式 $x$ 的表后附录正文。\n"
    )
    docx, _ = build_md(md_file(body))
    doc = Document(str(docx))
    style_of = lambda prefix: next(p.style.style_id for p in doc.paragraphs if p.text.startswith(prefix))  # noqa: E731
    assert style_of("表后的附录正文") == "ThesisAppendixBodyAfterTable"
    assert style_of("含公式") == "ThesisAppendixBodyAfterTableMath"
    ids = {s.get(qn("w:styleId")) for s in doc.styles.element.findall(qn("w:style"))}
    assert {"ThesisAppendixBodyAfterTable", "ThesisAppendixBodyAfterTableMath"} <= ids  # both are defined


def test_citations_in_table_cells_follow_the_same_rule_as_the_body(built_sample):
    work, _, _ = built_sample
    doc = Document(str(work / "thesis.docx"))
    cell = next(c for t in doc.tables for row in t.rows for c in row.cells if c.text.startswith("文献"))
    # "文献[12]方法": the number is part of the sentence, so it keeps the running-text size
    assert [(r.text, bool(r.font.superscript)) for r in cell.paragraphs[0].runs] == [("文献[12]方法", False)]


def test_one_rule_for_body_cells_captions_and_footnotes(md_file, build_md):
    body = (
        "# 引言\n\n文献[1]提出，研究[2]表明[^n]。\n\n"
        "Table: 文献[3]的数据[4] {#tbl:a}\n| 来源 | 备注 |\n|---|---|\n| 文献[5] | 见[6] |\n\n"
        "[^n]: 参考文献[7]指出[8]。\n"
    )
    docx, _ = build_md(md_file(body))
    doc = Document(str(docx))
    sup = lambda paragraph: [r.text for r in paragraph.runs if r.font.superscript]  # noqa: E731
    body_p = next(p for p in doc.paragraphs if p.text.startswith("文献[1]"))
    assert sup(body_p) == ["[2]"]
    caption = next(p for p in doc.paragraphs if p.style.style_id == "TableCaption")
    assert sup(caption) == ["[4]"] and "文献[3]的数据" in caption.text
    cells = [c.paragraphs[0] for c in doc.tables[0].rows[1].cells]
    assert [sup(c) for c in cells] == [[], ["[6]"]]
    with zipfile.ZipFile(docx) as z:
        note = etree.fromstring(z.read("word/footnotes.xml"))
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    marked = note.xpath('//w:footnote[@w:id="1"]//w:r[w:rPr/w:vertAlign]/w:t/text()', namespaces={"w": W})
    assert marked == ["[8]"]


def test_caption_formulas_and_italics_are_rendered(md_file, build_md, write_png, tmp_path):
    write_png(tmp_path / "a.png", 8, 8)
    body = (
        "# 引言\n\n![指标 *F* 与 $F_1$](a.png){#fig:a}\n\n"
        "Table: 数据 $x$ 的统计 {#tbl:t}\n| a | b |\n|---|---|\n| 1 | 2 |\n"
    )
    docx, _ = build_md(md_file(body))
    doc = Document(str(docx))
    figure = next(p for p in doc.paragraphs if p.style.style_id == "FigureCaption")._p
    assert [c.tag.split("}")[1] for c in figure if not c.tag.endswith("pPr")] == ["r", "r", "r", "r", "oMath"]  # label, text, italic F, text, formula
    assert figure.xpath("count(w:r[w:rPr/w:i])") == 1
    assert "$" not in text_of(figure) and "*" not in text_of(figure)
    table = next(p for p in doc.paragraphs if p.style.style_id == "TableCaption")._p
    assert len(table.xpath("m:oMath")) == 1
    assert text_of(table) == "表1-1 数据  的统计"  # no "{#tbl:t}" and no "Table:" left behind


def test_symbol_sort_ignores_decoration_commands(md_file, build_md):
    body = (
        "# 主要符号说明\n\n| 符号 | 含义 | 单位 |\n|---|---|---|\n"
        "| $\\mathbf{x}$ | 第四 | m |\n| $\\hat{I}$ | 第二 | A |\n| $\\mathrm{max}$ | 第三 | - |\n"
        "| $\\bar{a}$ | 第一 | s |\n\n# 引言\n\n正文。\n"
    )
    docx, _ = build_md(md_file(body))
    rows = [[c.text for c in row.cells] for row in Document(str(docx)).tables[0].rows]
    assert [r[1] for r in rows[1:]] == ["第一", "第二", "第三", "第四"]  # a, i, max, x


def test_symbol_key_examples():
    from thesis_format.build.from_markdown import _symbol_key

    expected = {
        r"$\hat{I}$": "i", r"$\mathbf{x}$": "x", r"$\mathrm{max}$": "max",
        r"$\alpha$": "alpha", r"$\vec{v}_0$": "v0", "$s_i$": "si",
    }
    assert {text: _symbol_key(text)[0] for text in expected} == expected


def test_edited_list_items_get_real_numbers_in_the_document(md_file, tmp_path):
    path = md_file("# 引言\n\n- 甲\n- 乙\n\n丙段落\n")
    analyze_markdown(path, tmp_path / "s.json")
    structure = load_structure(tmp_path / "s.json")
    next(b for b in structure.blocks if b.text == "丙段落").role = "list_item"
    save_structure(structure, tmp_path / "s.json")
    build_from_markdown(tmp_path / "s.json", load_profile("bigc"), tmp_path / "o.docx")
    _, paragraphs = body_paragraphs(tmp_path / "o.docx")
    assert [t for _, t in paragraphs if t[:1] == "("] == ["(1)甲", "(2)乙", "(3)丙段落"]


def test_footnotes_keep_rich_text_and_formulas_in_the_document(md_file, build_md):
    docx, result = build_md(md_file("# 引言\n\n正文[^a]。\n\n[^a]: 见**粗体**、*斜体*和 $x^2$。\n"))
    assert result.problems == [] and result.warnings == []
    with zipfile.ZipFile(docx) as z:
        root = etree.fromstring(z.read("word/footnotes.xml"))
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main", "m": "http://schemas.openxmlformats.org/officeDocument/2006/math"}
    note = root.xpath('w:footnote[@w:id="1"]', namespaces=ns)[0]
    assert len(note.xpath(".//m:oMath", namespaces=ns)) == 1
    assert len(note.xpath(".//w:r[w:rPr/w:b]", namespaces=ns)) == 1 and len(note.xpath(".//w:r[w:rPr/w:i]", namespaces=ns)) == 1


def test_a_heading_with_a_formula_is_built(md_file, build_md):
    docx, result = build_md(md_file("# 引言\n\n## 数组 $a[1]$ 的用法\n\n正文。\n"))
    heading = next(p for p in Document(str(docx)).paragraphs if p.style.style_id == "Heading2")
    assert heading.text.startswith("1.1  数组") and len(heading._p.xpath("m:oMath")) == 1
```

**`tests/test_selfcheck.py`**

```python
import dataclasses
import re
import zipfile

from thesis_format.build.selfcheck import selfcheck


def test_selfcheck_passes_on_the_sample(built_sample):
    work, profile, result = built_sample
    assert selfcheck(work / "thesis.docx", profile, result.plans, result.lists) == []


def test_selfcheck_reports_wrong_section_count_header_and_format(built_sample):
    work, profile, result = built_sample
    plans = list(result.plans)
    problems = selfcheck(work / "thesis.docx", profile, plans[:-1], result.lists)
    assert any("节数是 14，应为 13" in p for p in problems)

    plans[1] = dataclasses.replace(plans[1], header_right="别的")
    plans[7] = dataclasses.replace(plans[7], num_fmt="upperRoman")
    problems = selfcheck(work / "thesis.docx", profile, plans, result.lists)
    assert any("第 2 节的页眉" in p for p in problems)
    assert any("第 8 节的页码格式不是 upperRoman" in p for p in problems)


def test_selfcheck_reports_unreadable_files(built_sample, tmp_path):
    _, profile, result = built_sample
    (tmp_path / "x.docx").write_bytes(b"not a zip")
    assert "无法重新打开" in selfcheck(tmp_path / "x.docx", profile, result.plans, result.lists)[0]


# ---- counter-examples: look-alikes must not pass for the real thing ----------


def tamper(src, dst, part, edit):
    """Copy a docx, replacing the text of one part with ``edit(text)``."""
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == part:
                data = edit(data.decode("utf-8")).encode("utf-8")
            zout.writestr(item, data)
    return dst


def test_plain_text_page_in_a_footer_is_not_a_page_field(built_sample, tmp_path):
    work, profile, result = built_sample
    fake = lambda xml: re.sub(r"<w:p>.*</w:p>", '<w:p><w:r><w:t>PAGE</w:t></w:r></w:p>', xml, flags=re.S)  # noqa: E731
    path = tamper(work / "thesis.docx", tmp_path / "a.docx", "word/footer1.xml", fake)
    problems = selfcheck(path, profile, result.plans, result.lists)
    assert problems == ["第 1 节的页脚没有完整的 PAGE 域（begin、separate、end）"]


def test_page_field_without_end_is_incomplete(built_sample, tmp_path):
    work, profile, result = built_sample
    drop_end = lambda xml: xml.replace('<w:fldChar w:fldCharType="end"/>', "")  # noqa: E731
    path = tamper(work / "thesis.docx", tmp_path / "a.docx", "word/footer2.xml", drop_end)
    assert selfcheck(path, profile, result.plans, result.lists) == ["第 2 节的页脚没有完整的 PAGE 域（begin、separate、end）"]


def test_plain_text_toc_in_the_body_is_not_a_toc_field(built_sample, tmp_path):
    work, profile, result = built_sample

    def edit(xml):
        xml = xml.replace(" TOC \\o &quot;1-3&quot;", " NOTTOC").replace(' TOC \\o "1-3"', " NOTTOC")
        return xml.replace("</w:body>", '<w:p><w:r><w:t>TOC \\o "1-3"</w:t></w:r></w:p></w:body>')

    path = tamper(work / "thesis.docx", tmp_path / "a.docx", "word/document.xml", edit)
    problems = selfcheck(path, profile, result.plans, result.lists)
    assert any("没有完整的目录域" in p for p in problems), problems


def test_toc_field_without_separate_is_incomplete(built_sample, tmp_path):
    work, profile, result = built_sample

    def edit(xml):  # remove the separate of the first field in the body, which is the main TOC
        marker = '<w:fldChar w:fldCharType="separate"/>'
        return xml.replace(marker, "", 1) if "TOC \\o" in xml else xml

    path = tamper(work / "thesis.docx", tmp_path / "a.docx", "word/document.xml", edit)
    problems = selfcheck(path, profile, result.plans, result.lists)
    assert any("没有完整的目录域" in p for p in problems), problems


def test_update_fields_switched_off_is_reported(built_sample, tmp_path):
    work, profile, result = built_sample
    off = lambda xml: xml.replace('<w:updateFields w:val="true"/>', '<w:updateFields w:val="false"/>')  # noqa: E731
    path = tamper(work / "thesis.docx", tmp_path / "a.docx", "word/settings.xml", off)
    assert selfcheck(path, profile, result.plans, result.lists) == ["settings.xml 里的 updateFields 没有打开"]


def test_missing_declaration_tc_entry_is_reported(built_sample, tmp_path):
    work, profile, result = built_sample
    drop = lambda xml: xml.replace("TC &quot;", "XX &quot;").replace('TC "', 'XX "')  # noqa: E731
    path = tamper(work / "thesis.docx", tmp_path / "a.docx", "word/document.xml", drop)
    problems = selfcheck(path, profile, result.plans, result.lists)
    assert any("缺少目录条目的 TC 域" in p for p in problems), problems


def test_footer_linked_to_the_previous_section_is_reported(built_sample, tmp_path):
    work, profile, result = built_sample

    def unlink_third(xml):  # drop the footer reference of the third section: it now inherits the second
        refs = list(re.finditer(r"<w:footerReference [^>]*/>", xml))
        return xml[: refs[2].start()] + xml[refs[2].end():]

    path = tamper(work / "thesis.docx", tmp_path / "a.docx", "word/document.xml", unlink_third)
    assert selfcheck(path, profile, result.plans, result.lists) == ["第 3 节的页脚链接到了前一节"]


def test_enabled_lists_need_their_own_toc_t_field(built_sample, tmp_path):
    work, profile, result = built_sample
    assert result.lists == ["figures", "tables", "symbols"]
    rename = lambda xml: xml.replace('\\t &quot;表题,1&quot;', "\\t &quot;别的,1&quot;").replace('\\t "表题,1"', '\\t "别的,1"')  # noqa: E731
    path = tamper(work / "thesis.docx", tmp_path / "a.docx", "word/document.xml", rename)
    problems = selfcheck(path, profile, result.plans, result.lists)
    assert len(problems) == 1 and "表清单" in problems[0] and "TOC \\h \\z \\t" in problems[0]
    # a list that is switched off needs no field
    assert selfcheck(path, profile, result.plans, ["figures"]) == []


def test_attached_template_in_settings_is_reported(built_sample, tmp_path):
    work, profile, result = built_sample
    add = lambda xml: xml.replace("<w:zoom", '<w:attachedTemplate r:id="rId9"/><w:zoom')  # noqa: E731
    path = tamper(work / "thesis.docx", tmp_path / "a.docx", "word/settings.xml", add)
    assert "settings.xml 里有 attachedTemplate" in selfcheck(path, profile, result.plans, result.lists)
```

**`tests/test_xml_order.py`**

```python
"""Child order of the elements we write must follow the OOXML schema.

Word is strict about this (it may report the file as corrupt), WPS is not, so
there is no other cheap way to catch a mistake without Word.
"""
import zipfile

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

ORDER = {
    "pPr": "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs "
           "suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd "
           "snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment "
           "textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange",
    "rPr": "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid "
           "vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs "
           "em lang eastAsianLayout specVanish oMath",
    "sectPr": "headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType "
              "pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings",
    "tcPr": "cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark",
    "tblPr": "tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing "
             "tblInd tblBorders shd tblLayout tblCellMar tblLook",
    "tblBorders": "top left start bottom right end insideH insideV",
    "tcBorders": "top left start bottom right end insideH insideV tl2br tr2bl",
    "pBdr": "top left bottom right between bar",
    "style": "name aliases basedOn next link autoRedefine hidden uiPriority semiHidden unhideWhenUsed qFormat locked "
             "personal personalCompose personalReply rsid pPr rPr tblPr trPr tcPr tblStylePr",
    "settings": "writeProtection view zoom removePersonalInformation removeDateAndTime doNotDisplayPageBoundaries "
                "displayBackgroundShape printPostScriptOverText printFractionalCharacterWidth printFormsData "
                "embedTrueTypeFonts embedSystemFonts saveSubsetFonts saveFormsData mirrorMargins alignBordersAndEdges "
                "bordersDoNotSurroundHeader bordersDoNotSurroundFooter gutterAtTop hideSpellingErrors "
                "hideGrammaticalErrors activeWritingStyle proofState formsDesign attachedTemplate linkStyles "
                "stylePaneFormatFilter stylePaneSortMethod documentType mailMerge revisionView trackRevisions "
                "doNotTrackMoves doNotTrackFormatting documentProtection autoFormatOverride styleLockTheme "
                "styleLockQFSet defaultTabStop autoHyphenation consecutiveHyphenLimit hyphenationZone "
                "doNotHyphenateCaps showEnvelope summaryLength clickAndTypeStyle defaultTableStyle evenAndOddHeaders "
                "bookFoldRevPrinting bookFoldPrinting bookFoldPrintingSheets drawingGridHorizontalSpacing "
                "drawingGridVerticalSpacing displayHorizontalDrawingGridEvery displayVerticalDrawingGridEvery "
                "doNotUseMarginsForDrawingGridOrigin drawingGridHorizontalOrigin drawingGridVerticalOrigin "
                "doNotShadeFormData noPunctuationKerning characterSpacingControl printTwoOnOne strictFirstAndLastChars "
                "noLineBreaksAfter noLineBreaksBefore savePreviewPicture doNotValidateAgainstSchema saveInvalidXml "
                "ignoreMixedContent alwaysShowPlaceholderText doNotDemarcateInvalidXml saveXmlDataOnly "
                "useXSLTWhenSaving saveThroughXslt showXMLTags alwaysMergeEmptyNamespace updateFields hdrShapeDefaults "
                "footnotePr endnotePr compat docVars rsids mathPr attachedSchema themeFontLang clrSchemeMapping "
                "doNotIncludeSubdocsInStats doNotAutoCompressPictures forceUpgrade captions readModeInkLockDown "
                "smartTagType schemaLibrary shapeDefaults doNotEmbedSmartTags decimalSymbol listSeparator",
}
ORDER = {k: v.split() for k, v in ORDER.items()}


def check_part(xml: bytes, name: str) -> list[str]:
    problems = []
    root = etree.fromstring(xml)
    for element in root.iter():
        if not isinstance(element.tag, str) or not element.tag.startswith("{" + W):
            continue
        local = element.tag.split("}")[1]
        if local not in ORDER:
            continue
        order = ORDER[local]
        last = -1
        for child in element:
            if not isinstance(child.tag, str) or not child.tag.startswith("{" + W):
                continue
            cname = child.tag.split("}")[1]
            if cname not in order:
                problems.append(f"{name}: <{local}> has unexpected child <{cname}>")
                continue
            pos = order.index(cname)
            if pos < last:
                problems.append(f"{name}: <{cname}> is out of order inside <{local}>")
            last = max(last, pos)
    return problems


def test_generated_parts_follow_schema_order(built_sample):
    work, _, _ = built_sample
    problems = []
    with zipfile.ZipFile(work / "thesis.docx") as z:
        parts = [n for n in z.namelist() if n.startswith("word/") and n.endswith(".xml")]
        assert "word/footnotes.xml" in parts and "word/settings.xml" in parts
        for name in parts:
            problems += check_part(z.read(name), name)
    assert problems == []


def test_order_checker_catches_a_mistake():
    bad = f'<w:pPr xmlns:w="{W}"><w:jc w:val="center"/><w:pStyle w:val="X"/></w:pPr>'.encode()
    assert check_part(bad, "bad.xml") == ["bad.xml: <pStyle> is out of order inside <pPr>"]
```

**`tests/test_overwrite_guard.py`**

```python
"""analyze and build must never write over the file they read."""
import os

import pytest

from thesis_format.analyze.markdown_analyzer import analyze_markdown
from thesis_format.build.from_markdown import build_from_markdown
from thesis_format.errors import BuildError
from thesis_format.profile import load_profile


def test_analyze_refuses_to_overwrite_the_markdown_source(md_file):
    path = md_file("# 引言\n\n正文。\n")
    before = path.read_bytes()
    with pytest.raises(BuildError, match="覆盖原文件"):
        analyze_markdown(path, path)
    assert path.read_bytes() == before


def test_analyze_refuses_a_symlink_to_the_source(md_file, tmp_path):
    path = md_file("# 引言\n\n正文。\n")
    before = path.read_bytes()
    link = tmp_path / "structure.json"
    os.symlink(path, link)
    with pytest.raises(BuildError, match="覆盖原文件"):
        analyze_markdown(path, link)
    assert path.read_bytes() == before and link.is_symlink()


def test_analyze_refuses_a_different_spelling_of_the_same_path(md_file, tmp_path):
    path = md_file("# 引言\n\n正文。\n")
    before = path.read_bytes()
    with pytest.raises(BuildError):
        analyze_markdown(path, tmp_path / "." / "t.md")
    assert path.read_bytes() == before


def test_build_refuses_to_overwrite_its_inputs(md_file, tmp_path):
    path = md_file("# 引言\n\n正文。\n")
    structure = tmp_path / "s.json"
    analyze_markdown(path, structure)
    profile = load_profile("bigc")
    src_before, structure_before = path.read_bytes(), structure.read_bytes()
    for target in (path, structure):
        with pytest.raises(BuildError, match="覆盖原文件"):
            build_from_markdown(structure, profile, target)
    link = tmp_path / "out.docx"
    os.symlink(path, link)
    with pytest.raises(BuildError, match="覆盖原文件"):
        build_from_markdown(structure, profile, link)
    assert path.read_bytes() == src_before and structure.read_bytes() == structure_before
```

**`tests/test_package_relations.py`**

```python
"""Every relationship id used in the document must point at a real part of the right type."""
import posixpath
import zipfile

from lxml import etree

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"


def load_rels(z, part):
    folder, name = posixpath.split(part)
    rels_name = posixpath.join(folder, "_rels", name + ".rels")
    root = etree.fromstring(z.read(rels_name))
    out = {}
    for rel in root.findall(f"{{{PKG_NS}}}Relationship"):
        target = posixpath.normpath(posixpath.join(folder, rel.get("Target")))
        out[rel.get("Id")] = (rel.get("Type"), target)
    return out


def used_ids(root):
    ids = []
    for element in root.iter():
        for key, value in element.attrib.items():
            if key.startswith(f"{{{R_NS}}}"):
                ids.append((etree.QName(element).localname, etree.QName(key).localname, value))
    return ids


def test_every_r_id_resolves_to_an_existing_part_of_the_right_type(built_sample):
    work, _, _ = built_sample
    expected_type = {"headerReference": "header", "footerReference": "footer", "blip": "image"}
    with zipfile.ZipFile(work / "thesis.docx") as z:
        names = set(z.namelist())
        rels = load_rels(z, "word/document.xml")
        used = used_ids(etree.fromstring(z.read("word/document.xml")))
        kinds = {tag for tag, _, _ in used}
        assert {"headerReference", "footerReference", "blip"} <= kinds  # the sample really uses all three
        for tag, attr, rid in used:
            assert rid in rels, f"dangling r:{attr}={rid} on <{tag}>"
            rel_type, target = rels[rid]
            assert rel_type == TYPE + expected_type[tag], (tag, rid, rel_type)
            assert target in names, f"{target} is referenced but missing"
        # 14 sections: one header and one footer each; two figures
        counts = {t: sum(1 for tag, _, _ in used if tag == t) for t in expected_type}
        assert counts == {"headerReference": 14, "footerReference": 14, "blip": 2}
        # the footnotes part is related and every part has a content type
        assert any(t == TYPE + "footnotes" for t, _ in rels.values())
        content = etree.fromstring(z.read("[Content_Types].xml"))
        defaults = {d.get("Extension") for d in content.findall(f"{{{CT_NS}}}Default")}
        overrides = {o.get("PartName") for o in content.findall(f"{{{CT_NS}}}Override")}
        for name in names - {"[Content_Types].xml"}:
            assert "/" + name in overrides or name.rsplit(".", 1)[-1] in defaults, name


def test_unused_relationships_do_not_point_at_missing_parts(built_sample):
    work, _, _ = built_sample
    with zipfile.ZipFile(work / "thesis.docx") as z:
        names = set(z.namelist())
        for part in [n for n in names if n.endswith(".rels") and n.startswith("word/_rels/")]:
            owner = posixpath.join("word", posixpath.basename(part)[: -len(".rels")])
            for rid, (_, target) in load_rels(z, owner).items():
                assert target in names, (part, rid, target)
```

**`tests/test_schema_validation.py`**

```python
"""Optional: validate the generated parts against the ECMA-376 Transitional schema.

The schema files are not part of the repository. Point ``OOXML_XSD_DIR`` at a
folder that holds ``wml.xsd`` and the files it imports; without it these tests
are skipped (they are not required in CI).
"""
import os
import zipfile
from pathlib import Path

import pytest
from lxml import etree

XSD_DIR = os.environ.get("OOXML_XSD_DIR", "")
pytestmark = pytest.mark.skipif(
    not (XSD_DIR and (Path(XSD_DIR) / "wml.xsd").is_file()),
    reason="set OOXML_XSD_DIR to a folder with the ECMA-376 Transitional wml.xsd",
)

MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"


def strip_mc(root):
    """Drop mc:Ignorable (python-docx's header template carries it); Word consumes it before validation."""
    for element in root.iter():
        element.attrib.pop(MC + "Ignorable", None)
    return root


@pytest.fixture(scope="module")
def schema():
    return etree.XMLSchema(etree.parse(str(Path(XSD_DIR) / "wml.xsd")))


def test_all_generated_wordprocessingml_parts_are_schema_valid(built_sample, schema):
    work, _, _ = built_sample
    errors = []
    with zipfile.ZipFile(work / "thesis.docx") as z:
        parts = [n for n in z.namelist() if n.startswith("word/") and n.endswith(".xml")]
        assert len(parts) >= 30  # document, styles, settings, footnotes, 14 headers, 14 footers
        for name in parts:
            root = strip_mc(etree.fromstring(z.read(name)))
            if not schema.validate(root):
                errors += [f"{name}:{e.line}: {e.message[:200]}" for e in list(schema.error_log)[:3]]
    assert errors == []
```

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest tests/test_build_markdown.py tests/test_selfcheck.py tests/test_xml_order.py tests/test_overwrite_guard.py tests/test_package_relations.py tests/test_schema_validation.py -q`
Expected: FAIL，`ModuleNotFoundError: No module named 'thesis_format.build.from_markdown'`

- [ ] **Step 3: 写实现**

把下面的文件原样写入：`src/thesis_format/build/selfcheck.py`、`src/thesis_format/build/from_markdown.py`。

**`src/thesis_format/build/selfcheck.py`**

```python
"""A minimal self-check of a generated file (the full ``check`` command comes later).

It reopens the file with python-docx and verifies the things whose absence would
make the output useless: styles, section count, page number formats, header text,
the PAGE and TOC fields and the update-fields flag. Fields and settings are read
from the XML by namespace, not by searching for text, so ordinary text such as
"PAGE" or "TOC \\o" cannot pass for a field.
"""
from __future__ import annotations

import zipfile
from dataclasses import dataclass
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from lxml import etree

from thesis_format.layout.sections import SectionPlan
from thesis_format.layout.styles import STYLE_IDS
from thesis_format.layout.toc import LIST_STYLE_KEY, list_instruction
from thesis_format.profile import Profile


@dataclass
class Field:
    instruction: str = ""
    separated: bool = False
    closed: bool = False


def read_fields(root: etree._Element) -> list[Field]:
    """Complex fields in document order: ``begin`` / ``instrText`` / ``separate`` / ``end``."""
    fields: list[Field] = []
    stack: list[Field] = []
    for node in root.iter(qn("w:fldChar"), qn("w:instrText")):
        if node.tag == qn("w:instrText"):
            if stack:
                stack[-1].instruction += node.text or ""
            continue
        kind = node.get(qn("w:fldCharType"))
        if kind == "begin":
            stack.append(Field())
            fields.append(stack[-1])
        elif kind == "separate" and stack:
            stack[-1].separated = True
        elif kind == "end" and stack:
            stack.pop().closed = True
    return fields


def _is_true(element: etree._Element | None) -> bool:
    """A boolean element: present without ``w:val`` means true."""
    if element is None:
        return False
    return element.get(qn("w:val"), "true").lower() in ("true", "1", "on")


def _complete(field: Field) -> bool:
    return field.separated and field.closed


def selfcheck(path: Path, profile: Profile, plans: list[SectionPlan],
              lists: tuple[str, ...] | list[str] = ()) -> list[str]:
    """Return a list of problems (empty when the file looks right).

    ``lists`` are the lists that were built; a figure or table list needs its own ``TOC \\t`` field.
    """
    problems: list[str] = []
    try:
        doc = Document(str(path))
    except Exception as exc:  # the file must at least open
        return [f"python-docx 无法重新打开生成的文件：{exc}"]

    # styles: every style present, key fonts and sizes as configured
    ids = {s.get(qn("w:styleId")) for s in doc.styles.element.findall(qn("w:style"))}
    for key, sid in STYLE_IDS.items():
        if sid not in ids:
            problems.append(f"缺少样式 {sid}（{key}）")
    for key, sid in (("heading_1", "Heading1"), ("body", "ThesisBody")):
        found = doc.styles.element.xpath(f'w:style[@w:styleId="{sid}"]')
        if not found:
            continue
        spec = profile.styles[key]
        cjk = profile.fonts.cjk_heading if spec.font == "heading" else profile.fonts.cjk_body
        fonts = found[0].find(qn("w:rPr")).find(qn("w:rFonts"))
        if fonts.get(qn("w:eastAsia")) != cjk:
            problems.append(f"样式 {sid} 的中文字体不是 {cjk}")
        if found[0].find(qn("w:rPr")).find(qn("w:sz")).get(qn("w:val")) != str(int(spec.size * 2)):
            problems.append(f"样式 {sid} 的字号不对")

    # sections: page number format, own header text, a complete PAGE field in the footer
    sections = doc.sections
    if len(sections) != len(plans):
        problems.append(f"节数是 {len(sections)}，应为 {len(plans)}")
    for n, (section, plan) in enumerate(zip(sections, plans), start=1):
        pg = section._sectPr.find(qn("w:pgNumType"))
        if pg is None or pg.get(qn("w:fmt")) != plan.num_fmt:
            problems.append(f"第 {n} 节的页码格式不是 {plan.num_fmt}")
        elif (pg.get(qn("w:start")) or None) != (str(plan.num_start) if plan.num_start else None):
            problems.append(f"第 {n} 节的页码起始值不对")
        if section.header.is_linked_to_previous:
            problems.append(f"第 {n} 节的页眉链接到了前一节")
        else:
            text = section.header.paragraphs[0].text
            expected = f"{profile.header.left_text}\t{plan.header_right}"
            if text != expected:
                problems.append(f"第 {n} 节的页眉是 {text!r}，应为 {expected!r}")
        if section.footer.is_linked_to_previous:
            problems.append(f"第 {n} 节的页脚链接到了前一节")
        page_fields = [f for f in read_fields(section.footer._element) if f.instruction.strip() == "PAGE"]
        if not any(_complete(f) for f in page_fields):
            problems.append(f"第 {n} 节的页脚没有完整的 PAGE 域（begin、separate、end）")

    with zipfile.ZipFile(path) as z:
        document_xml = etree.fromstring(z.read("word/document.xml"))
        settings_xml = etree.fromstring(z.read("word/settings.xml"))

    # fields in the body: all closed, the main TOC complete, the declaration TC entry present
    fields = read_fields(document_xml)
    if any(not f.closed for f in fields):
        problems.append("文档里有没有结束的域（缺少 end）")
    toc = [f for f in fields if f.instruction.strip().startswith("TOC \\o")]
    if not any(_complete(f) for f in toc):
        problems.append("文档里没有完整的目录域（TOC \\o，需要 begin、separate、end）")
    for key in (k for k in lists if k in LIST_STYLE_KEY):  # figures and tables have a TOC \\t field
        wanted = list_instruction(profile, key)
        if not any(f.instruction.strip() == wanted and _complete(f) for f in fields):
            problems.append(f"启用了「{profile.parts[key].title}」，但文档里没有完整的域 {wanted}")
    entry = profile.declaration_toc_entry
    if entry:
        if not any(f.instruction.strip().startswith(f'TC "{entry}"') and "\\l 1" in f.instruction for f in fields):
            problems.append(f"声明页缺少目录条目的 TC 域「{entry}」")
        if toc and not any("\\f" in f.instruction.split() for f in toc):
            problems.append("目录域没有 \\f 开关，收不到声明页的 TC 条目")

    # settings: no attached template (§7); updateFields must be switched on, not merely present
    if settings_xml.find(qn("w:attachedTemplate")) is not None:
        problems.append("settings.xml 里有 attachedTemplate")
    if profile.toc.update_fields_on_open and not _is_true(settings_xml.find(qn("w:updateFields"))):
        problems.append("settings.xml 里的 updateFields 没有打开")
    return problems
```

**`src/thesis_format/build/from_markdown.py`**

```python
"""Build a thesis .docx from a Markdown source and its structure.json."""
from __future__ import annotations

import dataclasses
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Optional

from docx.oxml.ns import qn
from lxml import etree

from thesis_format.analyze.markdown_analyzer import MdBlock, apply_structure, parse_markdown
from thesis_format.build.inline import InlineContext, render_inline
from thesis_format.build.numbering import Numbered, is_symbol_heading, number_blocks, split_appendix
from thesis_format.build.selfcheck import selfcheck
from thesis_format.errors import BuildError, refuse_overwrite
from thesis_format.layout.declaration import add_declaration
from thesis_format.layout.equations import add_equation
from thesis_format.layout.figures import add_caption, add_figure
from thesis_format.layout.footnotes import FootnoteCollector, attach_footnotes
from thesis_format.layout.package import new_document, save_document
from thesis_format.layout.references import add_reference
from thesis_format.layout.sections import SectionPlan, close_section
from thesis_format.layout.settings import apply_settings
from thesis_format.layout.styles import build_styles, style_id, text_style_id
from thesis_format.layout.tables import TableCell, add_three_line_table
from thesis_format.layout.toc import add_list, add_toc
from thesis_format.layout.xmlutil import append_to_body, el, new_paragraph, text_run
from thesis_format.profile import Profile
from thesis_format.report import BuildWarning
from thesis_format.structure import load_structure, resolve_source

_ABSTRACT_ROLES = ("abstract", "abstract_en", "keywords", "keywords_en")
_CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"


@dataclass
class BuildResult:
    path: Path
    warnings: list[BuildWarning]
    plans: list[SectionPlan]
    problems: list[str]  # failures of the minimal self-check
    lists: list[str] = field(default_factory=list)  # the figure/table/symbol lists that were built


@dataclass
class _Unit:
    key: str  # chapter | references | appendix | acknowledgement | symbols
    lead: MdBlock
    blocks: list[MdBlock] = field(default_factory=list)


def _group(blocks: list[MdBlock]) -> list[_Unit]:
    units: list[_Unit] = []
    i = 0
    while i < len(blocks):
        b = blocks[i]
        if is_symbol_heading(blocks, i):
            units.append(_Unit("symbols", b, [blocks[i + 1]]))
            i += 2
            continue
        key = {
            "heading_1": "chapter", "conclusion": "chapter", "references_heading": "references",
            "appendix_heading": "appendix", "acknowledgement": "acknowledgement",
        }.get(b.role)
        if key:
            units.append(_Unit(key, b))
        elif units:
            units[-1].blocks.append(b)
        else:
            raise BuildError(f"第 {b.index} 行的内容前面没有标题")
        i += 1
    return units


#: LaTeX commands that only decorate a symbol; they are not part of its sort key
_DECORATIONS = re.compile(
    r"\\(?:hat|widehat|bar|overline|underline|vec|tilde|widetilde|dot|ddot|breve|check|acute|grave"
    r"|mathbf|mathrm|mathit|mathsf|mathtt|mathcal|mathbb|mathfrak|boldsymbol|bm|text|operatorname)(?![A-Za-z])"
)


def _symbol_key(text: str) -> tuple[str, str]:
    """Sort key of a symbol such as ``$\\alpha$`` or ``$\\hat{I}$``: its letters and digits, ignoring case.

    ``\\hat{I}`` sorts as ``i`` and ``\\mathbf{x}`` as ``x``; ``\\alpha`` sorts as ``alpha``.
    """
    return re.sub(r"[^A-Za-z0-9]", "", _DECORATIONS.sub("", text)).lower(), text


class _Builder:
    def __init__(self, profile: Profile, numbered: Numbered, parsed_footnotes: dict[str, str],
                 source_name: str):
        self.profile = profile
        self.numbered = numbered
        self.doc = new_document()
        build_styles(self.doc, profile)
        self.warnings: list[BuildWarning] = []
        self.collector = FootnoteCollector()
        self.ctx = InlineContext(numbered.refs, parsed_footnotes, self.collector, self.warnings, source_name)
        self.last = ""  # kind of the previous block ("table", ...)
        self.ref_count = 0
        self.table_caption: Optional[MdBlock] = None

    # ----- small helpers -----------------------------------------------------
    def _scratch(self, tokens, line: int, *, citations: bool) -> list[etree._Element]:
        p = el("p")
        render_inline(p, tokens, self.ctx, line, citations=citations)
        return list(p)

    def _paragraph(self, style: str, nodes: list[etree._Element]) -> None:
        p = new_paragraph(style)
        for node in nodes:
            p.append(node)
        append_to_body(self.doc, p)

    def _text_paragraph(self, key: str, nodes: list[etree._Element], *, after_table: bool = False) -> None:
        """Body-like paragraph; one that holds an inline formula gets the "at least" line height."""
        math = any(n.tag == qn("m:oMath") for n in nodes)
        self._paragraph(text_style_id(key, after_table=after_table, math=math), nodes)

    def _title(self, text: str, key: str = "heading_1") -> None:
        self._paragraph(style_id(key), [text_run(text)])

    def _caption(self, key: str, label: str, tokens, line: int) -> None:
        """Label, separator and the caption's inline content (italics, formulas, citation marks)."""
        p = el("p")
        p.append(text_run(f"{label}{self.profile.numbering.caption_separator}"))
        render_inline(p, tokens, self.ctx, line, citations=True)
        add_caption(self.doc, key, list(p))

    # ----- parts -------------------------------------------------------------
    def abstract(self, key: str, blocks: list[MdBlock], keywords: MdBlock) -> None:
        self._title(self.profile.parts[key].title)
        for b in blocks:
            self._text_paragraph("body", self._scratch(b.tokens, b.index, citations=False))
        en = key == "abstract_en"
        labels = self.profile.labels
        sep = labels.keywords_en_sep if en else labels.keywords_sep
        label = labels.keywords_en if en else labels.keywords
        words = sep.join(t.content for t in keywords.tokens)
        self._paragraph(style_id("keywords"), [text_run(label, bold=True), text_run(words)])

    def heading(self, b: MdBlock) -> None:
        label = self.numbered.labels[b.index]
        sep = self.profile.numbering.heading_separator
        key = {"heading_1": "heading_1", "conclusion": "heading_1", "heading_2": "heading_2", "heading_3": "heading_3"}[b.role]
        if b.role == "conclusion":
            nodes = [text_run(f"{label}{sep}{self.profile.parts['conclusion'].title}")]
        else:
            nodes = [text_run(f"{label}{sep}")] + self._scratch(b.tokens, b.index, citations=False)
        self._paragraph(style_id(key), nodes)

    def chapter(self, unit: _Unit) -> None:
        self.heading(unit.lead)
        self.blocks(unit.blocks, appendix=False)

    def references(self, unit: _Unit) -> None:
        self._title(self.profile.parts["references"].title)
        for b in unit.blocks:
            if b.role != "reference_item":
                raise BuildError(f"第 {b.index} 行：参考文献下面只能放条目")
            self.ref_count += 1
            add_reference(self.doc, self.profile, self.ref_count, self._scratch(b.tokens, b.index, citations=False))

    def appendix(self, unit: _Unit) -> None:
        _, title = split_appendix(unit.lead.text)
        self._title(self.numbered.labels[unit.lead.index])
        if title:
            self._title(title, "appendix_title")
        self.blocks(unit.blocks, appendix=True)

    def acknowledgement(self, unit: _Unit) -> None:
        self._title(self.profile.parts["acknowledgement"].title)
        self.blocks(unit.blocks, appendix=False)

    def symbols(self, unit: _Unit) -> None:
        self._title(self.profile.parts["symbols"].title)
        table = unit.blocks[0]
        # rule 3.4: ordered by the English letters of the symbol; each row moves as a whole
        ordered = table.rows[:1] + sorted(table.rows[1:], key=lambda row: _symbol_key(row[0].text))
        self.table(dataclasses.replace(table, rows=ordered), symbols=True)

    # ----- blocks ------------------------------------------------------------
    def blocks(self, blocks: list[MdBlock], *, appendix: bool) -> None:
        self.last = ""  # a new section never inherits "the previous block was a table"
        for b in blocks:
            after_table = self.last == "table"
            kind = b.role
            if b.role in ("body", "list_item"):
                self.text_block(b, appendix, after_table)
            elif b.role in ("heading_2", "heading_3"):
                self.heading(b)
            elif b.role == "figure":
                add_figure(self.doc, self.profile, b.src, b.caption)
                self._caption("figure_caption", self.numbered.labels[b.index], b.tokens, b.index)
            elif b.role == "table_caption":
                self.table_caption = b
                continue  # emitted together with its table
            elif b.role == "table":
                self.table(b, symbols=False)
                kind = "table"
            elif b.role == "equation":
                add_equation(self.doc, self.profile, b.latex, self.numbered.labels.get(b.index),
                             location=self.ctx.where(b.index), warnings=self.warnings)
            else:
                raise BuildError(f"第 {b.index} 行：{b.role} 不能出现在这个位置")
            self.last = kind

    def text_block(self, b: MdBlock, appendix: bool, after_table: bool) -> None:
        key = "appendix_body" if appendix else "body"
        nodes: list[etree._Element] = []
        if b.role == "list_item":
            nodes.append(text_run(self.list_marker(b.level, b.number)))
        nodes += self._scratch(b.tokens, b.index, citations=True)
        self._text_paragraph(key, nodes, after_table=after_table)

    @staticmethod
    def list_marker(depth: int, number: int) -> str:
        if depth == 0:
            return f"({number})"
        if depth == 1:
            return f"{number})"
        return _CIRCLED[number - 1] if 1 <= number <= len(_CIRCLED) else f"({number})"

    def table(self, b: MdBlock, *, symbols: bool) -> None:
        if not symbols:
            caption = self.table_caption
            self.table_caption = None
            if caption is None:
                raise BuildError(f"第 {b.index} 行：表格缺少表题（table_caption）")
            self._caption("table_caption", self.numbered.labels[caption.index], caption.tokens, caption.index)
        rows = []
        for row in b.rows:
            cells = []
            for cell in row:
                nodes = [] if cell.vmerge == "continue" else self._scratch(cell.tokens, b.index, citations=True)
                cells.append(TableCell(nodes, cell.colspan, cell.vmerge))
            rows.append(cells)
        widths = [w.twips() for w in self.profile.table.symbol_widths] if symbols else None
        add_three_line_table(self.doc, self.profile, rows, b.header_rows, widths)


@dataclass
class _Part:
    group: str  # "front" (roman page numbers) | "body" (arabic page numbers)
    header: str
    emit: Callable[[], None]


def _plan_parts(profile: Profile, builder: _Builder, front: dict[str, list[MdBlock]],
                units: list[_Unit], lists: list[str]) -> list[_Part]:
    parts: list[_Part] = []
    by_key: dict[str, list[_Unit]] = {}
    for u in units:
        by_key.setdefault(u.key, []).append(u)

    for key in profile.front_order:
        header = profile.part_header(key)
        if key in ("abstract", "abstract_en"):
            kw_role = "keywords" if key == "abstract" else "keywords_en"
            if not front.get(key) or not front.get(kw_role):
                raise BuildError(f"缺少 {key} 或 {kw_role}")
            parts.append(_Part("front", header, lambda k=key, r=kw_role: builder.abstract(k, front[k], front[r][0])))
        elif key == "toc":
            parts.append(_Part("front", header, lambda: add_toc(builder.doc, profile)))
        elif key in ("figures", "tables") and key in lists:
            parts.append(_Part("front", header, lambda k=key: add_list(builder.doc, profile, k)))
        elif key == "symbols" and "symbols" in lists:
            if "symbols" not in by_key:
                raise BuildError("要生成主要符号说明表，Markdown 里需要「# 主要符号说明」和一张表格")
            parts.append(_Part("front", header, lambda u=by_key["symbols"][0]: builder.symbols(u)))

    for u in by_key.get("chapter", []):
        header = profile.part_header("conclusion") if u.lead.role == "conclusion" else u.lead.text
        parts.append(_Part("body", header, lambda u=u: builder.chapter(u)))

    for key in profile.back_order:
        if key == "references":
            for u in by_key.get("references", []):
                parts.append(_Part("body", profile.part_header("references"), lambda u=u: builder.references(u)))
        elif key == "appendix":
            for u in by_key.get("appendix", []):
                _, title = split_appendix(u.lead.text)
                header = title or builder.numbered.labels[u.lead.index]
                parts.append(_Part("body", header, lambda u=u: builder.appendix(u)))
        elif key == "acknowledgement":
            for u in by_key.get("acknowledgement", []):
                parts.append(_Part("body", profile.part_header("acknowledgement"), lambda u=u: builder.acknowledgement(u)))
        elif key == "declaration":
            parts.append(_Part("body", profile.part_header("declaration"), lambda: add_declaration(builder.doc, profile)))
    return parts


def build_from_markdown(structure_path: Path, profile: Profile, output: Path,
                        lists: list[str] | None = None) -> BuildResult:
    refuse_overwrite(output, structure_path)
    structure = load_structure(structure_path)
    source = resolve_source(structure, structure_path)
    refuse_overwrite(output, source)
    parsed = parse_markdown(source)
    blocks = apply_structure(parsed, structure)
    lists = list(structure.options.lists if lists is None else lists)
    bad = [x for x in lists if x not in ("figures", "tables", "symbols")]
    if bad:
        raise BuildError(f"lists 只能取 figures、tables、symbols，收到 {bad}")

    front: dict[str, list[MdBlock]] = {}
    for b in blocks:
        if b.role in _ABSTRACT_ROLES:
            front.setdefault(b.role, []).append(b)
    body_blocks = [b for b in blocks if b.role not in _ABSTRACT_ROLES]
    units = _group(body_blocks)
    numbered = number_blocks(body_blocks, profile)

    builder = _Builder(profile, numbered, parsed.footnotes, source.name)
    if "symbols" not in lists and any(u.key == "symbols" for u in units):
        builder.warnings.append(BuildWarning("lists", "文中有主要符号说明表，但没有选择 symbols，已省略"))
    parts = _plan_parts(profile, builder, front, units, lists)

    plans: list[SectionPlan] = []
    previous_group = None
    for n, part in enumerate(parts):
        part.emit()
        fmt = profile.page_numbers.front_format if part.group == "front" else profile.page_numbers.body_format
        plan = SectionPlan(part.group, part.header, fmt, 1 if part.group != previous_group else None)
        previous_group = part.group
        close_section(builder.doc, plan, profile, last=n == len(parts) - 1, warnings=builder.warnings)
        plans.append(plan)

    attach_footnotes(builder.doc, builder.collector)
    apply_settings(builder.doc, profile, footnotes=bool(builder.collector))
    output.parent.mkdir(parents=True, exist_ok=True)
    save_document(builder.doc, output)
    # a requested symbols list without its table has already stopped the build in _plan_parts
    problems = selfcheck(output, profile, plans, lists)
    return BuildResult(output, builder.warnings, plans, problems, lists)
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/test_build_markdown.py tests/test_selfcheck.py tests/test_xml_order.py tests/test_overwrite_guard.py tests/test_package_relations.py tests/test_schema_validation.py -q`
Expected: `54 passed, 1 skipped`

其中 `tests/test_schema_validation.py` 在没有 `OOXML_XSD_DIR` 时是跳过的（`1 skipped`）。有 XSD 的话再跑一次，这一次应该真的校验：

Run: `OOXML_XSD_DIR=<放着 wml.xsd 的目录> uv run pytest tests/test_schema_validation.py -q`
Expected: `1 passed`

再跑一遍全量测试，确认没有破坏前面的任务：

Run: `uv run pytest -q`
Expected: 全部通过，没有 `failed` 和 `error`（没有设置 `OOXML_XSD_DIR` 时有 1 个 `skipped`）

- [ ] **Step 5: 提交**


```bash
git add src/thesis_format/build tests/test_build_markdown.py tests/test_selfcheck.py tests/test_xml_order.py tests/test_overwrite_guard.py tests/test_package_relations.py tests/test_schema_validation.py
git commit -m "feat(build): build a thesis docx from Markdown with a minimal self-check" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```


### Task 14: 命令行：build 子命令

给 `cli.py` 加上 `build` 子命令（整个替换文件）。`--school` 可以是学校名（`bigc`）或 `profile.yaml` 的路径；`--lists figures,tables,symbols` 覆盖 `structure.json` 里的清单选项，`--lists ""` 表示一个清单都不要。

输出：「已生成 …：N 节」；警告打印到标准错误（LaTeX 转不了的公式会在这里列出位置）；自检不通过返回退出码 1。

**Files:**
- Modify: `src/thesis_format/cli.py`（整个替换）
- Test: `tests/test_cli_build.py`

- [ ] **Step 1: 写失败的测试**

把下面的文件原样写入：`tests/test_cli_build.py`。

**`tests/test_cli_build.py`**

```python
import shutil

from docx import Document

from thesis_format.cli import main


def test_analyze_then_build(root, tmp_path, capsys, make_figures):
    shutil.copy(root / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    assert main(["analyze", str(tmp_path / "thesis.md"), "-o", str(tmp_path / "structure.json")]) == 0
    code = main(["build", str(tmp_path / "structure.json"), "--school", "bigc", "-o", str(tmp_path / "论文_排版.docx")])
    out = capsys.readouterr()
    assert code == 0, out.err
    assert "已生成" in out.out and "14 节" in out.out and "自检通过" in out.out
    assert len(Document(str(tmp_path / "论文_排版.docx")).sections) == 14


def test_build_lists_option(root, tmp_path, capsys, make_figures):
    shutil.copy(root / "examples/bigc-sample/thesis.md", tmp_path / "thesis.md")
    make_figures(tmp_path / "figures")
    main(["analyze", str(tmp_path / "thesis.md"), "-o", str(tmp_path / "s.json")])
    assert main(["build", str(tmp_path / "s.json"), "--school", "bigc", "-o", str(tmp_path / "o.docx"), "--lists", ""]) == 0
    assert len(Document(str(tmp_path / "o.docx")).sections) == 11  # no figure/table/symbol list


def test_build_errors_are_reported(tmp_path, capsys):
    (tmp_path / "s.json").write_text("{}", encoding="utf-8")
    assert main(["build", str(tmp_path / "s.json"), "--school", "bigc", "-o", str(tmp_path / "o.docx")]) == 1
    assert "错误：" in capsys.readouterr().err
    assert main(["build", str(tmp_path / "s.json"), "--school", "nope", "-o", str(tmp_path / "o.docx")]) == 1


def test_build_refuses_to_overwrite_the_structure_file(md_file, tmp_path, capsys):
    path = md_file("# 引言\n\n正文。\n")
    assert main(["analyze", str(path), "-o", str(tmp_path / "s.json")]) == 0
    before = (tmp_path / "s.json").read_bytes()
    assert main(["build", str(tmp_path / "s.json"), "--school", "bigc", "-o", str(tmp_path / "s.json")]) == 1
    assert "覆盖原文件" in capsys.readouterr().err
    assert (tmp_path / "s.json").read_bytes() == before
```

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest tests/test_cli_build.py tests/test_cli_analyze.py -q`
Expected: FAIL，`argparse.ArgumentError: argument command: invalid choice: 'build' (choose from analyze)`

- [ ] **Step 3: 写实现**

把下面的文件原样写入：`src/thesis_format/cli.py`。

**`src/thesis_format/cli.py`**

```python
"""Command line entry point for thesis-format."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from thesis_format import __version__
from thesis_format.analyze.markdown_analyzer import analyze_markdown
from thesis_format.build.from_markdown import build_from_markdown
from thesis_format.errors import BuildError, MarkdownError
from thesis_format.profile import ProfileError, load_profile
from thesis_format.structure import StructureError


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="thesis-format",
        description="Format Chinese degree theses in Word (docx).",
    )
    parser.add_argument(
        "--version", action="version", version=f"%(prog)s {__version__}"
    )
    sub = parser.add_subparsers(dest="command")

    analyze = sub.add_parser("analyze", help="识别每一块是什么角色，输出 structure.json")
    analyze.add_argument("input", help="Markdown 文件")
    analyze.add_argument("-o", "--output", required=True, help="structure.json 的输出路径")

    build = sub.add_parser("build", help="按 structure.json 和学校配置生成 .docx")
    build.add_argument("structure", help="analyze 输出的 structure.json")
    build.add_argument("--school", required=True, help="学校名（如 bigc）或 profile.yaml 的路径")
    build.add_argument("-o", "--output", required=True, help="输出的 .docx")
    build.add_argument("--lists", help="覆盖 structure.json 里的清单选项，逗号分隔：figures,tables,symbols")
    return parser


def _analyze(args) -> int:
    source = Path(args.input)
    if source.suffix.lower() in (".md", ".markdown"):
        structure = analyze_markdown(source, Path(args.output))
    elif source.suffix.lower() == ".docx":
        print("错误：Word 初稿的识别还没有实现，目前 analyze 只支持 Markdown。", file=sys.stderr)
        return 2
    else:
        print(f"错误：不支持的输入类型 {source.suffix}，目前只支持 .md", file=sys.stderr)
        return 2
    print(f"已写入 {args.output}：{len(structure.blocks)} 个块，清单：{', '.join(structure.options.lists) or '无'}")
    review = structure.needs_review()
    if review:
        print(f"有 {len(review)} 个块置信度低于 0.8，请逐个确认：")
        for block in review:
            print(f"  第 {block.index} 行 {block.role}：{block.text}")
    return 0


def _build(args) -> int:
    profile = load_profile(args.school)
    lists = None
    if args.lists is not None:
        lists = [x.strip() for x in args.lists.split(",") if x.strip()]
    result = build_from_markdown(Path(args.structure), profile, Path(args.output), lists)
    print(f"已生成 {result.path}：{len(result.plans)} 节")
    for warning in result.warnings:
        print(f"警告 {warning}", file=sys.stderr)
    if result.problems:
        for problem in result.problems:
            print(f"自检未通过：{problem}", file=sys.stderr)
        return 1
    print("自检通过。请在 WPS 或 Word 里打开，更新全部域（目录、图表清单的页码），再核对格式。")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    if args.command is None:
        parser.print_help()
        return 0
    try:
        return {"analyze": _analyze, "build": _build}[args.command](args)
    except (MarkdownError, StructureError, ProfileError, BuildError, OSError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/test_cli_build.py tests/test_cli_analyze.py -q`
Expected: `11 passed`

再跑一遍全量测试，确认没有破坏前面的任务：

Run: `uv run pytest -q`
Expected: 全部通过，没有 `failed` 和 `error`（没有设置 `OOXML_XSD_DIR` 时有 1 个 `skipped`）

- [ ] **Step 5: 提交**


```bash
git add src/thesis_format/cli.py tests/test_cli_build.py
git commit -m "feat(cli): add the build command" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```


### Task 15: 和真实的 P1 联调：用命令行构建含公式的小文档，解包核对

前面的测试里，公式转换走的就是仓库里真实的 P1 `latex_to_omml`（只有故障注入的测试用 `fake_unsupported_math` 把它换成会抛 `UnsupportedMath` 的替身）。但没有一个测试把真实公式从命令行走到 docx、再解开 XML 看内容对不对。这个任务补上。

小 Markdown 里有：行内求和 `$\sum_{i=1}^{n} x_i$`、行间分式 `$$\frac{a}{b}$$`、行间求和、一个 P1 明确不支持的 `\binom`（行内、行间各一次）、一个写坏的 `\sqrt[3{x}`。测试通过 `main(["analyze", …])` 和 `main(["build", …])` 构建，再解包 `document.xml` 核对：

- 行内求和：上下限在符号侧边（`limLoc=subSup`），下限是 `i=1`，上限是 `n`，被加项是 `x_i`；段落用「最小值 20 磅」的样式。
- 行间分式：分子 `a`、分母 `b`，夹在两个制表符之间，后面是编号「（1-1）」。
- 行间求和：上下限在符号正上方、正下方（`limLoc=undOvr`）。
- 不支持的命令：红色原文 `$\binom{n}{k}$`（行内）、`$$\binom{n}{k}$$`（行间）出现在公式本来的位置，前后文字和制表符的顺序不变，行间的编号还在。
- 写坏的 `\sqrt[3{x}`：构建不崩，同样保留原文标红。
- 命令行的警告（标准错误）列出三处，行号对得上；退出码是 0，自检通过；失败的公式没有被挪进超宽公式的表格。

这个测试不依赖替身。如果它失败，说明 P2 和 P1 的接口对不上（P1 的计划还在修订，接口 `latex_to_omml(latex, display=True)`、`UnsupportedMath(node, latex, detail)` 说好不变）。先看是哪一边变了，不要改测试去迁就。

**Files:**
- Test: `tests/test_real_math_integration.py`

- [ ] **Step 1: 写测试**

把下面的文件原样写入：`tests/test_real_math_integration.py`。

**`tests/test_real_math_integration.py`**

```python
"""P1's real latex_to_omml, through the command line, unpacked and inspected.

Nothing is faked here: the formulas below go through ``latex2mathml`` and P1's
mapping. (Fault injection with a fake converter lives in the other tests.)
"""
import zipfile

import pytest
from lxml import etree

from thesis_format.cli import main

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS = {"w": W, "m": M}

FRONT = """---
abstract: 摘要内容。
keywords: 甲；乙
abstract_en: Abstract text.
keywords_en: a; b
---
"""

BODY = r"""# 引言

先看行内求和 $\sum_{i=1}^{n} x_i$ 的结果，再看不支持的 $\binom{n}{k}$ 写法。

$$ \frac{a}{b} $$ {#eq:frac}

$$ \sum_{i=1}^{n} x_i $$ {#eq:sum}

$$ \binom{n}{k} $$ {#eq:bad}

$$ \sqrt[3{x} $$ {#eq:broken}

结束。
"""


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    work = tmp_path_factory.mktemp("real_math")
    (work / "t.md").write_text(FRONT + "\n" + BODY, encoding="utf-8")
    return work


def run_cli(work, capsys):
    assert main(["analyze", str(work / "t.md"), "-o", str(work / "s.json")]) == 0
    code = main(["build", str(work / "s.json"), "--school", "bigc", "-o", str(work / "o.docx")])
    out = capsys.readouterr()
    with zipfile.ZipFile(work / "o.docx") as z:
        root = etree.fromstring(z.read("word/document.xml"))
    return code, out, root


def text(element):
    return "".join(element.xpath(".//m:t/text() | .//w:t/text()", namespaces=NS))


def line_of(work, needle):
    return next(i for i, line in enumerate((work / "t.md").read_text(encoding="utf-8").split("\n"), 1) if needle in line)


def test_real_formulas_through_the_cli(built, capsys):
    code, out, root = run_cli(built, capsys)
    assert code == 0, out.err
    paragraphs = root.findall(f".//{{{W}}}p")

    # inline sum: limits beside the symbol, i=1 below, n above, x_i as the operand
    inline = next(p for p in paragraphs if p.xpath("w:r/w:t[contains(., '先看行内求和')]", namespaces=NS))
    nary = inline.xpath("m:oMath/m:nary", namespaces=NS)
    assert len(nary) == 1
    assert nary[0].xpath("string(m:naryPr/m:limLoc/@m:val)", namespaces=NS) == "subSup"
    assert text(nary[0].find(f"{{{M}}}sub")) == "i=1"
    assert text(nary[0].find(f"{{{M}}}sup")) == "n"
    assert text(nary[0].find(f"{{{M}}}e")) == "xi"
    assert inline.xpath("string(w:pPr/w:pStyle/@w:val)", namespaces=NS) == "ThesisBodyMath"

    # inline unsupported command: red source text, between the surrounding text, in order
    runs = [c for c in inline if c.tag in (f"{{{W}}}r", f"{{{M}}}oMath")]
    kinds = [("math" if r.tag.endswith("oMath") else text(r)) for r in runs]
    assert kinds == ["先看行内求和 ", "math", " 的结果，再看不支持的 ", r"$\binom{n}{k}$", " 写法。"]
    assert runs[3].xpath("string(w:rPr/w:color/@w:val)", namespaces=NS) == "FF0000"

    # display fraction: numerator a over denominator b, between the two tabs, then the number
    equations = [p for p in paragraphs if p.xpath("string(w:pPr/w:pStyle/@w:val)", namespaces=NS) == "ThesisEquation"]
    assert len(equations) == 4
    frac, summation, binom, broken = equations
    f = frac.xpath("m:oMath/m:f", namespaces=NS)[0]
    assert (text(f.find(f"{{{M}}}num")), text(f.find(f"{{{M}}}den"))) == ("a", "b")
    assert [c.tag.split("}")[1] for c in frac if not c.tag.endswith("pPr")] == ["r", "oMath", "r", "r"]
    assert text(frac.findall(f"{{{W}}}r")[-1]) == "（1-1）"

    # display sum: limits above and below
    assert summation.xpath("string(m:oMath/m:nary/m:naryPr/m:limLoc/@m:val)", namespaces=NS) == "undOvr"

    # display unsupported command and a malformed one: red source in the formula slot, number kept
    for paragraph, source, number in ((binom, r"$$\binom{n}{k}$$", "（1-3）"), (broken, r"$$\sqrt[3{x}$$", "（1-4）")):
        parts = [c for c in paragraph if not c.tag.endswith("pPr")]
        assert [("tab" if p.find(f"{{{W}}}tab") is not None else text(p)) for p in parts] == ["tab", source, "tab", number]
        assert parts[1].xpath("string(w:rPr/w:color/@w:val)", namespaces=NS) == "FF0000"
    assert not root.findall(f".//{{{W}}}tbl")  # failed formulas are not moved into the wide-formula table


def test_warnings_name_the_lines(built, capsys):
    code, out, _ = run_cli(built, capsys)
    assert code == 0
    warned = [line for line in out.err.splitlines() if line.startswith("警告 [math]")]
    assert len(warned) == 3
    assert f"t.md:{line_of(built, '先看行内求和')}" in warned[0] and r"\binom{n}{k}" in warned[0]
    assert f"t.md:{line_of(built, '{#eq:bad}')}" in warned[1]
    assert f"t.md:{line_of(built, '{#eq:broken}')}" in warned[2]
    assert "自检通过" in out.out
```

- [ ] **Step 2: 运行测试，确认通过**

Run: `uv run pytest tests/test_real_math_integration.py -q`
Expected: `2 passed`

再跑一遍全量测试，确认没有破坏前面的任务：

Run: `uv run pytest -q`
Expected: 全部通过，没有 `failed` 和 `error`（没有设置 `OOXML_XSD_DIR` 时有 1 个 `skipped`）

- [ ] **Step 3: 提交**


```bash
git add tests/test_real_math_integration.py
git commit -m "test: check real P1 formulas end to end through the command line" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```


### Task 16: 长目录样例，跑通示例论文，生成待检查的 docx

两件事：

1. 人工检查点要看「目录超过两页时，更新、保存、重新打开以后节数、下一节的页眉和页码续号是否还对」，所以需要一份目录很长的样例。`make_long_toc.py` 用标准库生成：8 章，每章 4 节，每节 2 个小节，共 104 个标题，目录约 110 条，按每页约 34 条算要三页。
2. 用命令行把示例论文和长目录样例真的走一遍，得到交给用户检查的两个 docx。输出目录已被 `.gitignore` 忽略。

**Files:**
- Create: `examples/bigc-sample/make_long_toc.py`
- Test: `tests/test_long_toc.py`

- [ ] **Step 1: 写失败的测试**

把下面的文件原样写入：`tests/test_long_toc.py`。

**`tests/test_long_toc.py`**

```python
import importlib.util

from docx import Document

from thesis_format.cli import main


def load(root):
    spec = importlib.util.spec_from_file_location("make_long_toc", root / "examples/bigc-sample/make_long_toc.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_long_toc_sample_builds_and_has_many_toc_entries(root, tmp_path, capsys):
    md = tmp_path / "long-toc.md"
    md.write_text(load(root).make(), encoding="utf-8")
    assert main(["analyze", str(md), "-o", str(tmp_path / "s.json")]) == 0
    assert main(["build", str(tmp_path / "s.json"), "--school", "bigc", "-o", str(tmp_path / "o.docx")]) == 0
    assert "自检通过" in capsys.readouterr().out
    doc = Document(str(tmp_path / "o.docx"))
    headings = [p for p in doc.paragraphs if p.style.style_id in ("Heading1", "Heading2", "Heading3")]
    # 8 + 32 + 64 numbered headings, plus abstract, ABSTRACT, two lists, references, acknowledgement
    assert len(headings) == 104 + 6
    # at 20 pt per entry about 34 fit on a page: the TOC runs over three pages
    assert len(headings) / 34 > 2
    assert len(doc.sections) == 2 + 1 + 2 + 8 + 2 + 1  # abstracts, TOC, two lists, chapters, refs+ack, declaration
```

- [ ] **Step 2: 运行测试，确认失败**

Run: `uv run pytest tests/test_long_toc.py -q`
Expected: FAIL，`FileNotFoundError: [Errno 2] No such file or directory: 'examples/bigc-sample/make_long_toc.py'`

- [ ] **Step 3: 写实现**

把下面的文件原样写入：`examples/bigc-sample/make_long_toc.py`。

**`examples/bigc-sample/make_long_toc.py`**

```python
"""Write a thesis whose table of contents needs more than two pages (for the manual check).

Usage: python make_long_toc.py [output.md]   (default: ./long-toc.md)
8 chapters x 4 sections x 2 subsections = 104 headings, so the TOC has about 110 entries.
"""
import sys
from pathlib import Path

FRONT = """---
abstract: 这是一份只用来检查长目录的样例论文。
keywords: 目录；分页
abstract_en: A sample thesis that only exists to check a multi-page table of contents.
keywords_en: contents; pagination
lists: [figures, tables]
---
"""


def make(chapters: int = 8, sections: int = 4, subsections: int = 2) -> str:
    out = [FRONT]
    for c in range(1, chapters + 1):
        out.append(f"\n# 长目录样例的第{c}部分\n\n本章用来占位。\n")
        for s in range(1, sections + 1):
            out.append(f"\n## 第{c}部分的第{s}节\n\n节的正文。\n")
            for t in range(1, subsections + 1):
                out.append(f"\n### 第{c}部分第{s}节的第{t}小节\n\n小节的正文。\n")
    out.append("\n# 参考文献\n\n[1] 张三. 长目录样例[J]. 样例学报, 2026, 1(1): 1-2.\n\n# 致谢\n\n感谢。\n")
    return "".join(out)


if __name__ == "__main__":
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("long-toc.md")
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(make(), encoding="utf-8")
```

- [ ] **Step 4: 运行测试，确认通过**

Run: `uv run pytest tests/test_long_toc.py -q`
Expected: `1 passed`

再跑一遍全量测试，确认没有破坏前面的任务：

Run: `uv run pytest -q`
Expected: 全部通过，没有 `failed` 和 `error`（没有设置 `OOXML_XSD_DIR` 时有 1 个 `skipped`）

- [ ] **Step 5: 用命令行走一遍**


```bash
uv run python examples/bigc-sample/make_images.py examples/bigc-sample/figures
uv run thesis-format analyze examples/bigc-sample/thesis.md -o examples/bigc-sample/out/structure.json
uv run thesis-format build examples/bigc-sample/out/structure.json --school bigc -o examples/bigc-sample/out/thesis.docx
uv run python examples/bigc-sample/make_long_toc.py examples/bigc-sample/out/long-toc.md
uv run thesis-format analyze examples/bigc-sample/out/long-toc.md -o examples/bigc-sample/out/long-toc.json
uv run thesis-format build examples/bigc-sample/out/long-toc.json --school bigc -o examples/bigc-sample/out/long-toc.docx
```

预期输出（块数和节数只取决于样例，不取决于 P1）：

```
已写入 examples/bigc-sample/out/structure.json：67 个块，清单：figures, tables, symbols
已生成 examples/bigc-sample/out/thesis.docx：14 节
自检通过。请在 WPS 或 Word 里打开，更新全部域（目录、图表清单的页码），再核对格式。
已写入 examples/bigc-sample/out/long-toc.json：216 个块，清单：figures, tables
已生成 examples/bigc-sample/out/long-toc.docx：16 节
自检通过。请在 WPS 或 Word 里打开，更新全部域（目录、图表清单的页码），再核对格式。
```

每次 build 的最后一行都是「自检通过」。如果打印了「警告 [math] …」，说明示例论文里有公式 P1 转不了，处理办法见 Task 13。如果打印了「自检未通过」，不要继续，先查原因。

- [ ] **Step 6: 确认命令行入口可用，工作区干净**


```bash
uv run thesis-format --version
git status --short
```

Expected: 先打印 `thesis-format 0.1.0`；`git status --short` 在提交之前只列出本任务的两个新文件，提交之后没有输出（`figures/` 和 `out/` 被 `.gitignore` 忽略）。

- [ ] **Step 7: 提交**


```bash
git add examples/bigc-sample/make_long_toc.py tests/test_long_toc.py
git commit -m "test: add a long-TOC sample generator for the manual check" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

- [ ] **Step 8: 把 `examples/bigc-sample/out/thesis.docx` 和 `long-toc.docx` 交给 Task 17**



### Task 17: 人工检查点：请用户在 WPS（和 Word）里核对示例论文

**这个任务不写代码。** 前面的测试只能证明文件结构对、参数写对了，不能证明页面上看起来对。下面是要请用户做的事，和一份逐项清单。

**Files:**
- 要核对的文件：`examples/bigc-sample/out/thesis.docx` 和 `examples/bigc-sample/out/long-toc.docx`（Task 16 生成）
- 参照：设计文档 §3.2、§3.3

- [ ] **Step 1: 把文件交给用户，说明怎么做**

请用户在 WPS 里：

1. 打开 `examples/bigc-sample/out/thesis.docx`。如果弹出「更新域」的提示，选「是」。
2. 更新全部域：Ctrl+A 全选，按 F9（或右键 → 更新域）。目录和图清单、表清单会弹出「更新页码」还是「更新整个目录」的选项，选「更新整个目录」。**目录要这样更新两次**（项 29 要比较两次的结果）。
3. 回到文档开头，依次翻页，逐项核对下面的清单。有 Word 的话，同样的步骤在 Word 里再做一遍，两边结果分别记；没有 Word 就只记 WPS。
4. 对每一项回报「对」或「不对」；不对的，截图并说明在哪一页。

**不要手改文档里的格式来「修好」它。** 不对的项记下来，回到代码或配置里改，改完重新生成再看。

- [ ] **Step 2: 逐项核对（§3.2 的参数）**

示例论文一共 14 节。下面「预期」一栏是按配置推出来的，不是渲染出来的。

| # | 项目 | 怎么看 | 预期 |
|---|---|---|---|
| 1 | 页面 | 页面设置对话框 | A4 纵向；上 30 mm，下 25 mm，左右 25 mm，装订线 10 mm 在左侧；页眉 16 mm，页脚 15 mm |
| 2 | 页眉内容 | 翻到每一节第一页 | 左边「北京印刷学院硕士学位论文」，右边按节为：摘要、ABSTRACT、目录、图清单、表清单、主要符号说明、引言、方法设计、实验与分析、结论、参考文献、网络结构参数、致谢、独创性声明和学位论文授权使用声明。从摘要页到声明页每页都有 |
| 3 | 页眉版式 | 放大看 | 五号宋体；右边文字右端对齐版心右边界（和正文右边界对齐），没有跑偏到页面中间；页眉下面有一条细线（0.5 磅），线是通栏的 |
| 4 | 页码 | 看页脚 | 摘要页是 I，ABSTRACT 是 II，目录 III，之后罗马数字连续；第 1 章（引言）第一页是 1，之后阿拉伯数字连续一直到声明页；居中，小五号 Times New Roman |
| 5 | 摘要、ABSTRACT | 看这两页 | 标题三号黑体（ABSTRACT 为三号 Times New Roman）居中；正文小四，行距 20 磅，首行缩进 2 字符，两端对齐；「关键词：」「KEYWORDS：」加粗，关键词用分号分隔 |
| 6 | 目录页 | 更新域之后看 | 标题「目录」三号黑体居中，且「目录」本身不在目录里；条目依次为：摘要、ABSTRACT、图清单、表清单、主要符号说明、第1章 到第4章（含二级、三级标题）、参考文献、附录A、致谢、独创性声明和学位论文授权使用声明（只有一项）；一级不缩进，二级左缩进 2 字符，三级 4 字符；页码右对齐，前导符是点线；条目小四，段前 6 磅。声明那一项的名字见项 29 |
| 7 | 目录条目的样式 | 点一个条目看样式栏 | 一级条目是「目录 1」，二级「目录 2」，三级「目录 3」 |
| 8 | 图清单、表清单 | 更新域之后看 | 图清单有 2 条（图1-1、图3-1），表清单有 3 条（表3-1、表3-2、表A-1），带页码；**条目套用的样式是「目录 1」**（研究结论第 2 条的实测项）。如果清单是空的，Alt+F9 看域代码，把逗号换成分号再更新，记录结果 |
| 9 | 主要符号说明 | 看这一页 | 标题三号黑体居中；一张三线表（符号、含义、单位），五号字；用罗马数字页码 |
| 10 | 一级标题 | 看每章第一页 | 「第1章  引言」三号黑体居中，编号和标题之间两个空格；每章从新的一页开始 |
| 11 | 二、三级标题 | 看 1.1、1.2.1 | 二级小三黑体，三级四号黑体，都左对齐，编号和标题之间两个空格 |
| 12 | 正文 | 看任一页 | 小四宋体，行距 20 磅，首行缩进 2 字符，两端对齐；段内序号 (1)、(2)… 出现在 1.2 节 |
| 13 | 图 | 图1-1、图3-1 | 图居中，图题在图下面，「图1-1 整体技术路线」，图号和图题之间一个空格，五号宋体居中；图和图题不分在两页；图上方、图题下方各空出约一行；图3-1 的原图比版心宽，应该被缩到版心宽度以内 |
| 14 | 表 | 表3-1、表3-2、表A-1 | 三线表：顶线和底线 1.5 磅，表头线 0.75 磅，没有竖线、没有左右边线；表题在表上面，五号宋体居中；表上方、表下方各空出约一行；表3-2 的两行表头：「方法」「耗时/ms」纵向合并，「准确率/%」横向跨两列，表头线在第二行表头下面 |
| 15 | 跨页重复表头 | 需要一张长表 | 示例里的表都很短，看不到。要验证的话：在 WPS 里把表3-1 复制若干行直到跨页，看第二页顶部有没有重复表头。（这一项用 `tblHeader` 实现，只能这样验证。）此外，「表1-1（续表）」本来就要用户手动加，程序不做 |
| 16 | 公式 | 式（2-1）、（2-2）、（2-3） | 单独成行居中；编号写成全角括号「（2-1）」，右端对齐版心右边界，公式和编号之间没有点线；公式没有被截断（分式、求和完整显示）；式（2-3）里的求和上下限在符号上下还是右侧（P1 按行间公式生成上下限，进了带制表位的段落后可能被压到侧边，两种都能接受，但要记下来）。**式（2-2）是超宽公式，应该用无边框三列表格排版，公式在中间一列，编号在右列，不会被挤到下一行。** 如果它没有走表格，或者普通公式（2-1）也被误判成宽公式，把现象告诉我，调 `equation.est_char_width` |
| 17 | 公式字体 | 点一个公式 | Cambria Math |
| 18 | 引用角标 | 1.1 节、2.1 节、3.1 节、表3-2 | `[1]`、`[2,3]`、`[4-6]` 是上标，跟随正文小四；标题里没有引用；表3-2 里「文献[12]方法」的 `[12]` **不是**上标，和正文同字号（句子成分，GB/T 7714 的标注规则）。示例论文里别的「文献[n]」写法同理 |
| 19 | 脚注 | 2.2.1 节 | 页面底部有脚注，编号是上标，脚注文字小五宋体 |
| 20 | 参考文献 | 参考文献一页 | 从新的一页开始；标题三号黑体居中；条目五号，行距 16 磅；`[1]`～`[9]` 的悬挂缩进 0.64 cm，`[10]`～`[12]` 为 0.74 cm；编号后面是制表符，**首行文字和续行文字左端对齐**（看换行的条目，如 `[5]`、`[6]`） |
| 21 | 附录 | 附录A | 「附录A」和「网络结构参数」各占一行，居中，三号黑体；目录里只有「附录A」；内容五号宋体，行距 16 磅 |
| 22 | 致谢 | 致谢页 | 标题三号黑体居中，内容同正文 |
| 23 | 声明页 | 最后一页 | **两个声明在同一页**；标题三号黑体居中；内容小四宋体，行距 20 磅；「学位论文作者签名」「签字日期」「导师签名」对齐，签名处有足够空白。逐字对照学校模板的文字 |
| 24 | 字体 | 看是否有「缺少字体」提示 | 宋体、黑体、Times New Roman 都能显示。本机缺字体时 WPS 会替换，那样看到的不是文件本身的问题 |

- [ ] **Step 3: 逐项核对（§3.3 里和「更新域之后」相关的几条）**

| # | 项目 | 怎么看 | 预期 |
|---|---|---|---|
| 25 | **章标题位置（§3.3 第 16 条）** | 把第 1、2、3、4 章第一页并排看，量标题距页眉线的距离 | 四章一样。这是研究结论第 1 条里没查清的：WPS 是否保留章首页的段前 24 磅。不一样的话，记下哪几章、差多少 |
| 26 | 更新目录后分节还在 | 目录更新后翻到目录页之后 | 图清单还是从新的一页开始，页码还是罗马数字（目录域和分节符在不同段落里，应该不受影响） |
| 27 | 目录条目的外观 | 看目录 | 条目是黑色，没有蓝色下划线（`Hyperlink` 样式被定义成「和正文一样」） |
| 28 | 打开时的更新提示 | 重新打开文件 | 文件同时设置了 `updateFields`，目录和清单的域上还有 `w:dirty="true"`。WPS（以及 Word）可能提示更新、可能自动更新、也可能什么都不做（设计文档 §12 已经说明不能依赖它），记下实际表现：弹不弹提示、更新后页码对不对。无论怎样，用户手动更新域这一步不能省 |
| 29 | **声明页的目录项（TC 域，Word 和 WPS 各做一遍）** | 在目录上右键 → 更新域 → 更新整个目录，**做两次**；每次更新后看目录最后一部分，再按 Alt+F9 看目录域代码 | 目录域代码是 `TOC \o "1-3" \h \z \u \f`。目录里声明**只出现一项**（两次更新后都是），条目全名是「独创性声明和学位论文授权使用声明」，不是「独创性声明」，也不是两项；页码指向声明页（最后一页）；第二次更新后没有多出重复项。声明页上的两个标题本身还在、格式不变，页面上看不到多余的字。**退路：** 如果 WPS 不认 TC 域（更新后目录里没有声明这一项，或者出现了域代码文字），按 `schools/bigc/declaration.yaml` 文件头的说明改成 `in_toc: true` 重新生成。那样目录里只显示「独创性声明」，这是可以接受的退路，请把 WPS 的表现告诉我 |
| 30 | 附录两行的间距 | 附录A 页 | 「附录A」和「网络结构参数」各占一行，居中三号黑体，两行都是段前 24 磅、段后 18 磅（照规范），所以中间约 42 磅。看着是否太松；要改的话在 `appendix_title` 样式里调 |
| 31 | 行内公式的行距 | 2.1、2.2、3.1 节里含 $I$、$\mu$、$s_i$、$F_1$ 的段落 | 这些段落的行距是「最小值 20 磅」：公式不被截断，行距和旁边没有公式的段落基本一致（有高公式时允许稍高）。没有公式的段落仍是固定 20 磅。段落对话框里应该分别显示「最小值 20 磅」和「固定值 20 磅」。需要时自己加一个行内分式 `$\frac{a}{b}$` 试一下 |
| 32 | 英文摘要缩进 | ABSTRACT 页 | 英文摘要正文首行缩进 2 字符是否合适（规范没写英文摘要是否缩进，这里和中文摘要一致） |
| 33 | 表后空行 | 表3-1 之后的段落（「评价指标采用…」） | 表格下方与正文之间空出约一行 |
| 34 | 主要符号说明表的顺序 | 主要符号说明那一页 | 示例论文里写的顺序是 s_i、R、N、P，页面上应该是 N、P、R、s_i（按英文字母），每行的含义和单位跟着符号走 |
| 35 | **长目录：节、页眉、页码续号（`long-toc.docx`，Word 和 WPS 各做一遍）** | 打开 `long-toc.docx`，更新整个目录，保存，关闭，重新打开，再更新一次 | 目录占三页左右；节数是 16（文档属性或「节」导航里看）；目录之后的「图清单」仍从新的一页开始，图清单页的页眉右边是「图清单」；页码接着目录最后一页往下数（罗马数字连续）；第 1 章第一页页码是 1；重新打开后页眉和页码与保存前一样。如果目录变长以后节分隔符丢了、页眉串到下一节，记下是更新哪一步出现的 |
| 36 | 声明页上的隐藏文字 | 在 WPS 里打开「显示隐藏文字」（或「显示/隐藏编辑标记」） | 声明页第一个标题后面能看到 TC 域的标记；关掉显示后页面上没有任何多余的字 |
| 37 | **含行内公式的段落，行距是否均匀** | 2.1、2.2、3.1 节：把含 $I$、$\mu$、$s_i$、$F_1$ 的段落和相邻没有公式的段落比 | 行距看起来均匀，不是「忽大忽小」。WPS 处理「最小值」行距和字号混合时的取整方式和 Word 可能不同，公式高度正好是 20 磅附近时可能多出 1～2 磅。多出一点属于工具差异，记下来；明显不均匀，请截图 |
| 38 | **编号能否一行放下** | 在 WPS 里把式（2-2）（超宽公式，用表格排版）的编号手动改成「（10-12）」 | 编号在右列里一行放得下，右端和普通公式（2-1）的编号右端对齐。放不下说明右列（20 mm）太窄，要调 `equation.table_widths` |
| 39 | 紧挨着的两张超宽公式 | 示例里没有，需要时在式（2-2）后面复制一个同样的超宽公式 | 两个公式之间只隔一条很窄的空隙，没有被并成一张表，也没有一整行的空白 |

- [ ] **Step 4: 记录结果**

请用户逐项回报，我把结果整理成一份清单。每个「不对」的项，要写清楚：

- 项目编号和现象（截图）；
- 用的软件和版本（WPS 版本号）；
- 是不是更新域之后才出现。

「对」的项和「不对」的项一起放进 P2 的收尾记录，「不对」的项各自开成后续任务。**这一步通过之前，不要开始 P3。**

---

## 设计文档覆盖对照

| 设计文档 | 内容 | 对应任务 |
|---|---|---|
| §3.2 页面、页眉、页码 | 页边距、页眉文字与下边框、页脚 PAGE 域 | 2（参数）、4（样式）、5（分节、页眉页脚） |
| §3.2 摘要、关键词、ABSTRACT | 字体字号、20 磅行距、关键词加粗 | 2、4、13 |
| §3.2 目录、图表清单、符号表 | 目录域、清单域、符号表、标题进目录 | 6、7、13 |
| §3.2 标题、正文、结论 | 三级标题样式、「第N章  标题」、正文样式 | 2、4、12、13 |
| §3.2 图、表、公式 | 图题、三线表、公式版式、编号 | 7、8、9、12、13 |
| §3.2 引用角标 | 上标、`[1,3-5]`、`[1]15-19` | 9、12 |
| §3.2 参考文献、附录、致谢、声明页 | 悬挂缩进三档、附录两行、声明页片段 | 2、4、9、13 |
| §3.3 第 1～16 条 | 逐条的口径 | 2、4、5、6、9、13；第 16 条在 Task 17 核对 |
| §4 命令行 | `analyze`、`build` | 11、14（`check`、`format` 是 P4） |
| §5 学校配置 | pydantic 校验、键和行号、号数、长度单位、声明页片段 | 2 |
| §6 structure.json | 格式、sha256、角色、置信度 | 3、10、13 |
| §6.2 Markdown | 元数据、标题、图表公式、交叉引用、脚注、符号表、图片路径 | 10、12、13 |
| §6.3 转不了的公式 | 保留原文、标红、进警告列表；和真实 P1 联调 | 8、12、13、15 |
| §7 样式 | 四种字体槽、清主题字体、字符缩进加 twips、`toc 1/2/3` | 4 |
| §7 分节 | 每部分一节、`pgNumType`、起始值 | 5、13 |
| §7 页眉 | 150 mm 制表位、清继承制表位、0.5 磅下边框、每节自己的页眉 | 4、5 |
| §7 页脚 | PAGE 域 | 5 |
| §7 目录 | 完整域结构、占位文字、`updateFields`、不留 `attachedTemplate` | 4、6 |
| §7 三线表 | 清表格和单元格边框、线宽、`tblHeader` | 7 |
| §7 图 | 单倍行距、与下段同页 | 4、9 |
| §7 公式 | 单倍行距、两个制表位、超宽用三列表格 | 4、8 |
| §7 章标题位置 | 兼容性选项调研 | 研究结论第 1 条；Task 17 第 25 项 |
| §10 端到端 | python-docx 重新打开、关系引用有效 | 13（自检、关系检查、可选的 schema 校验）、15（真实 P1 联调）、16 |
| §6.1、§8、§9、§11 | Word 初稿、完整 check、SKILL.md、仓库边界 | P3、P4，不在 P2 |

未覆盖、需要注意的地方：

- §7「长章名在页眉放不下时给警告」：已做成 build 时的警告；放进检查报告是 P4。
- §8「引用首次出现顺序必须连续」等检查：P4 的 check。P2 只检查 Markdown 里的 `[n]` 编号顺序和交叉引用是否存在。
- 设计文档 §11 要求确认声明页原文能否公开。`declaration.yaml` 里的文字取自学校模板，**推送到 GitHub 之前要先确认**，这是路线图里 P4 结束时的检查点，这里先提醒。
