# thesis-format P3：Word 初稿输入 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 把一份格式混乱的 Word 初稿（.docx）走完 `analyze`、人工确认、`build`，得到按北京印刷学院格式排好的副本：原文件不动，图片、公式（OMML 和 MathType 对象）、超链接、脚注、批注都留在原位置，关系 id 不变；最后由用户拿自己的真实初稿在 WPS 里核对。

**Architecture:** `analyze/docx_analyzer.py` 按设计文档 §6.1 的优先级给初稿正文里的每个段落、表格标角色和置信度，写成 `structure.json`（旧的封面、目录、声明页标成 `discard`）。`build/from_docx.py` 把初稿读进内存（原文件只读），把正文拆开，对每一块在原 XML 元素上做就地修改（清直接格式、套样式、去手写标题编号、引用改上标、表格改三线表、公式套版式），再按配置的顺序把它们放回去，中间插入生成的标题、目录域、声明页，用 P2 共用的 `layout/` 重建分节、页眉、页脚、设置，最后复用 P2 的 `selfcheck`，再加一道关系和内容类型的一致性检查。因为元素本身不复制，图片、OLE 对象、超链接、脚注、批注的 rId 都不会变。

**Tech Stack:** Python 3.10+、python-docx ≥ 1.2、lxml、pydantic、pytest、uv。没有新增依赖。

---

## 范围和前提

- 对应设计文档 `docs/specs/2026-12-05-thesis-format-design.md` 的 §6 开头的 structure.json、§6.1 全部、§7 里 Word 初稿那一路，以及 §3.3 第 17、22～28 条，还有路线图里的 P3。
- **不做**：`check` 和 `format` 子命令、§8 的完整检查（P4）；SKILL.md、CI、渲染测试（P4）；Markdown 路线（P2 已完成，这份计划只在 CLI 里按文件类型分派）；续表（用户手动）；真实 MathType 对象的生成（代码造不出来，放在最后的人工检查点）；对已有 OMML 公式的「超宽公式改三列表格」（见「设计文档里的矛盾和做不到的地方」第 5 条）。
- 开始前 P2 已经完成：仓库 `main` 在 `dee9a67`，`uv run pytest -q` 是 `471 passed, 1 skipped`（那 1 个是需要 XSD 的 schema 校验测试）。所有命令在仓库根目录 `./` 执行，用 `uv run …`。
- 这份计划**复用** P2 的共用排版层，不另起一套：`layout/styles.py`（整张样式表）、`layout/sections.py`（分节、页眉页脚）、`layout/toc.py`（目录域、图表清单）、`layout/declaration.py`（声明页）、`layout/settings.py`、`layout/tables.py` 里的边框线宽函数、`layout/citations.py` 里的 `split_citations`、`layout/footnotes.py` 里的设置位置常量、`layout/package.py` 的确定性保存，以及 `build/selfcheck.py`。`BuildResult`、`BuildWarning`、`refuse_overwrite`、`is_symbol_heading` 也直接用。P2 的任何源文件都**不改**，只改两处：`cli.py`（加 `.docx` 分派和 `--partial`）和 `tests/test_cli_analyze.py`（那里有一个测试断言「Word 还不支持」，现在不成立了）。
- 新增的测试放在 `tests/word_draft/` 里，和 P2 的测试分开。这个目录有自己的 `conftest.py` 和样本生成模块 `docx_samples.py`（pytest 会把测试文件所在的目录放进 `sys.path`，所以测试里可以直接 `from docx_samples import …`）。
- 每个任务结束提交一次。提交信息用英文、Conventional Commits 格式，结尾的 `Co-Authored-By` 行写 `Claude Opus 5.5 <noreply@anthropic.com>`；执行时由执行者换成自己的署名。代码注释用英文，面向用户的提示和报错用中文。

### 这份计划的代码验证过什么、没验证什么

计划里的每一段代码，都是先在 `mktemp -d` 里的 `git clone` 上（基于 `dee9a67`，`uv sync`）写出来、跑通，再写进计划的。写完计划以后又做了一次**重放**：另起一个干净的克隆，让脚本从计划文本里取出带 `path=` 标记的代码块、按任务顺序写入，再运行每一步的命令，核对「预期」里写的失败或通过的个数。重放的结果见文末的「重放记录」，代码和计划是同一份文本，没有手抄的环节。

- 测试在重放结束时一共 `645 passed, 3 skipped`（P2 结束时是 `471 passed, 1 skipped`），设了 `OOXML_XSD_DIR` 后 `648 passed`；新增的测试放在 `tests/word_draft/`，加上 `tests/test_cli_analyze.py` 里换掉的那一个。
- 用 `OOXML_XSD_DIR`（ECMA-376 Transitional 的 `wml.xsd`，路径取自 P1 记录的 XSD 目录）校验了生成文档的每一个 `word/*.xml` 部件，全部通过；这个校验是可选测试，没有 XSD 时跳过。
- 故意改坏代码做了三次变异检查（去掉表格单元格里的上标、不删旧页眉页脚、清格式时多留字体和颜色），对应的测试都会失败。

**没有验证的**：本机没有 Word、WPS（命令行）和 LibreOffice，没有渲染过任何一页。schema 校验通过只说明元素结构合法，不等于 Word 一定能打开，更不等于排出来对。**真实的 MathType 对象没有验证过**：测试里的 OLE 对象是用代码造的「像 MathType 的」对象（有预览图、嵌入的二进制和 `ProgID="Equation.DSMT4"`，内容是假的）。真实初稿里对象的结构（比如 WPS 另存过的、带 VML 的、没有预览图的）可能不同。这些都集中在最后一个任务的人工检查里，标成 **【需在 WPS 里人工核对】**。

## 研究结论（设计文档里的三个待核假设）

### 1. `Document.save` 会不会丢掉 python-docx 不认识的部件

**不会，除非那个部件没有任何关系指向它。** 在 python-docx 1.2.0 上实测（`Task 8` 的测试 `test_parts_that_python_docx_has_no_class_for_survive_the_copy` 固化了这个结论）：

- python-docx 打开文件时，顺着关系把每个可达的部件读进来。认识的（document、styles、settings、numbering、comments、header、footer）解析成 XML，不认识的（customXml、OLE 嵌入的 `oleObject1.bin`、`vmlDrawing`、footnotes、webSettings、fontTable、theme、缩略图）读成通用的 `Part`，保存时原样写回字节。重新保存后这些部件、它们的关系 id 和内容类型都还在。
- `[Content_Types].xml` 是保存时按**当前可达的部件**重新生成的，所以删掉一个部件的关系以后，它的内容类型条目也跟着没了，不会留下悬空条目。
- 没有任何关系指向的「孤儿部件」不会被写出来。实测：手动造一个不挂关系的部件，保存后文件里没有它。真实的 Word 文件里这种部件很少见，丢了也没有任何东西引用它。
- 所以**不需要**改成直接操作 zip 包。代价：python-docx 会重新序列化它解析过的部件（`document.xml`、`styles.xml`、`settings.xml`、`numbering.xml`、`comments.xml`），内容语义不变，但字节和原文件不同。设计文档 §3.3 第 17 条的「复制原文件」在这里的含义是：原文件只读，副本在内存里改，保存到新路径；不是字节级的复制。

### 2. 删掉页眉页脚的部件和关系以后，会不会留下悬空引用

做法：先把正文里所有 `w:sectPr`（连同里面的 `headerReference`、`footerReference`）清掉（清段落格式时一并丢掉），再用 `part.rels.pop(rId)` 删除文档部件上类型为 `header`、`footer` 的关系，以及旧样式表的副本 `stylesWithEffects`（Word 2010 留下的、带主题字体的旧样式拷贝）。这些部件因此不可达，保存时不会写出。之后 `layout/sections.py` 新建的页眉页脚由 python-docx 用 `package.next_partname` 命名，旧部件已经不在可达集合里，所以不会重名。

检查用 `verify_package`（`build/docx_package.py`）：每个 `word/*.xml` 里用到的 `r:id`、`r:embed`、`r:link`、`o:relid` 都要有对应的关系；每条内部关系的目标部件都要在包里；每个 Word 部件都要有自己的内容类型（不能只靠 `Default Extension="xml"`）；内容类型里列出的部件都要存在。这个检查做进了 `build` 的自检里（和 P2 的 `selfcheck` 一起），测试里也单独篡改文件验证它能报出问题。

### 3. 修订要覆盖哪些元素

以 ECMA-376 Transitional 的 `wml.xsd` 为准：类型派生自 `CT_TrackChange` 的元素，有 `ins`、`del`、`moveFrom`、`moveTo`、`rPrChange`、`pPrChange`、`sectPrChange`、`tblPrChange`、`tblPrExChange`、`tcPrChange`、`trPrChange`、`numberingChange`、`cellIns`、`cellDel`、`cellMerge`、`customXml{Ins,Del,MoveFrom,MoveTo}RangeStart`（以及它们共用类型的 `comment`，批注不算修订）。再加上两类不派生自 `CT_TrackChange` 但同属修订的：`moveFromRangeStart`、`moveToRangeStart`（移动范围的起点）和 `tblGridChange`（表格列宽修订）。`docx_preflight.REVISION_LABELS` 列了全部 22 个标签；`test_every_tracked_change_element_of_the_schema_is_covered` 在有 XSD 时从 `wml.xsd` 里重新推出这个集合，确认没有漏。

检测范围是所有 `word/*.xml` 部件（正文、脚注、尾注、批注、样式、编号），页眉页脚除外，因为它们会被删掉。

### 4. 动手时发现的 python-docx 和 OOXML 的行为

这些都已经写进代码，列在这里是为了以后改代码时不要踩回去：

- `docx.opc.constants.RELATIONSHIP_TYPE` 里没有 `ATTACHED_TEMPLATE`，`docx_package.py` 自己定义了这个常量。
- `Part.rels.pop(rId)` 可以直接删关系；`part.drop_rel` 只在引用计数小于 2 时才删，不适合这里。
- 通用 `Part` 没有 `.element`，改它的内容要改 `_blob`（`footnotes.xml`、`endnotes.xml` 就是这样处理的）。`doc.settings.part` 会抛 `ValueError`，要从 `doc.part.rels` 里找 settings 关系。
- 中文版 Word 保存的样式表里，「Normal」的 `styleId` 是 `a`，「heading 1」是 `1`，「Hyperlink」是 `a3` 这类。样式映射必须按**名字**，不能按 id（`test_style_ids_as_chinese_word_writes_them_are_mapped_by_name`）。
- python-docx 自带的默认模板就有主题字体、`stylesWithEffects`、`customXml`、缩略图，用它当「格式混乱的初稿」很合适，样本生成器就是在它上面加料。
- `rPr` 和 `pPr` 的子元素顺序是 schema 规定的。清完格式后只留 `rStyle, b, bCs, i, iCs, vanish, u, vertAlign`，按这个顺序写；设上标时 `vertAlign` 要插在 `rtl、cs、em、lang…` 的前面，所以 `set_vert_align` 不能直接 append。
- 文本框在 `mc:AlternateContent` 里有两份（`Choice` 里的 `wps` 一份，`Fallback` 里的 VML 一份），识别文本框和读段落文字时要跳过 `Fallback`，否则一个文本框会被算两次。
- `w:sdt`（内容控件）可能出现在正文最外层，Word 自带的目录就是这样放的。


## 识别规则（analyze 做什么）

`structure.json` 里每个块的 `index` 是它在正文（`w:body`）里是第几个**段落、表格或内容控件**，从 1 开始数；`kind` 是 `paragraph` 或 `table`（内容控件算 `paragraph`）；`text` 只给人看（公式、图片、对象用 `[公式]`、`[图]`、`[对象]` 标出，超过 60 个字截断），build 不用它；`sha256` 是源文件的。下面的规则**按这个顺序**判断，前面命中就不看后面。每条规则在 `tests/word_draft/test_analyzer.py` 里有测试。

**封面和题名页（可测试的规则）**

1. 文档里第一个「标题块」之前的所有块（包括表格）都是封面，标 `discard`，置信度 0.9。「标题块」指去掉所有空白后文字**恰好**是 `摘要`、`中文摘要`、`ABSTRACT`（不分大小写）、`英文摘要`，或者是 `目录`、`图清单`、`表清单`、`图目录`、`表目录`、`插图目录`、`附表目录`、`插图清单`、`附表清单`、`图表目录` 之一的段落，并且它不在 TOC 域里（目录条目是「摘要 ……1」，去掉空白后不会恰好等于「摘要」）。
2. 没有这样的标题块时，第一个以「第N章」（N 是阿拉伯数字或中文数字）开头的段落之前的块是封面，置信度只给 0.6，要人确认。
3. 两条都不命中，没有封面。
4. 题名页、声明页、授权页如果在摘要之前，也在这个范围里，一并丢掉；如果在文末，由下面的「旧声明页」规则丢掉。

**旧目录和图表清单**：遇到上面的 `目录`、`图清单` 等标题块，标题本身 `discard`（0.95），之后连续的块只要「像目录条目」就 `discard`（0.9）：段落样式名以 `toc `、`table of figures`、`目录` 开头；或者文字是「文字 + 制表符或点线或省略号 + 页码」（`TOC_LINE_RE`）；或者是空段落。遇到第一个不像目录条目的块就结束。另外，**TOC 域里的所有块**（从 `TOC …` 域的 begin 到匹配的 end，包括嵌套域）不管出现在哪里都 `discard`（0.9）；域没有结束时不按域处理，只给提示。正文最外层的内容控件如果是 Word 自带的「目录」或「封面」库（`docPartGallery` 为 Table of Contents、Cover Pages）也 `discard`，其他内容控件报错，要求用户先去掉控件。

**旧声明页**：标题块（去掉空白后）是 `独创性声明`、`学位论文授权使用声明`、`学位论文版权使用授权书`、`版权使用授权书` 的块 `discard`（0.9），之后的块全部 `discard`，直到遇到「硬标题」或文末。硬标题是：摘要、ABSTRACT、结论、参考文献、致谢、附录X、主要符号说明、「第N章」、套用了一级标题样式的段落。新的声明页由 `layout/declaration.py` 按配置生成。

**其余块**（括号里是置信度）：

| 顺序 | 规则 | 角色 |
|---|---|---|
| 1 | 空段落（没有文字、图片、对象、公式、脚注批注标记） | `discard`（0.95）；有批注锚点的空段落是 `body`（0.7），不丢 |
| 2 | 只有图片、没有文字（`w:drawing`、`w:pict`，不含文本框；嵌入的非公式对象也算图片） | `figure`（0.9）；图文混排的段落是 `body`（0.5） |
| 3 | 只有公式（`m:oMath`、`m:oMathPara`、`ProgID` 为 `Equation.*`、含 `DSMT`、`MathType` 的 OLE 对象）加可选的编号 `(2-1)`、`（2-1）`、`(3)`、`(A-1)` | `equation`（有编号 0.95，没有 0.9）；单行两三格、含公式的表格是 `equation`（0.85） |
| 4 | 单独成行的「附录A」后面紧跟的短行（不超过 40 字、没有句末标点、不是编号标题） | `appendix_title`（0.85） |
| 5 | 固定标题（去掉空白后恰好匹配，不管套了什么样式）：`摘要`/`中文摘要`、`ABSTRACT`/`英文摘要` | `discard`（0.95）：标题按配置重新生成，所以旧标题不留 |
| 5 | `关键词：…`（有冒号，或在摘要段里）、`Keywords: …` | `keywords`、`keywords_en`（0.95） |
| 5 | `结论`（或「第N章 结论」）、`参考文献`、`致谢`、`附录A …`、`主要符号说明` | `conclusion`、`references_heading`、`acknowledgement`、`appendix_heading`、`heading_1`（0.95）；符号表标题后面紧跟的表格是 `symbol_table`（0.9） |
| 6 | 在参考文献之后：`[n]` 开头；没有 `[n]` 但是 Word 自动编号；其他 | `reference_item`（0.95、0.85、0.7） |
| 7 | 编号写法（不超过 80 字、没有句末标点）：`第N章`、`N.N`、`N.N.N`（`N.N` 后面不能紧跟数字，所以「3.5 倍」不算） | `heading_1/2/3`：和标题样式的级别一致 0.97，没有标题样式 0.9，不一致 0.6 |
| 7 | 只有标题样式或大纲级别 | `heading_N`（0.95）；4 级及以下按 `heading_3` 给 0.6；超过 80 字给 0.6 |
| 8 | `图N-N`、`表N-N` 开头，后面有空格，不超过 80 字且不以句号结尾；套用 Caption/题注 样式 | `figure_caption`、`table_caption`（0.9；题注样式 0.95）；没有空格的 0.7（不超过 40 字）或 0.5。「图1-1 表明方法有效。」这种句子不算 |
| 9 | 在摘要、ABSTRACT 段落里 | `abstract`、`abstract_en`（0.9） |
| 10 | `(1)`、`1)`、`①` 开头；Word 自动编号（`numPr`）；样式名以 `list` 开头 | `list_item`（0.9、0.85） |
| 11 | 字号、加粗（只给低置信度）：不超过 40 字、没有句末标点；字号 ≥ 16 磅 / ≥ 14 磅 / 全部加粗 | `heading_1`（0.5）、`heading_2`（0.5）、`heading_3`（0.4） |
| 12 | 其他 | `body`（0.9） |

标题里有引用标注时，`analyze` 只给提示（因为这时角色还可能被人改掉），`build` 才报错。

## 在副本上做的修改（build 做什么）

按这个顺序，对应设计文档 §6.1「在副本上做的修改」和 §7：

1. **只读源文件**：`refuse_overwrite` 先拒绝输出路径是源文件或 `structure.json`；`resolve_source` 核对 sha256；把源文件读进内存，得到副本。有修订就停（`RevisionError`），再检查还有没有置信度低于 0.8 且没有确认的块（`BuildError`，列出来）。
2. **核对结构**：块数、每块是段落还是表格都要和初稿对得上；表格只能是 `table`、`symbol_table`、`equation`、`discard`，段落不能是 `table`、`symbol_table`。
3. **丢弃** `discard` 的块（旧封面、目录、声明页、标题「摘要」「ABSTRACT」、空段落）；被丢弃的块里有批注或脚注标记时给警告。标题里有引用标注就报错，不写任何文件。
4. **拆开正文**：把保留下来的块按角色分成摘要、各章、参考文献、附录、致谢、符号表几组。
5. **换样式表**：`layout.styles.build_styles` 写配置生成的整张样式表；初稿里配置没有定义的其他样式保留（去掉主题字体，`basedOn`、`next`、`link` 指向已删除样式的去掉）。同名的样式按名字对应到新样式（所以中文 Word 的 `a`、`1`、`a3` 也能对上）。`numbering.xml` 里的主题字体也清掉。删掉旧的页眉、页脚部件和 `stylesWithEffects`。
6. **逐块就地改**：见下表。
7. **脚注和尾注**：套一种段落样式和一种引用样式，清直接格式，引用标注设上标；`settings.xml` 里的 `footnotePr`、`endnotePr` 在重写设置后放回去（它们声明分隔符脚注）。批注部件不动。
8. **重建**：按配置的 `front_order`、`back_order` 放回各部分，插入生成的标题、目录域、可选的图表清单、声明页，每部分一节，用 `close_section` 写页眉、页脚、页码；`apply_settings` 重写设置。
9. **收尾**：删掉不再被引用的图片、超链接、对象、模板关系；确定性保存；`selfcheck` 加 `verify_package`。

逐块的修改：

| 角色 | 做什么 |
|---|---|
| `heading_1/2/3` | 套 `Heading1/2/3`；去掉手写编号（`第三章`、`第3章`、`一、`、`1.1`、`（一）`），写上程序按顺序生成的编号和两个空格；手写编号和顺序不一致时给警告；Word 自动编号（`numPr`）去掉 |
| `conclusion` | `Heading1`，文字是「第N章  结论」（N 按章顺序） |
| `references_heading`、`acknowledgement`、符号表标题 | `Heading1`，文字取配置里的标题 |
| `appendix_heading` | `Heading1`，文字是「附录A」；标题在同一段里时拆出一个 `AppendixTitle` 段；`appendix_title` 套 `AppendixTitle` |
| `body`、`list_item` | `ThesisBody`（附录里是 `ThesisAppendixBody`，表格后面的第一段是 `…AfterTable`，含行内公式、对象、图片的是 `…Math`）；`numPr` 保留；引用设上标 |
| `abstract`、`abstract_en` | `ThesisBody`，`numPr` 保留；不设引用上标（和 Markdown 路线一致） |
| `keywords`、`keywords_en` | `ThesisKeywords`；「关键词：」「Keywords:」这几个字加粗 |
| `figure` | `ThesisFigure`；图片不缩放，比版心宽或浮动时给警告 |
| `figure_caption`、`table_caption` | `FigureCaption`、`TableCaption`；手写编号不改；引用设上标 |
| `table` | 三线表（顶线底线 1.5 磅、表头线 0.75 磅，表格和每个单元格的边框都重写）、居中、单元格段落套 `TableText`、表头行设 `tblHeader`；合并单元格、列宽、单元格内容不动；引用设上标 |
| `equation` | 单行公式：套 `ThesisEquation`，改成「制表符、公式、制表符、编号」，编号括号改全角；两个制表位在样式里。表格式的公式：去边框、套 `ThesisEquationCell`、`ThesisEquationNumber` |
| `reference_item` | `ThesisReference1/2/3`（按编号位数选悬挂缩进），文字是 `[n]`、制表符、正文；`[n]` 保留初稿写的数字，没有就按位置数 |
| `symbol_table` | 同 `table`；顺序保持初稿的，提醒用户核对 |

每个块的段落格式只留样式引用（和上面说的 `numPr`）；每个 run 只留加粗、斜体、下划线、上下标、隐藏文字，以及 `Hyperlink`、脚注引用、批注引用、`Strong`、`Emphasis` 这几种有语义的字符样式。手动分页符、`lastRenderedPageBreak` 去掉（每部分都由分节另起一页）。


## 设计文档没写、这份计划替你定了的事

下表每一行都是一个决定。有异议的，改完对应的位置再重跑测试就行。前四行是你在任务说明里已经定了的口径，列出来是为了让实现位置清楚。

| # | 决定 | 原因 | 在哪里 |
|---|---|---|---|
| 1 | 初稿里 Word 自动编号（`numPr`）的**标题**去掉 `numPr`，重新编号；正文列表（`body`、`list_item`、摘要段）的 `numPr` 保留不改 | 你的口径 | `docx_clean.clean_paragraph(keep_numbering=…)` |
| 2 | 原来的「目录」标题和 TOC 域整段丢弃，由程序重建 | 你的口径 | `docx_analyzer`（TOC 规则）、`layout/toc.py` |
| 3 | 文本框和形状里的文字不改格式，进警告列表；analyze 的提示里也列出 | 你的口径（设计 §12） | `docx_preflight.find_textboxes`、`from_docx` |
| 4 | 手写的公式编号 `(2-1)` 改成全角 `（2-1）`，编号不重新编号 | 设计 §3.3 第 19 条要求全角；§6.1 要求不重新编号 | `docx_blocks.layout_equation` |
| 5 | 摘要、ABSTRACT 的标题段落标 `discard`，标题由配置重新生成；摘要正文标 `abstract`、`abstract_en` | §6 的角色清单里没有「摘要标题」这个角色，不新增角色；和 Markdown 路线一致（那里摘要也没有标题块） | `docx_analyzer._special`、`from_docx._Builder.abstract` |
| 6 | 封面规则：第一个摘要、ABSTRACT、目录类标题之前都是封面（0.9）；没有这样的标题时，第一个「第N章」之前是封面（0.6，要人确认） | 设计 §6.1 只说「识别出来标成 discard」，没给规则 | 上面「封面和题名页」，`test_analyzer.py` |
| 7 | 空段落一律 `discard`；手动分页符去掉 | 排版靠段前段后距和分节，P2 也不插空段落；每一章另起一页由分节做 | `docx_analyzer._paragraph`、`docx_clean.remove_page_breaks` |
| 8 | `index` 是 1 始的位置，数正文最外层的段落、表格、内容控件；内容控件的 `kind` 写 `paragraph` | §6 说「正文里第几个段落或表格」，没说 1 始还是 0 始，没说内容控件；Markdown 路线的行号是 1 始，保持一致 | `docx_reader.body_blocks` |
| 9 | 置信度低于 0.8 且没有 `confirmed` 的块，`build` 拒绝运行并把它们列出来（认可分析结果也要把 `confirmed` 设成 `true`） | §6「置信度低于 0.8 的段落要交给用户确认」，不拦住的话 agent 可以跳过确认 | `from_docx.build_from_docx` |
| 10 | `build` 新增 `--partial`：初稿只有部分章节（开题报告、一章草稿）时，缺摘要、ABSTRACT、关键词只给警告；默认缺了就报错 | 路线图的人工检查点允许用开题报告或一章草稿；没有这个开关就走不通。默认报错是为了防止「识别漏了摘要」被悄悄放过 | `from_docx._plan_parts`、`cli.py` |
| 11 | 样式按**名字**对应，不按 id；初稿里配置没有的样式保留（去掉主题字体） | §6.1「自定义的其他样式不删，但正文段落不再引用它们」；中文 Word 的样式 id 是 `a`、`1` | `docx_clean.replace_styles` |
| 12 | run 上只保留 `b, bCs, i, iCs, vanish, u, vertAlign` 和 5 类字符样式；`<w:b w:val="0"/>`（显式不加粗）、`u=none`、`vertAlign=baseline` 当作没有 | 设计 §6.1 列的是加粗、斜体、下划线、上下标；隐藏文字属于内容（TC 域靠它）；显式「不加粗」是格式，不是语义 | `docx_clean.clean_run` |
| 13 | 脚注、尾注：套 `FootnoteText`，引用标记套 `FootnoteReference`，清直接格式，引用设上标；内容原位 | §3.2「脚注保留，统一格式」；§6.1「原样留在原位置」指内容和 rId | `docx_clean.clean_note_part` |
| 14 | 表格：除了三线表边框，还去掉 `tblStyle`、`tblInd`、浮动定位，加 `cantSplit`；表头行加 `tblHeader`；**保留**列宽、底纹、单元格内容和合并 | 设计 §6.1 说「只改边框、对齐、表内字号」；§7 要求跨页重复表头；表格样式在换样式表以后已经不存在 | `docx_blocks.restyle_table` |
| 15 | 表头行数由表格结构推断：带 `tblHeader` 的前导行；表头里有跨列单元格时下一行也是表头；表头里的纵向合并延伸到哪一行就算到哪一行；至少留 1 行表体。推断结果超过 1 行时给警告 | `structure.json` 的块没有地方放表头行数（`Block` 不允许多余字段，加字段是改设计） | `docx_blocks.header_row_count` |
| 16 | 引用上标范围：正文、`list_item`、表格单元格（含符号表）、图题、表题、脚注、尾注；不处理摘要、关键词、参考文献条目、公式 | §3.3 第 28 条；摘要和 Markdown 路线一致不处理 | `from_docx._Builder.cite`、`_clean_notes` |
| 17 | 标题里有引用：`analyze` 只给提示，`build` 报错并列出位置，不写任何文件 | §6.1「报错提示，不自动改」；analyze 时角色还可能被人改掉 | `docx_analyzer._collect_notices`、`from_docx` |
| 18 | 公式识别：一个段落里只有公式节点（`m:oMath`、`m:oMathPara`、`ProgID` 是 `Equation.*`/含 `DSMT`/`MathType` 的 OLE 对象）和一个 `(n)`、`（n）` 形式的编号（可以有空白、制表符）；其他 OLE 对象是图片。公式和文字混排的段落是正文，行距用「最小值」那个变体样式 | 设计 §7 | `docx_reader.formula_children`、`docx_analyzer._formula_and_number` |
| 19 | 公式段落的内容不能重排时（编号是域、段里有别的内容）只套样式，给警告 | 不能为了统一格式破坏内容 | `docx_blocks.layout_equation` |
| 20 | 参考文献编号保留初稿写的 `[n]`（正文里的引用指向它），顺序对不上时给警告；Word 自动编号的条目按位置给 `[n]` | 重排编号会让正文引用对不上，这是 check（P4）要报的内容 | `docx_blocks.format_reference` |
| 21 | 图片不缩放，比版心宽或浮动时给警告 | 设计 §6.1「原样留在原位置」；Markdown 路线是生成时缩放 | `docx_blocks.wide_pictures` |
| 22 | 附录：「附录A 标题」在一个段落里时，拆成「附录A」一段和 `AppendixTitle` 一段；附录、致谢下面出现二、三级标题时报错 | 和 Markdown 路线一致（P2 决定 5、Markdown 报错） | `from_docx._Builder.appendix` |
| 23 | 主要符号说明表保持初稿的行顺序，给警告提醒按英文字母排序 | 「不改单元格内容」，单元格里可能是公式，没法可靠排序 | `from_docx._Builder.symbols` |
| 24 | 批注只提示「批注会保留在副本里」：analyze 打印提示，build 的警告列表里有一条 `[comment]` | §6.1 | `docx_preflight.preflight` |
| 25 | `analyze` 对标题级别 4 及以下给 `heading_3`、置信度 0.6 | 配置只支持三级标题 | `docx_analyzer._heading` |
| 26 | `build` 不动原文件，输出不能是源文件或 `structure.json`（沿用 `refuse_overwrite`）；失败时不留半成品（文件在最后一步才写） | §2「原文件永远不改」 | `from_docx.build_from_docx` |
| 27 | 已知的误判：以「数字.数字」开头、没有句末标点、不超过 80 字的短行（比如单独一行「3.5 倍的提升」）会被认成二级标题，置信度 0.9，不会被拦下来确认；这种情况要靠人工检查点的 E1 项发现 | 用真实论文跑通以后再决定要不要降低这类行的置信度 | `docx_analyzer._heading` |
| 28 | 再次处理 build 的输出（输出当初稿）是可以的，不需要人工确认 | 用户改完输出又想重排时不会卡住（`test_formatting_the_output_again_…`） | analyze 规则 4（单独成行的「附录A」）、`test_build_docx.py` |

## 设计文档里的矛盾和做不到的地方

计划没有修改设计文档，下面这些留给你决定要不要改文档：

1. **角色清单里没有「摘要标题」「ABSTRACT 标题」「目录标题」这几种段落的角色。** §6 的 `role` 取值里，`conclusion`、`acknowledgement` 是标题段落本身，而 `abstract` 在 Markdown 路线里是摘要正文。计划把这几个标题标 `discard`（上表第 5 行）。如果想让 structure.json 里看起来更自然，要在 §6 里加 `abstract_heading` 一类的角色。
2. **§3.3 第 17 条「复制原文件，在副本上改」和实现不完全一样。** 实现是内存副本，python-docx 会重新序列化 `document.xml`、`styles.xml`、`settings.xml`、`numbering.xml`、`comments.xml`，其他部件原样写回（研究结论第 1 条）。语义上等价，字节上不同。
3. **§6.1 的「引用只在正文、表题、图题里设上标」和 §3.3 第 28 条的「正文、表格、图表题、脚注里一律设成上标」不一致。** 计划取第 28 条（后来定的）。§6.1 的这句应该改。
4. **§6.1 说表格「只改边框、对齐方式和表内字号」，但 §7 要求 `tblHeader`、三线表，实现上还要去掉 `tblStyle`（换样式表后它指向不存在的样式）。** 上表第 14 行列了全部改动，§6.1 的那句应该放宽。
5. **§7「公式宽度超过半个版心时改用三列表格」没法在 Word 初稿这一路做完整。** Markdown 路线靠 LaTeX 估算宽度，初稿里的 OMML 或 MathType 对象没有可靠的宽度估算（要渲染才知道）。计划按符号数估一个宽度，超过阈值只给警告，请用户在 WPS 里处理；初稿里本来就用三列表格排版的公式（Word 常见）会被认出来，去掉边框并套公式单元格样式。
6. **§6 的 `structure.json` 没有地方记录表格的表头行数**（`Block` 不允许多余字段），所以表头行数由 build 从表格结构推断（上表第 15 行）。如果推断不准，要在 §6 里给表格块加一个字段。
7. **§6.1 的识别优先级（先看标题样式，再看固定标题名）和「摘要、参考文献、致谢这几个固定标题」的需要有冲突。** 套了一级标题样式的「参考文献」应该是 `references_heading`，不是 `heading_1`。实现里固定标题名只在**整行文字恰好等于**标题名时覆盖样式（表第 5 行），其余情况仍然样式优先。文档里可以把这一点写明白。
8. **「有批注时只提示批注会保留」没有对应的输出位置。** build 的 `BuildResult` 只有警告列表，所以这条提示在 build 里显示成 `警告 [comment] …`（stderr）。如果要区分提示和警告，要给 `BuildResult` 加一个字段（P2 的数据结构，这份计划不动）。
9. **本机做不到的**：Word 和 WPS 里的渲染效果、真实 MathType 对象、WPS 里 `TC` 域和 `updateFields` 的逐项表现（P2 的检查只是整体确认，没有逐项回报）。全部放在最后的人工检查里。

## 文件结构

```
src/thesis_format/
  analyze/
    docx_patterns.py     手写初稿里的编号、固定标题、图表题、引用的文字模式，中文数字转换
    docx_reader.py       读正文的工具：块、段落文字、样式索引、公式节点、可见内容
    docx_preflight.py    开始前的检查：修订（报错）、批注（提示）、文本框（列出）
    docx_analyzer.py     给每个块标角色和置信度，写 structure.json
  build/
    docx_text.py         就地改段落文字（删一段、插一段、拆 run、加粗）
    docx_citations.py    引用标注设上标（先拼 run 再匹配，再拆 run）
    docx_clean.py        换样式表、清段落和 run 的直接格式、脚注尾注
    docx_package.py      删旧页眉页脚部件、删不用的关系、关系和内容类型的一致性检查
    docx_blocks.py       标题、参考文献、关键词、公式、表格、图片的就地排版
    from_docx.py         把以上串起来：拆开、排、放回、分节、保存、自检
  cli.py                 （改）analyze 认 .docx，build 按 structure.json 的源文件类型分派，--partial
tests/
  test_cli_analyze.py    （改）那条「Word 还不支持」的测试换成两条新的
  word_draft/
    docx_samples.py      用代码生成的 Word 初稿样本：合规样本和 10 种问题样本
    conftest.py          样本和整套流程的 fixture
    test_samples.py  test_reader_and_patterns.py  test_preflight.py  test_analyzer.py
    test_text_and_citations.py  test_clean.py  test_package.py  test_blocks.py
    test_build_docx.py  test_problem_drafts.py  test_cli_docx.py
```

## Tasks


### Task 1: 测试样本和公用 fixture：用代码生成 Word 初稿

P3 的所有测试都要一份「格式乱但内容没问题」的初稿，和若干份「只带一种已知问题」的初稿。这些文件不提交，全部由 `tests/word_draft/docx_samples.py` 在测试时生成：以 python-docx 自带的默认模板为底（它本来就带主题字体、`stylesWithEffects`、`customXml`、缩略图，正好是「混乱」的来源），再用直接写 XML 的办法加料。

**合规样本**（`make_compliant_draft(path, png)`）有这些东西：

| 设计 §10 要求的 | 样本里怎么做的 |
|---|---|
| 手打编号 | 「第1章 绪论」「第二章 方法设计」「1.1 研究背景」「1.2.1 研究现状」「图1-1 …」「表1-1 …」「[1] …」 |
| 混用样式 | 有的标题用 `Heading1`、`Heading2` 样式，有的用普通样式加手工格式 |
| 直接格式、主题字体 | 每个 run 带 `Arial`、`楷体`、红色、15 磅，字体属性里有 `asciiTheme`、`eastAsiaTheme` |
| 1.5 倍行距 | 段落带 `w:spacing line=360`，首行缩进、左对齐 |
| 批注、超链接、脚注 | 一条批注（带 `commentRangeStart/End`）、一个外部超链接（字符样式 id 是中文 Word 风格的 `a3`）、一条脚注（里面也有引用 `[6]`） |
| 表格 | 两行表头：「类别」纵向合并，「样本数」横向跨两列；带 `TableGrid` 样式、缩进、灰色底纹，单元格里有 `[5]` |
| OMML 公式 | 行内公式一个，单行公式加半角编号 `(1-1)`、全角编号 `（1-2）` 各一个 |
| 图片 | 一张行内图片，图题 `图1-1 整体技术路线[4]` 里有引用 |
| 真实 MathType | 做不到，用「像 MathType 的」OLE 对象代替：`w:object`、预览图、`oleObject1.bin`、`ProgID="Equation.DSMT4"`，加半角编号 `(1-3)` |
| 其他 | 封面（带分节符、旧页眉页脚）、旧目录（TOC 域加带 `PAGEREF` 的超链接条目）、分页符、旧声明页、一条 Word 自动编号的标题、一条自动编号的列表项、一个正文里没有任何东西引用的 `vmlDrawing` 部件、一个自定义样式「我的正文」 |

**问题样本**（`make_compliant_draft(path, png, problem=名字)`，每份只加一个问题，其余和合规样本完全一样）：

| 名字 | 问题 | 期望 |
|---|---|---|
| `heading_citation` | 标题 `1.1 研究背景[1]` 里有引用 | build 报错，列出位置，不写文件 |
| `revisions` | 一处插入、一处删除 | analyze 和 build 都报错，列出数量 |
| `duplicate_figure` | 两张图都叫 `图1-1` | build 不报错，编号原样保留（留给 P4 的 check 报） |
| `unsupported_sdt` | 正文最外层有一个普通内容控件 | analyze 报错，要求先去掉控件 |
| `no_abstract` | 没有摘要、ABSTRACT 和关键词 | build 报错，加 `--partial` 后只给警告 |
| `heading_in_appendix` | 附录下面有一个二级标题 | build 报错 |
| `textbox` | 一个带文字的文本框（含 `mc:Fallback` 副本） | 警告一条，框里的文字和格式不动 |
| `wide_picture` | 一张 200 mm 宽的图 | 警告一条，图片不缩放 |
| `reference_gap` | 参考文献写成 `[1][2][4]` | 警告一条，编号保留 |
| `chapter_number_mismatch` | 第二章写成「第三章」 | 重新编号为第2章，警告一条 |

`conftest.py` 里有这些 fixture：`png`（会话级，用 P2 的 `write_png` 生成 PNG）、`make_draft`（在 `tmp_path` 里写一份样本）、`run_source`、`run_draft`（分析、确认低置信度块、build）、`analyzed_draft`、`built_draft`（会话级，只做一次）。`conftest.py` 里引用 analyze 和 build 的地方都在函数里才导入，这样前面的任务里没有这些模块时，conftest 也能加载。

分析之后用户会改 `structure.json`：把低置信度的块的 `role` 改对，`confirmed` 设为 `true`。合规样本里只有一个块需要这样处理，就是「实验设置」（一行只靠加粗和字号的标题，分析给 `heading_2`、0.5）；fixture 里的 `CONFIRMED` 把它改成 `heading_3`，这一步和真人做的事一样。

**Files:**
- Create: `tests/word_draft/docx_samples.py`
- Create: `tests/word_draft/conftest.py`
- Create: `tests/word_draft/test_samples.py`
- Test: `tests/word_draft/test_samples.py`

- [ ] **Step 1: 确认 P2 的成果可用**

先确认 P2 可用。下面几条都不应该报错：

Run（在仓库根目录）：

```bash
git status --short
git log --oneline -1
uv sync
uv run pytest -q
```

Expected: `git status --short` 没有输出；最近一次提交是 `dee9a67 docs: record P2 manual check result`；最后一行是 `471 passed, 1 skipped`。任何一条失败，先回去修 P2，不要在这份计划里绕过去。

- [ ] **Step 2: 写失败的测试**

`test_samples.py` 先写，它规定样本生成器要有什么。

```python path=tests/word_draft/test_samples.py
"""The generated drafts really contain what the other tests rely on."""
import zipfile

import pytest
from docx import Document
from docx_samples import PROBLEMS, make_compliant_draft


def part(path, name):
    with zipfile.ZipFile(path) as z:
        return z.read(name).decode("utf-8")


def test_the_compliant_draft_has_every_feature_a_real_messy_draft_has(make_draft):
    path = make_draft()
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
    assert {"word/comments.xml", "word/footnotes.xml", "word/embeddings/oleObject1.bin", "word/media/image1.png",
            "word/theme/theme1.xml", "word/stylesWithEffects.xml", "word/drawings/vmlDrawing1.vml", "customXml/item1.xml",
            "word/header1.xml", "word/header2.xml", "word/footer1.xml", "word/footer2.xml"} <= names
    doc = Document(str(path))
    assert len(doc.sections) == 2 and len(doc.tables) == 1
    xml = part(path, "word/document.xml")
    for marker in ('w:asciiTheme="majorHAnsi"', 'w:line="360"', "<w:hyperlink", "<m:oMath>", "<w:object", "<w:numPr>", "w:vMerge", "w:gridSpan",
                   "TOC \\o", "PAGEREF", "<w:commentReference", "<w:footnoteReference", "<w:drawing>", 'w:br w:type="page"'):
        assert marker in xml, marker
    assert xml.count("<m:oMath>") == 3 and "w:ins " not in xml and "w:del " not in xml


def test_the_compliant_draft_has_no_tracked_changes_and_the_drawing_is_inline(make_draft):
    xml = part(make_draft(), "word/document.xml")
    assert "<wp:inline" in xml and "<wp:anchor" not in xml and "txbxContent" not in xml


@pytest.mark.parametrize("problem, marker", [
    ("heading_citation", "研究背景[1]"),
    ("revisions", "<w:ins "),
    ("duplicate_figure", "图1-1 第二张图"),
    ("unsupported_sdt", "<w:sdt>"),
    ("heading_in_appendix", "A.1 参数说明"),
    ("textbox", "txbxContent"),
    ("wide_picture", "图1-2 过宽的图"),
    ("reference_gap", "[4] 王五"),
    ("chapter_number_mismatch", "第三章 方法设计"),
])
def test_each_problem_draft_carries_its_one_problem(make_draft, problem, marker):
    assert marker in part(make_draft(problem), "word/document.xml")
    assert marker not in part(make_draft(None, name="plain.docx"), "word/document.xml")


def test_the_draft_without_an_abstract_has_no_abstract_titles(make_draft):
    xml = part(make_draft("no_abstract"), "word/document.xml")
    assert "摘  要" not in xml and "ABSTRACT" not in xml and "第1章 绪论" in xml


def test_every_listed_problem_has_a_test_above():
    assert set(PROBLEMS) == {"heading_citation", "revisions", "duplicate_figure", "unsupported_sdt", "no_abstract",
                             "heading_in_appendix", "textbox", "wide_picture", "reference_gap", "chapter_number_mismatch"}


def test_an_unknown_problem_name_is_refused(tmp_path, png):
    with pytest.raises(AssertionError):
        make_compliant_draft(tmp_path / "x.docx", png, problem="nonsense")
```

- [ ] **Step 3: 运行，确认失败**

Run: `uv run pytest tests/word_draft/test_samples.py -q`
Expected: FAIL：收集阶段 `ModuleNotFoundError: No module named 'docx_samples'`。

- [ ] **Step 4: 写样本生成器和 conftest**

```python path=tests/word_draft/docx_samples.py
"""Word draft samples, generated in code (no binary file is committed).

``make_compliant_draft`` builds a draft whose *content* is fine but whose format is a mess:
hand-typed numbers, direct fonts and colours, 1.5 line spacing, theme fonts, a comment,
a hyperlink, a footnote, a picture, OMML and OLE (MathType-like) formulas, a table with a
two-row header and merged cells. The ``make_*`` problem samples each add one known problem.
"""
from __future__ import annotations

import zipfile
from pathlib import Path

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Mm

NS = (
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
    'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
)
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
OLE_CT = "application/vnd.openxmlformats-officedocument.oleObject"

#: what a hand-formatted draft looks like: Arial / 楷体, red, 15 pt, theme font attributes
MESSY_RPR = (
    '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="楷体" w:cs="Arial" w:asciiTheme="majorHAnsi" '
    'w:eastAsiaTheme="majorEastAsia"/><w:color w:val="C00000"/><w:sz w:val="30"/><w:szCs w:val="30"/>'
)
MESSY_PPR = (
    '<w:keepNext/><w:spacing w:before="120" w:after="120" w:line="360" w:lineRule="auto"/>'
    '<w:ind w:firstLine="480"/><w:jc w:val="left"/>'
)


def esc(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def run(text: str, *, b=False, i=False, u=False, sup=False, sub=False, messy=True) -> str:
    """One run; ``messy`` adds direct font, colour and size (in schema order)."""
    rpr = ""
    if messy:
        rpr += '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="楷体" w:cs="Arial" w:asciiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia"/>'
    rpr += "<w:b/><w:bCs/>" if b else ""
    rpr += "<w:i/><w:iCs/>" if i else ""
    rpr += '<w:color w:val="C00000"/><w:sz w:val="30"/><w:szCs w:val="30"/>' if messy else ""
    rpr += '<w:u w:val="single"/>' if u else ""
    rpr += '<w:vertAlign w:val="superscript"/>' if sup else ""
    rpr += '<w:vertAlign w:val="subscript"/>' if sub else ""
    return f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{esc(text)}</w:t></w:r>'


def para(content, *, style: str | None = None, messy: bool = True, ppr: str = "", extra_ppr: str = "") -> str:
    """A paragraph from a text or a list of run/other XML strings."""
    runs = run(content, messy=messy) if isinstance(content, str) and content else (content or "")
    if not isinstance(runs, str):
        runs = "".join(runs)
    pstyle = f'<w:pStyle w:val="{style}"/>' if style else ""
    body = ppr or (MESSY_PPR if messy else "")
    return f"<w:p><w:pPr>{pstyle}{extra_ppr}{body}</w:pPr>{runs}</w:p>"


def tab() -> str:
    return "<w:r><w:tab/></w:r>"


def omath(inner: str = "<m:r><m:t>x</m:t></m:r>") -> str:
    return f"<m:oMath>{inner}</m:oMath>"


def append_xml(doc, xml: str):
    """Parse ``xml`` (one or more elements) and add them before the body's final sectPr."""
    wrapper = parse_xml(f"<w:wrapper {NS}>{xml}</w:wrapper>")
    body = doc.element.body
    sect = body.find(qn("w:sectPr"))
    added = []
    for child in list(wrapper):
        sect.addprevious(child)
        added.append(child)
    return added


def add_footnotes_part(doc, notes: dict[int, str]) -> None:
    """footnotes.xml with the two separators and ``notes``; the settings point at the separators."""
    items = (
        '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
        '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
    )
    for fid, text in notes.items():
        items += (
            f'<w:footnote w:id="{fid}"><w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr>'
            f'<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>'
            f'{run(" " + text)}</w:p></w:footnote>'
        )
    blob = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes {NS}>{items}</w:footnotes>'.encode()
    part = Part(PackURI("/word/footnotes.xml"), "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
                blob, doc.part.package)
    doc.part.relate_to(part, RT.FOOTNOTES)
    settings = doc.settings.element
    pr = parse_xml(f'<w:footnotePr {NS}><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>')
    settings.find(qn("w:compat")).addprevious(pr)


def add_vml_part(doc) -> None:
    """A legacy VML drawing part that nothing in the body refers to (python-docx knows nothing about it)."""
    part = Part(PackURI("/word/drawings/vmlDrawing1.vml"), "application/vnd.openxmlformats-officedocument.vmlDrawing",
                b"<xml/>", doc.part.package)
    doc.part.relate_to(part, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing")


def footnote_ref(fid: int) -> str:
    return f'<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="{fid}"/></w:r>'


def add_ole_formula(doc, png: Path) -> str:
    """A MathType-like object run: a preview picture plus an embedded binary (not a real MathType object)."""
    rid_img, _ = doc.part.get_or_add_image(str(png))
    ole = Part(PackURI("/word/embeddings/oleObject1.bin"), OLE_CT, b"\xd0\xcf\x11\xe0 fake ole payload", doc.part.package)
    rid_ole = doc.part.relate_to(ole, RT.OLE_OBJECT)
    return (
        '<w:r><w:object w:dxaOrig="1200" w:dyaOrig="360"><v:shape id="_x0000_i1025" type="#_x0000_t75" '
        'style="width:60pt;height:18pt" o:ole=""><v:imagedata r:id="%s" o:title=""/></v:shape>'
        '<o:OLEObject Type="Embed" ProgID="Equation.DSMT4" ShapeID="_x0000_i1025" DrawAspect="Content" '
        'ObjectID="_1" r:id="%s"/></w:object></w:r>' % (rid_img, rid_ole)
    )


_EXTRA_STYLES = (
    '<w:style %s w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="8296"/></w:tabs></w:pPr></w:style>'
    '<w:style %s w:type="paragraph" w:styleId="TOC2"><w:name w:val="toc 2"/><w:basedOn w:val="Normal"/>'
    '<w:pPr><w:ind w:left="420"/></w:pPr></w:style>'
    # Chinese Word uses ids such as "a3" for "Hyperlink": build maps styles by name, not by id
    '<w:style %s w:type="character" w:styleId="a3"><w:name w:val="Hyperlink"/>'
    '<w:rPr><w:color w:val="0000FF"/><w:u w:val="single"/></w:rPr></w:style>'
    '<w:style %s w:type="paragraph" w:customStyle="1" w:styleId="MyBody"><w:name w:val="我的正文"/>'
    '<w:basedOn w:val="Normal"/><w:rPr><w:rFonts w:ascii="Arial" w:asciiTheme="minorHAnsi"/></w:rPr></w:style>'
)


def _fresh_document():
    doc = Document()
    styles = doc.styles.element
    for style in parse_xml(f"<w:wrapper {NS}>{_EXTRA_STYLES % ((NS,) * 4)}</w:wrapper>"):
        styles.append(style)
    return doc


def _toc_entry(text: str, page: str, anchor: str, style: str, *, first=False, last=False) -> str:
    begin = (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' if first else ""
    )
    link = (
        f'<w:hyperlink w:anchor="{anchor}" w:history="1">{run(text, messy=False)}{tab()}'
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r><w:instrText xml:space="preserve"> PAGEREF {anchor} \\h </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        f'{run(page, messy=False)}<w:r><w:fldChar w:fldCharType="end"/></w:r></w:hyperlink>'
    )
    end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>' if last else ""
    return para([begin + link + end], style=style, messy=False)


def _table_xml() -> str:
    def cell(text, *, span=0, vmerge=None, width=2000):
        pr = f'<w:tcW w:w="{width}" w:type="dxa"/>'
        pr += f'<w:gridSpan w:val="{span}"/>' if span else ""
        pr += ('<w:vMerge w:val="restart"/>' if vmerge == "restart" else "<w:vMerge/>") if vmerge else ""
        pr += '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>' if vmerge or span else ""
        small = '<w:rPr><w:sz w:val="21"/></w:rPr>'
        runs = f'<w:r>{small}<w:t xml:space="preserve">{esc(text)}</w:t></w:r>' if text else ""
        return f'<w:tc><w:tcPr>{pr}</w:tcPr><w:p><w:pPr><w:jc w:val="left"/></w:pPr>{runs}</w:p></w:tc>'

    rows = [
        [cell("类别", vmerge="restart"), cell("样本数", span=2, width=4000)],
        [cell("", vmerge="continue"), cell("训练"), cell("测试")],
        [cell("划痕"), cell("1200[5]"), cell("300")],
        [cell("污点"), cell("900"), cell("225")],
    ]
    body = "".join(f"<w:tr>{''.join(r)}</w:tr>" for r in rows)
    return (
        '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/><w:tblInd w:w="108" w:type="dxa"/>'
        '<w:tblLook w:val="04A0"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/>'
        f'<w:gridCol w:w="2000"/></w:tblGrid>{body}</w:tbl>'
    )


PROBLEMS = ("heading_citation", "revisions", "duplicate_figure", "unsupported_sdt", "no_abstract", "heading_in_appendix",
            "textbox", "wide_picture", "reference_gap", "chapter_number_mismatch")

_REVISIONS = (
    '<w:p><w:r><w:t>原文</w:t></w:r><w:ins w:id="101" w:author="审阅者" w:date="2026-01-01T00:00:00Z">'
    '<w:r><w:t>新增的字</w:t></w:r></w:ins><w:del w:id="102" w:author="审阅者" w:date="2026-01-01T00:00:00Z">'
    '<w:r><w:delText>删掉的字</w:delText></w:r></w:del></w:p>'
)
_SDT = (
    '<w:sdt><w:sdtPr><w:alias w:val="控件"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>内容控件里的文字</w:t></w:r></w:p>'
    '</w:sdtContent></w:sdt>'
)
_TEXTBOX = (
    '<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" '
    'simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
    '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>'
    '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="1800000" cy="360000"/>'
    '<wp:wrapNone/><wp:docPr id="50" name="文本框"/><wp:cNvGraphicFramePr/>'
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData '
    'uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:txbx><w:txbxContent>'
    '<w:p><w:r><w:rPr><w:sz w:val="40"/></w:rPr><w:t>文本框里的字</w:t></w:r></w:p></w:txbxContent></wps:txbx>'
    '<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback>'
    '<w:pict><v:shape id="tb1"><v:textbox><w:txbxContent><w:p><w:r><w:t>文本框里的字</w:t></w:r></w:p>'
    '</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>'
)


def make_compliant_draft(path: Path, png: Path, *, problem: str | None = None) -> Path:
    """The "compliant but messy" draft; see the module docstring. Returns ``path``.

    ``problem`` (one of ``PROBLEMS``) adds that one known problem and nothing else.
    """
    assert problem is None or problem in PROBLEMS, problem
    doc = _fresh_document()
    sect = doc.sections[0]
    sect.header.paragraphs[0].text = "旧封面页眉"
    sect.footer.paragraphs[0].text = "旧封面页脚"

    # cover: two big centred lines, a title line, and a section break after it
    big = centre = '<w:jc w:val="center"/>'
    append_xml(doc, para("北京印刷学院", ppr=big) + para("硕士学位论文", ppr=big)
               + para("论文题目：基于深度学习的缺陷检测方法研究", ppr=big) + para("", ppr=big))
    doc.add_section()
    body_sect = doc.sections[-1]
    body_sect.header.is_linked_to_previous = False
    body_sect.header.paragraphs[0].text = "旧正文页眉"
    body_sect.footer.is_linked_to_previous = False
    body_sect.footer.paragraphs[0].text = "旧正文页脚"

    # abstract (the title has spaces inside), keywords, English abstract
    if problem != "no_abstract":
        append_xml(doc, para("摘  要", ppr=centre))
        append_xml(doc, para([run("针对工业表面缺陷检测问题，本文提出一种") + run("注意力", b=True) + run("机制", i=True)
                              + run("改进的检测网络，面积为 m") + run("2", sup=True) + run("。")]))
        append_xml(doc, para("实验表明，该方法的检测精度提升明显。"))
        append_xml(doc, para([run("关键词：", b=True) + run("深度学习；缺陷检测；注意力机制")]))
        append_xml(doc, para("ABSTRACT", ppr=centre))
        append_xml(doc, para("This thesis studies surface defect detection."))
        append_xml(doc, para([run("Keywords: ", b=True) + run("deep learning; defect detection")]))

    # the old table of contents: a title, TOC-styled entries inside one TOC field, a page break
    append_xml(doc, para("目  录", ppr=centre))
    append_xml(doc, _toc_entry("第1章 绪论", "1", "_Toc1", "TOC1", first=True))
    append_xml(doc, _toc_entry("1.1 研究背景", "1", "_Toc2", "TOC2"))
    append_xml(doc, _toc_entry("第二章 方法设计", "5", "_Toc3", "TOC1", last=True))
    append_xml(doc, '<w:p><w:r><w:br w:type="page"/></w:r></w:p>')

    # chapter 1
    append_xml(doc, para("第1章 绪论", style="Heading1", messy=False))
    heading = "1.1 研究背景[1]" if problem == "heading_citation" else "1.1 研究背景"
    append_xml(doc, para(heading, ppr=MESSY_PPR))
    if problem == "revisions":
        append_xml(doc, _REVISIONS)
    if problem == "unsupported_sdt":
        append_xml(doc, _SDT)
    if problem == "textbox":
        append_xml(doc, _TEXTBOX)
    link_rid = doc.part.relate_to("https://example.com/paper", RT.HYPERLINK, is_external=True)
    append_xml(doc, para([
        run("近年来深度学习发展迅速"), run("[1]"), run("，在工业检测领域应用广泛"),
        run("[2"), run(","), run("3]"), run("。详见"),
        f'<w:hyperlink r:id="{link_rid}"><w:r><w:rPr><w:rStyle w:val="a3"/></w:rPr><w:t>项目主页</w:t></w:r></w:hyperlink>',
        run("。")]))
    add_footnotes_part(doc, {1: "作者的补充说明[6]。"})
    add_vml_part(doc)
    append_xml(doc, para([
        run("本文的"), run("加粗", b=True), run("、"), run("斜体", i=True), run("、"), run("下划线", u=True),
        run("文字，以及 x"), run("2", sup=True), run(" 与 H"), run("2", sub=True), run("O 都要保留。"),
        footnote_ref(1)]))
    commented = append_xml(doc, para([run("这一句带批注。"), run("其中变量"), omath(), run("为输入。")]))[0]
    from docx.text.paragraph import Paragraph
    doc.add_comment(Paragraph(commented, doc._body).runs[:1], text="请补充依据", author="导师", initials="DS")
    append_xml(doc, para("研究内容", style="Heading2", messy=False,
                         extra_ppr='<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'))
    append_xml(doc, para("(1) 提出改进的检测网络；") + para("(2) 构建缺陷数据集。")
               + para("自动编号的列表项。", ppr='<w:spacing w:line="360" w:lineRule="auto"/>',
                      extra_ppr='<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>'))
    append_xml(doc, para("1.2.1 研究现状", ppr=MESSY_PPR))
    append_xml(doc, para("现有方法大致分为两类。"))

    # picture and caption (the caption has a citation)
    pic_p = doc.add_paragraph()
    pic_p.add_run().add_picture(str(png), width=Mm(60))
    append_xml(doc, para("图1-1 整体技术路线[4]", ppr=centre))
    if problem in ("duplicate_figure", "wide_picture"):
        second = doc.add_paragraph()
        second.add_run().add_picture(str(png), width=Mm(200 if problem == "wide_picture" else 50))
        label = "图1-1 第二张图" if problem == "duplicate_figure" else "图1-2 过宽的图"
        append_xml(doc, para(label, ppr=centre))

    # table caption and table
    append_xml(doc, para("表1-1 实验统计", ppr=centre) + _table_xml())
    append_xml(doc, para("表中数据来自自建数据集。"))

    # equations: OMML with a half-width number, a display-only OMML, a MathType-like object, a full-width number
    append_xml(doc, para([tab() + omath("<m:r><m:t>E=mc</m:t></m:r><m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e>"
                                        "<m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup>") + tab() + run("(1-1)")], ppr=""))
    append_xml(doc, para([tab() + omath() + tab() + run("（1-2）", messy=False)], ppr=""))
    ole = add_ole_formula(doc, png)
    append_xml(doc, para([tab() + ole + tab() + run("(1-3)")], ppr=""))

    # chapter 2: Chinese numeral, a heading made only by font, a bold short line
    append_xml(doc, para("第三章 方法设计" if problem == "chapter_number_mismatch" else "第二章 方法设计", ppr=MESSY_PPR))
    append_xml(doc, para("2.1 网络结构", style="Heading2", messy=False))
    append_xml(doc, para("网络由骨干、颈部和检测头三部分组成。"))
    append_xml(doc, para([run("实验设置", b=True)], ppr=centre))
    append_xml(doc, para("实验在单张显卡上完成。"))

    # conclusion, references, appendix, acknowledgement
    append_xml(doc, para("结论", style="Heading1", messy=False) + para("本文完成了缺陷检测方法的研究。"))
    append_xml(doc, para("参考文献", style="Heading1", messy=False))
    numbers = (1, 2, 4) if problem == "reference_gap" else (1, 2, 3)
    for n, text in zip(numbers, ("张三. 深度学习综述[J]. 计算机学报, 2020, 43(1): 1-20.",
                                 "Li S. Surface defect detection[J]. IEEE TIP, 2021, 30: 100-110.",
                                 "王五, 赵六. 注意力机制研究进展[J]. 自动化学报, 2022, 48(3): 300-315.")):
        append_xml(doc, para(f"[{n}] {text}"))
    append_xml(doc, para("附录A 网络结构参数", ppr=centre) + para("表A-1 给出了各层的参数设置。"))
    if problem == "heading_in_appendix":
        append_xml(doc, para("A.1 参数说明", style="Heading2", messy=False))
    append_xml(doc, para("致  谢", style="Heading1", messy=False) + para("感谢导师的悉心指导。"))

    # an old declaration page
    append_xml(doc, para("独创性声明", ppr=centre) + para("旧稿里的声明正文第一段。")
               + para("学位论文作者签名：　　　　签字日期：") + para("学位论文授权使用声明", ppr=centre)
               + para("旧稿里的授权声明正文。"))
    doc.save(str(path))
    return path


def edit_part(src: Path, dst: Path, part: str, edit) -> Path:
    """Copy ``src`` to ``dst``, replacing the text of one part with ``edit(text)``."""
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == part:
                data = edit(data.decode("utf-8")).encode("utf-8")
            zout.writestr(item, data)
    return dst
```

```python path=tests/word_draft/conftest.py
import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pytest
from docx_samples import make_compliant_draft

#: the one block of the compliant draft that the analyzer is unsure about (a heading made only by font)
CONFIRMED = {"实验设置": "heading_3"}


@dataclass
class Run:
    source: Path
    structure: Path
    output: Path
    analysis: Any  # DocxAnalysis
    result: Any  # BuildResult


@dataclass
class Analyzed:
    source: Path
    structure: Path
    analysis: Any  # DocxAnalysis


def confirm(structure_path: Path, edits: dict[str, str]) -> None:
    """What the user does after analyze: set the role of the listed blocks and mark them confirmed."""
    data = json.loads(structure_path.read_text(encoding="utf-8"))
    for block in data["blocks"]:
        if block["text"] in edits:
            block["role"], block["confirmed"] = edits[block["text"]], True
    structure_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def analyze_confirm_build(source: Path, work: Path, lists=None, partial: bool = False) -> Run:
    from thesis_format.analyze.docx_analyzer import analyze_docx
    from thesis_format.build.from_docx import build_from_docx
    from thesis_format.profile import load_profile

    structure = work / "structure.json"
    analysis = analyze_docx(source, structure)
    confirm(structure, CONFIRMED)
    output = work / "out.docx"
    result = build_from_docx(structure, load_profile("bigc"), output, lists, partial)
    return Run(source, structure, output, analysis, result)


@pytest.fixture(scope="session")
def png(tmp_path_factory, write_png) -> Path:
    path = tmp_path_factory.mktemp("png") / "fig.png"
    write_png(path, 120, 80)
    return path


@pytest.fixture()
def make_draft(tmp_path, png):
    """``make_draft(problem=None, name="draft.docx")`` writes a draft into ``tmp_path`` and returns its path."""

    def make(problem: str | None = None, name: str = "draft.docx") -> Path:
        return make_compliant_draft(tmp_path / name, png, problem=problem)

    return make


@pytest.fixture()
def run_source(tmp_path):
    """``run_source(path, lists=None, partial=False)``: analyze a draft, confirm the font heading, build."""

    def run(source: Path, lists=None, partial: bool = False) -> Run:
        return analyze_confirm_build(source, tmp_path, lists, partial)

    return run


@pytest.fixture()
def run_draft(make_draft, run_source):
    """``run_draft(problem=None, lists=None, partial=False)``: make the sample draft, then analyze, confirm and build it."""

    def run(problem: str | None = None, lists=None, partial: bool = False) -> Run:
        return run_source(make_draft(problem), lists, partial)

    return run


@pytest.fixture(scope="session")
def analyzed_draft(tmp_path_factory, png) -> Analyzed:
    """The compliant draft analyzed once per test session (nothing confirmed, nothing built)."""
    from thesis_format.analyze.docx_analyzer import analyze_docx

    work = tmp_path_factory.mktemp("analyzed")
    source = make_compliant_draft(work / "draft.docx", png)
    analysis = analyze_docx(source, work / "structure.json")
    return Analyzed(source, work / "structure.json", analysis)


@pytest.fixture(scope="session")
def built_draft(tmp_path_factory, png) -> Run:
    """The compliant draft analyzed and built once per test session, with both lists."""
    work = tmp_path_factory.mktemp("draft")
    return analyze_confirm_build(make_compliant_draft(work / "draft.docx", png), work, ["figures", "tables"])
```

- [ ] **Step 5: 运行，确认通过**

Run: `uv run pytest tests/word_draft/test_samples.py -q`
Expected: `14 passed`。

- [ ] **Step 6: 提交**

```bash
git add tests/word_draft/docx_samples.py \
  tests/word_draft/conftest.py \
  tests/word_draft/test_samples.py
git commit -m "test: generate Word draft samples and fixtures in code" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 2: 读取工具和文字模式

`docx_reader.py` 是 analyze 和 build 共用的「怎么读一份 docx 的正文」：

- `body_blocks(doc)`：正文最外层的段落、表格、内容控件，顺序就是 `structure.json` 里的 `index`（从 1 数）。
- `para_text(p, marks=False)`：段落的可见文字，含超链接和域的结果，不含域代码、文本框；`text_items(p)` 给出同一段文字的每一小块和它所在的元素，删文字、插文字都靠它按字符位置定位（制表符、换行各占一个字符）。
- `StyleIndex`：按 `basedOn` 链找样式名、大纲级别、样式里的字体属性；`heading_level(p, styles)` 先看段落自己的大纲级别，再看样式。
- `formula_children(p)`：段落直接子节点里的公式（`m:oMath`、`m:oMathPara`、`ProgID` 是 `Equation.*`、含 `DSMT` 或 `MathType` 的 OLE 对象）。
- `has_visible_content(p)`：有文字、图片、对象、公式、脚注批注标记的段落，不算空段落。

`docx_patterns.py` 放初稿里常见的手写写法：`第3章`、`第三章`、`1.1`、`1.1.1`、`一、`、`（一）`、`图1-1`、`[12]`、`关键词：`、`(2-1)`，以及固定标题名的集合；`parse_number` 把中文数字转成整数，`strip_heading_number(text, level)` 把标题开头的手写编号和后面的空白切掉，返回 `(编号, 剩下的文字)`。`N.N` 的后面不能紧跟数字或点，所以 `1.2.1` 不会被当成二级编号。`strip_heading_number` 只在已经知道一段是标题时才用，「3.5 倍的提升，效果显著。」这类句子由 analyze 的「不超过 80 字、没有句末标点」限制排除。

**Files:**
- Create: `src/thesis_format/analyze/docx_patterns.py`
- Create: `src/thesis_format/analyze/docx_reader.py`
- Create: `tests/word_draft/test_reader_and_patterns.py`
- Test: `tests/word_draft/test_reader_and_patterns.py`

- [ ] **Step 1: 写失败的测试**

```python path=tests/word_draft/test_reader_and_patterns.py
import pytest
from docx import Document
from docx.oxml import parse_xml
from docx_samples import NS, _TEXTBOX, append_xml

from thesis_format.analyze import docx_patterns as pat
from thesis_format.analyze.docx_reader import (
    StyleIndex, body_blocks, formula_children, has_visible_content, heading_level, norm, para_text, text_items,
)


def paragraph(xml: str):
    return parse_xml(f"<w:wrapper {NS}>{xml}</w:wrapper>")[0]


def test_para_text_reads_runs_hyperlinks_tabs_and_skips_field_codes_and_text_boxes():
    p = paragraph('<w:p><w:r><w:t>甲</w:t></w:r><w:r><w:tab/></w:r><w:hyperlink r:id="x"><w:r><w:t>乙</w:t></w:r></w:hyperlink>'
                  '<w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:t>丙</w:t></w:r></w:p>')
    assert para_text(p) == "甲\t乙丙"
    box = paragraph(_TEXTBOX)
    assert para_text(box) == "" and para_text(box, marks=True) == "[图]"  # the fallback copy is not counted twice


def test_marks_show_formulas_pictures_and_objects():
    p = paragraph('<w:p><w:r><w:t>a</w:t></w:r><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath><w:r><w:object/></w:r></w:p>')
    assert para_text(p) == "a"
    assert para_text(p, marks=True) == "a[公式][对象]"


def test_text_items_and_para_text_agree_on_offsets():
    p = paragraph('<w:p><w:r><w:t>ab</w:t><w:tab/><w:t>c</w:t></w:r></w:p>')
    assert [text for _, text in text_items(p)] == ["ab", "\t", "c"]
    assert "".join(text for _, text in text_items(p)) == para_text(p)


def test_norm_drops_every_kind_of_space():
    assert norm(" 摘 　要\t") == "摘要"


def test_has_visible_content():
    assert not has_visible_content(paragraph("<w:p><w:r><w:br/></w:r></w:p>"))
    assert not has_visible_content(paragraph('<w:p><w:r><w:t xml:space="preserve">  </w:t></w:r></w:p>'))
    assert has_visible_content(paragraph("<w:p><m:oMath/></w:p>"))
    assert has_visible_content(paragraph("<w:p><w:r><w:footnoteReference w:id='1'/></w:r></w:p>"))


def test_formula_children_finds_omml_and_equation_objects_but_not_text_or_other_objects():
    equation = '<w:r><w:object><o:OLEObject ProgID="Equation.DSMT4"/></w:object></w:r>'
    visio = '<w:r><w:object><o:OLEObject ProgID="Visio.Drawing.15"/></w:object></w:r>'
    p = paragraph(f"<w:p><w:r><w:t>x</w:t></w:r><m:oMath/><m:oMathPara/>{equation}{visio}</w:p>")
    assert [c.tag.split("}")[1] for c in formula_children(p)] == ["oMath", "oMathPara", "r"]
    for prog_id in ("Equation.3", "Equation.KSEE3", "MathType.Equation"):
        assert formula_children(paragraph(f'<w:p><w:r><w:object><o:OLEObject ProgID="{prog_id}"/></w:object></w:r></w:p>'))


def test_body_blocks_counts_paragraphs_tables_and_content_controls_but_not_the_section():
    doc = Document()
    append_xml(doc, "<w:p/><w:tbl><w:tblPr/><w:tblGrid/></w:tbl><w:sdt><w:sdtContent/></w:sdt>")
    assert [b.tag.split("}")[1] for b in body_blocks(doc)] == ["p", "tbl", "sdt"]


def test_heading_level_from_style_name_outline_level_and_direct_outline_level():
    doc = Document()
    index = StyleIndex(doc.styles.element)
    assert index.name("Heading1") == "heading 1"
    assert heading_level(paragraph('<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr></w:p>'), index) == 2
    assert heading_level(paragraph('<w:p><w:pPr><w:outlineLvl w:val="2"/></w:pPr></w:p>'), index) == 3
    assert heading_level(paragraph('<w:p><w:pPr><w:outlineLvl w:val="9"/></w:pPr></w:p>'), index) is None
    assert heading_level(paragraph('<w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr></w:p>'), index) is None
    # a style based on a heading style inherits the level
    styles = doc.styles.element
    styles.append(paragraph('<w:style w:type="paragraph" w:styleId="MyHead"><w:name w:val="my head"/><w:basedOn w:val="Heading3"/></w:style>'))
    assert heading_level(paragraph('<w:p><w:pPr><w:pStyle w:val="MyHead"/></w:pPr></w:p>'), StyleIndex(styles)) == 3


@pytest.mark.parametrize("text, level, expected", [
    ("第二章 方法设计", 1, ("第二章", "方法设计")),
    ("第1章绪论", 1, ("第1章", "绪论")),
    ("一、选题背景", 1, ("一、", "选题背景")),
    ("1.1 研究背景", 2, ("1.1", "研究背景")),
    ("1.2.1 研究现状", 3, ("1.2.1", "研究现状")),
    ("（一）问题", 2, ("（一）", "问题")),
    ("绪论", 1, ("", "绪论")),
    ("1.2.1 研究现状", 2, ("", "1.2.1 研究现状")),
])
def test_strip_heading_number(text, level, expected):
    assert pat.strip_heading_number(text, level) == expected


def test_chinese_and_arabic_numbers():
    assert [pat.parse_number(x) for x in ("12", "三", "十二", "二十", "一百零五", "x")] == [12, 3, 12, 20, 105, None]
    assert pat.numbers_in("第三章") == [3] and pat.numbers_in("1.2") == [1, 2] and pat.chapter_number("第十章 x") == 10


@pytest.mark.parametrize("text, groups", [
    ("图1-1 整体技术路线[4]", ("图", "1", "1", " ")),
    ("表A-1 给出", ("表", "A", "1", " ")),
    ("图 2.3 说明", ("图", "2", "3", " ")),
])
def test_caption_pattern(text, groups):
    assert pat.CAPTION_RE.match(text).groups()[:4] == groups


def test_equation_number_pattern_accepts_both_bracket_widths():
    for text in ("(2-1)", "（2-1）", "(3)", "(A-1)", "（ 2-1 ）"):
        assert pat.EQUATION_NUMBER_RE.match(norm(text)), text
    assert not pat.EQUATION_NUMBER_RE.match("(见上)")
```

- [ ] **Step 2: 运行，确认失败**

Run: `uv run pytest tests/word_draft/test_reader_and_patterns.py -q`
Expected: FAIL：收集阶段 `ImportError: cannot import name 'docx_patterns' from 'thesis_format.analyze'`。

- [ ] **Step 3: 写实现**

```python path=src/thesis_format/analyze/docx_patterns.py
"""Text patterns of a hand-typed Word draft: numbering, fixed titles, citations of figures and tables."""
from __future__ import annotations

import re
from typing import Optional

_CN = "零〇一二三四五六七八九十百"
_CN_VALUE = {c: n for n, c in enumerate("零一二三四五六七八九")} | {"〇": 0}

CHAPTER_RE = re.compile(rf"^第\s*([0-9]+|[{_CN}]+)\s*章\s*(.*)$")
SUBSECTION_RE = re.compile(r"^(\d+)\s*[.．]\s*(\d+)\s*[.．]\s*(\d+)(?![.．]?\d)\s*(.*)$")
SECTION_RE = re.compile(r"^(\d+)\s*[.．]\s*(\d+)(?![.．]?\d)\s*(.*)$")
#: numbers a heading carries although it is already known to be a heading (by its style)
H1_LOOSE_RE = re.compile(rf"^(?:[{_CN}]+\s*[、.．]|\d+\s*[、.．]|\d+\s+)\s*")
H2_LOOSE_RE = re.compile(rf"^[（(][{_CN}]+[)）]\s*")
APPENDIX_RE = re.compile(r"^附录\s*([A-Z])\s*[:：、.．]?\s*(.*)$")
CAPTION_RE = re.compile(r"^(图|表)\s*([A-Z]|\d+)\s*[-.－–—]\s*(\d+)(\s*)(.*)$")
REFERENCE_LABEL_RE = re.compile(r"^\s*\[\s*(\d+)\s*\]\s*")
KEYWORDS_RE = re.compile(r"^关键[词字]\s*[:：]?")
KEYWORDS_EN_RE = re.compile(r"^key\s*words?\s*[:：]?", re.IGNORECASE)
LIST_ITEM_RE = re.compile(r"^\s*(?:[（(]\s*\d+\s*[)）]|\d+\s*[)）]|[①-⑳])\s*\S")
#: a formula number written next to a formula: (2-1), （2-1）, (3), (A-1)
EQUATION_NUMBER_RE = re.compile(r"^[（(]\s*((?:[A-Z]\s*[-.－–]\s*)?\d+(?:\s*[-.－–]\s*\d+)?)\s*[)）]$")
#: a hand-made contents line: text, tab or dot leader, page number
TOC_LINE_RE = re.compile(r"^.{1,100}?(?:\.{3,}|…+|·{3,}|\t)\s*[0-9IVXivx]+\s*$")

ABSTRACT_TITLES = {"摘要", "中文摘要"}
ABSTRACT_EN_TITLES = {"abstract", "英文摘要"}
LIST_TITLES = {"目录", "图清单", "表清单", "图目录", "表目录", "插图目录", "附表目录", "插图清单", "附表清单", "图表目录"}
SYMBOL_TITLES = {"主要符号说明", "符号说明", "主要符号表"}
CONCLUSION_TITLES = {"结论"}
REFERENCE_TITLES = {"参考文献"}
ACKNOWLEDGEMENT_TITLES = {"致谢"}
DECLARATION_TITLES = {"独创性声明", "学位论文授权使用声明", "学位论文版权使用授权书", "版权使用授权书"}
SENTENCE_END = "。！？；;.!?，,：:"


def parse_number(text: str) -> Optional[int]:
    """"12" -> 12, "三" -> 3, "十二" -> 12, "二十" -> 20, "一百零五" -> 105; None when it is not a number."""
    if text.isdigit():
        return int(text)
    if not text or any(c not in _CN for c in text):
        return None
    total, current = 0, 0
    for c in text:
        if c == "十":
            total += (current or 1) * 10
            current = 0
        elif c == "百":
            total += (current or 1) * 100
            current = 0
        else:
            current = current * 10 + _CN_VALUE[c]
    return total + current


def numbers_in(text: str) -> list[int]:
    """All numbers in a hand-typed heading number, digits or Chinese numerals: "第三章" -> [3], "1.2" -> [1, 2]."""
    found = (parse_number(token) for token in re.findall(rf"\d+|[{_CN}]+", text))
    return [n for n in found if n is not None]


def chapter_number(text: str) -> Optional[int]:
    match = CHAPTER_RE.match(text.strip())
    return parse_number(match.group(1)) if match else None


def strip_heading_number(text: str, level: int) -> tuple[str, str]:
    """``(hand-typed number, rest)`` of a heading's text; the number is "" when there is none.

    Level 1 knows "第3章", "第三章", "一、", "1 ", "1." and "1、"; level 2 "1.1" and "(一)"; level 3 "1.1.1".
    """
    text = text.lstrip()
    patterns = {
        1: [CHAPTER_RE, H1_LOOSE_RE],
        2: [SECTION_RE, H2_LOOSE_RE],
        3: [SUBSECTION_RE],
    }[level]
    for pattern in patterns:
        match = pattern.match(text)
        if not match:
            continue
        if pattern is CHAPTER_RE:
            return text[: match.start(2)].rstrip(), match.group(2)
        if pattern in (SECTION_RE, SUBSECTION_RE):
            return text[: match.start(match.lastindex)].rstrip(), match.group(match.lastindex)
        return match.group(0).strip(), text[match.end():]
    return "", text
```

```python path=src/thesis_format/analyze/docx_reader.py
"""Read helpers for .docx bodies, shared by ``analyze`` and ``build``.

Everything works on the lxml elements of python-docx. A "block" is a direct child of
``w:body`` that is a paragraph, a table or a content control; its ``index`` in
structure.json is its 1-based position among those blocks.
"""
from __future__ import annotations

import re
from typing import Iterator, Optional

from docx.document import Document
from lxml import etree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
V = "{urn:schemas-microsoft-com:vml}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
O = "{urn:schemas-microsoft-com:office:office}"

BLOCK_TAGS = (W + "p", W + "tbl", W + "sdt")
_SPACE_RE = re.compile(r"[\s　]+")
_HEADING_NAME_RE = re.compile(r"^(?:heading|标题)\s*([1-9])$", re.IGNORECASE)


def body_blocks(doc: Document) -> list[etree._Element]:
    """Paragraphs, tables and content controls directly under ``w:body``, in order."""
    return [c for c in doc.element.body if c.tag in BLOCK_TAGS]


def norm(text: str) -> str:
    """Text without any whitespace (including the full-width space)."""
    return _SPACE_RE.sub("", text)


def _items(node: etree._Element, marks: bool) -> Iterator[tuple[etree._Element, str]]:
    """``(element, text)`` for every piece of visible text below ``node``, in document order."""
    for child in node:
        tag = child.tag
        if tag == W + "t":
            yield child, child.text or ""
        elif tag == W + "tab":
            yield child, "\t"
        elif tag == W + "br" and child.get(W + "type") in (None, "textWrapping"):
            yield child, "\n"
        elif tag == W + "noBreakHyphen":
            yield child, "-"
        elif tag == M + "oMath":
            if marks:
                yield child, "[公式]"
        elif tag in (W + "drawing", W + "pict"):
            if marks:
                yield child, "[图]"
        elif tag == W + "object":
            if marks:
                yield child, "[对象]"
        elif tag in (W + "txbxContent", W + "pPr", W + "rPr", W + "instrText", W + "delText", MC + "Fallback"):
            continue
        else:
            yield from _items(child, marks)


def text_items(p: etree._Element) -> list[tuple[etree._Element, str]]:
    """The text-carrying nodes of a paragraph (``w:t``, ``w:tab``, ``w:br``, ``w:noBreakHyphen``) with their text."""
    return list(_items(p, False))


def para_text(p: etree._Element, *, marks: bool = False) -> str:
    """The visible text of a paragraph (hyperlinks and field results included).

    Text boxes are not part of the paragraph's own text. With ``marks`` a formula, a picture or
    an object shows as ``[公式]``, ``[图]`` or ``[对象]``, which makes a structure.json line readable.
    """
    return "".join(text for _, text in _items(p, marks))


def runs_of(p: etree._Element) -> list[etree._Element]:
    """The ``w:r`` runs of a paragraph, without those inside text boxes and formulas."""
    return [r for r in p.iter(W + "r") if not _inside(r, p, (W + "txbxContent", M + "oMath"))]


def _inside(node: etree._Element, root: etree._Element, tags: tuple[str, ...]) -> bool:
    parent = node.getparent()
    while parent is not None and parent is not root:
        if parent.tag in tags:
            return True
        parent = parent.getparent()
    return False


def has_visible_content(p: etree._Element) -> bool:
    """Text, a picture, an object, a formula or a note/comment mark: the paragraph is not just blank."""
    if para_text(p).strip():
        return True
    for tag in (W + "drawing", W + "pict", W + "object", M + "oMath", M + "oMathPara",
                W + "footnoteReference", W + "endnoteReference", W + "commentReference", W + "sym"):
        if next(p.iter(tag), None) is not None:
            return True
    return False


def is_formula_object(run: etree._Element) -> bool:
    """A run holding an equation editor object: MathType (``Equation.DSMT4``), Word's old editor
    (``Equation.3``) or WPS (``Equation.KSEE3``). Other embedded objects are pictures, not formulas."""
    for ole in run.iter(O + "OLEObject"):
        prog_id = ole.get("ProgID", "")
        if prog_id.startswith("Equation.") or "DSMT" in prog_id or prog_id.startswith("MathType"):
            return True
    return False


def formula_children(p: etree._Element) -> list[etree._Element]:
    """Direct children that are a formula: ``m:oMath``, ``m:oMathPara`` or a run holding an equation object."""
    found = []
    for child in p:
        if child.tag in (M + "oMath", M + "oMathPara"):
            found.append(child)
        elif child.tag == W + "r" and child.find(W + "object") is not None and is_formula_object(child):
            found.append(child)
    return found


def in_textbox(node: etree._Element) -> bool:
    return any(a.tag == W + "txbxContent" for a in node.iterancestors())


class StyleIndex:
    """Style id -> name, ``basedOn`` chain and outline level of the source style sheet."""

    def __init__(self, styles_root: etree._Element):
        self._styles = {s.get(W + "styleId"): s for s in styles_root.findall(W + "style")}

    def name(self, style_id: Optional[str]) -> str:
        style = self._styles.get(style_id or "")
        name = style.find(W + "name") if style is not None else None
        return name.get(W + "val", "") if name is not None else ""

    def _chain(self, style_id: Optional[str]) -> Iterator[etree._Element]:
        seen: set[str] = set()
        while style_id and style_id in self._styles and style_id not in seen:
            seen.add(style_id)
            style = self._styles[style_id]
            yield style
            based = style.find(W + "basedOn")
            style_id = based.get(W + "val") if based is not None else None

    def outline_level(self, style_id: Optional[str]) -> Optional[int]:
        """1-based outline level (``w:outlineLvl`` 0-8) or None; the heading name counts as level N."""
        for style in self._chain(style_id):
            name = style.find(W + "name")
            match = _HEADING_NAME_RE.match(name.get(W + "val", "")) if name is not None else None
            if match:
                return int(match.group(1))
            level = style.find(f"{W}pPr/{W}outlineLvl")
            if level is not None:
                return _level(level)
        return None

    def run_property(self, style_id: Optional[str], tag: str) -> Optional[etree._Element]:
        """First ``w:rPr/<tag>`` found along the ``basedOn`` chain of a paragraph style."""
        for style in self._chain(style_id):
            found = style.find(f"{W}rPr/{W}{tag}")
            if found is not None:
                return found
        return None


def _level(element: etree._Element) -> Optional[int]:
    value = int(element.get(W + "val", "9"))
    return value + 1 if 0 <= value <= 8 else None


def paragraph_style_id(p: etree._Element) -> Optional[str]:
    style = p.find(f"{W}pPr/{W}pStyle")
    return style.get(W + "val") if style is not None else None


def heading_level(p: etree._Element, styles: StyleIndex) -> Optional[int]:
    """1-based level from the paragraph's own outline level, else from its style; None for body text."""
    direct = p.find(f"{W}pPr/{W}outlineLvl")
    if direct is not None:
        return _level(direct)
    return styles.outline_level(paragraph_style_id(p))
```

- [ ] **Step 4: 运行，确认通过**

Run: `uv run pytest tests/word_draft/test_reader_and_patterns.py -q`
Expected: `21 passed`。

- [ ] **Step 5: 提交**

```bash
git add src/thesis_format/analyze/docx_patterns.py \
  src/thesis_format/analyze/docx_reader.py \
  tests/word_draft/test_reader_and_patterns.py
git commit -m "feat(analyze): add docx reading helpers and the text patterns of hand-typed drafts" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 3: 开始前的检查：修订、批注、文本框

`preflight(doc)` 在 analyze 和 build 开头各调一次：有修订就抛 `RevisionError`（`BuildError` 的子类，所以 CLI 会把它当中文报错打印出来，退出码 1），没有就返回一组提示（目前只有批注）。`RevisionError` 的消息列出每一类修订的数量，并说明先去 WPS 或 Word 里接受或拒绝。`UnsupportedDocxError` 在这里定义，analyze 遇到不能放心处理的结构（普通内容控件）时用它。`find_textboxes` 找出锚着文本框或形状的段落，跳过 `mc:Fallback` 里的副本。

**Files:**
- Create: `src/thesis_format/analyze/docx_preflight.py`
- Create: `tests/word_draft/test_preflight.py`
- Test: `tests/word_draft/test_preflight.py`

- [ ] **Step 1: 写失败的测试**

```python path=tests/word_draft/test_preflight.py
import os
from pathlib import Path

import pytest
from docx import Document
from docx_samples import append_xml, edit_part
from lxml import etree

from thesis_format.analyze.docx_preflight import (
    REVISION_LABELS, RevisionError, count_comments, count_revisions, find_textboxes, preflight,
)

_A = 'w:id="1" w:author="a" w:date="2026-01-01T00:00:00Z"'
#: one snippet per tracked-change element of ECMA-376, each in a place where Word writes it
REVISIONS = {
    "ins": f'<w:p><w:ins {_A}><w:r><w:t>x</w:t></w:r></w:ins></w:p>',
    "del": f'<w:p><w:del {_A}><w:r><w:delText>x</w:delText></w:r></w:del></w:p>',
    "moveFrom": f'<w:p><w:moveFrom {_A}><w:r><w:t>x</w:t></w:r></w:moveFrom></w:p>',
    "moveTo": f'<w:p><w:moveTo {_A}><w:r><w:t>x</w:t></w:r></w:moveTo></w:p>',
    "moveFromRangeStart": f'<w:p><w:moveFromRangeStart {_A} w:name="m1"/></w:p>',
    "moveToRangeStart": f'<w:p><w:moveToRangeStart {_A} w:name="m1"/></w:p>',
    "rPrChange": f'<w:p><w:r><w:rPr><w:b/><w:rPrChange {_A}><w:rPr/></w:rPrChange></w:rPr><w:t>x</w:t></w:r></w:p>',
    "pPrChange": f'<w:p><w:pPr><w:jc w:val="center"/><w:pPrChange {_A}><w:pPr/></w:pPrChange></w:pPr></w:p>',
    "sectPrChange": f'<w:p><w:pPr><w:sectPr><w:sectPrChange {_A}><w:sectPr/></w:sectPrChange></w:sectPr></w:pPr></w:p>',
    "tblPrChange": f'<w:tbl><w:tblPr><w:tblPrChange {_A}><w:tblPr/></w:tblPrChange></w:tblPr><w:tblGrid/></w:tbl>',
    "tcPrChange": f'<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:tcPr><w:tcPrChange {_A}><w:tcPr/></w:tcPrChange></w:tcPr><w:p/></w:tc></w:tr></w:tbl>',
    "trPrChange": f'<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:trPr><w:trPrChange {_A}><w:trPr/></w:trPrChange></w:trPr></w:tr></w:tbl>',
    "tblGridChange": f'<w:tbl><w:tblPr/><w:tblGrid><w:tblGridChange {_A}><w:tblGrid/></w:tblGridChange></w:tblGrid></w:tbl>',
    "numberingChange": f'<w:p><w:pPr><w:numberingChange {_A} w:original="1"/></w:pPr></w:p>',
    "cellIns": f'<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:tcPr><w:cellIns {_A}/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>',
    "paragraph mark": f'<w:p><w:pPr><w:rPr><w:ins {_A}/></w:rPr></w:pPr></w:p>',
}


def doc_with(xml: str):
    doc = Document()
    append_xml(doc, xml)
    return doc


@pytest.mark.parametrize("kind", sorted(REVISIONS))
def test_every_kind_of_tracked_change_stops_the_run(kind):
    with pytest.raises(RevisionError) as exc:
        preflight(doc_with(REVISIONS[kind]))
    assert "接受或拒绝" in str(exc.value) and "处" in str(exc.value)


def test_the_message_lists_the_counts_by_kind():
    doc = doc_with(REVISIONS["ins"] + REVISIONS["ins"] + REVISIONS["del"] + REVISIONS["rPrChange"])
    assert count_revisions(doc) == {"插入": 2, "删除": 1, "文字格式修订": 1}
    with pytest.raises(RevisionError, match="插入 2 处，删除 1 处，文字格式修订 1 处"):
        preflight(doc)


def test_a_draft_without_tracked_changes_passes_and_comments_are_announced(make_draft):
    doc = Document(str(make_draft()))
    assert count_revisions(doc) == {}
    assert count_comments(doc) == 1
    assert preflight(doc) == ["初稿里有 1 条批注，批注会保留在副本里。"]
    assert preflight(Document()) == []


def test_tracked_changes_in_the_footnotes_part_are_found_too(make_draft, tmp_path):
    path = edit_part(make_draft(), tmp_path / "fn.docx", "word/footnotes.xml",
                     lambda xml: xml.replace("<w:p><w:pPr>", f'<w:p><w:ins {_A}><w:r><w:t>x</w:t></w:r></w:ins><w:pPr>', 1))
    assert count_revisions(Document(str(path))) == {"插入": 1}


def test_text_boxes_are_listed_once_per_paragraph_even_with_a_fallback_copy(make_draft):
    from docx_samples import _TEXTBOX

    doc = doc_with("<w:p><w:r><w:t>前</w:t></w:r></w:p>" + _TEXTBOX)
    assert find_textboxes(doc) == [2]
    assert find_textboxes(Document(str(make_draft()))) == []


XSD_DIR = os.environ.get("OOXML_XSD_DIR", "")


@pytest.mark.skipif(not (XSD_DIR and (Path(XSD_DIR) / "wml.xsd").is_file()), reason="set OOXML_XSD_DIR (see test_schema_validation.py)")
def test_every_tracked_change_element_of_the_schema_is_covered():
    """The elements of wml.xsd whose type derives from CT_TrackChange (minus the comment itself), plus the grid change."""
    ns = {"x": "http://www.w3.org/2001/XMLSchema"}
    tree = etree.parse(str(Path(XSD_DIR) / "wml.xsd"))
    base = {ct.get("name"): ext.get("base") for ct in tree.iterfind(".//x:complexType", ns)
            for ext in ct.iterfind(".//x:extension", ns)}

    def derives_from_track_change(type_name: str) -> bool:
        while type_name:
            if type_name == "CT_TrackChange":
                return True
            type_name = base.get(type_name, "").split(":")[-1]
        return False

    names = {e.get("name") for e in tree.iterfind(".//x:element", ns)
             if e.get("name") and derives_from_track_change((e.get("type") or "").split(":")[-1])}
    assert names - {"comment"} <= set(REVISION_LABELS)
    assert "tblGridChange" in REVISION_LABELS and "moveFromRangeStart" in REVISION_LABELS
```

- [ ] **Step 2: 运行，确认失败**

Run: `uv run pytest tests/word_draft/test_preflight.py -q`
Expected: FAIL：收集阶段 `ModuleNotFoundError: No module named 'thesis_format.analyze.docx_preflight'`。

- [ ] **Step 3: 写实现**

```python path=src/thesis_format/analyze/docx_preflight.py
"""Checks that run before a Word draft is analyzed or built.

Tracked changes stop the run: the program does not decide which version of the text to keep.
Comments are kept and only announced. Text boxes are listed because their text is not re-formatted.
"""
from __future__ import annotations

from collections import Counter

from docx.document import Document
from lxml import etree

from thesis_format.analyze.docx_reader import MC, W, body_blocks
from thesis_format.errors import BuildError

#: Every tracked-change element of ECMA-376 (the types derived from CT_TrackChange, plus
#: the range markers of moves and custom XML and the grid change), with the label shown to the user.
REVISION_LABELS: dict[str, str] = {
    "ins": "插入", "del": "删除", "moveFrom": "移动", "moveTo": "移动",
    "moveFromRangeStart": "移动", "moveToRangeStart": "移动",
    "rPrChange": "文字格式修订", "pPrChange": "段落格式修订", "sectPrChange": "分节格式修订",
    "tblPrChange": "表格格式修订", "tblPrExChange": "表格格式修订", "tcPrChange": "表格格式修订",
    "trPrChange": "表格格式修订", "tblGridChange": "表格格式修订",
    "numberingChange": "编号修订", "cellIns": "单元格修订", "cellDel": "单元格修订", "cellMerge": "单元格修订",
    "customXmlInsRangeStart": "自定义标记修订", "customXmlDelRangeStart": "自定义标记修订",
    "customXmlMoveFromRangeStart": "自定义标记修订", "customXmlMoveToRangeStart": "自定义标记修订",
}
_REVISION_TAGS = {W + name: label for name, label in REVISION_LABELS.items()}


class RevisionError(BuildError):
    """The draft contains tracked changes."""


class UnsupportedDocxError(BuildError):
    """The draft uses a structure the program cannot place safely."""


def _xml_parts(doc: Document) -> list[tuple[str, etree._Element]]:
    """The WordprocessingML parts that can hold tracked changes (headers and footers are deleted anyway)."""
    parts = []
    for part in doc.part.package.iter_parts():
        name = str(part.partname)
        if not (name.startswith("/word/") and name.endswith(".xml")):
            continue
        if "/header" in name or "/footer" in name:
            continue
        try:
            parts.append((name, etree.fromstring(part.blob)))
        except etree.XMLSyntaxError:
            continue
    return parts


def count_revisions(doc: Document) -> Counter:
    """Tracked changes by label, over the whole package."""
    counts: Counter = Counter()
    for _, root in _xml_parts(doc):
        for node in root.iter():
            label = _REVISION_TAGS.get(node.tag)
            if label:
                counts[label] += 1
    return counts


def count_comments(doc: Document) -> int:
    for name, root in _xml_parts(doc):
        if name == "/word/comments.xml":
            return len(root.findall(W + "comment"))
    return 0


def find_textboxes(doc: Document) -> list[int]:
    """1-based block indexes of paragraphs that anchor a text box or a shape with text."""
    found = []
    for n, block in enumerate(body_blocks(doc), start=1):
        for box in block.iter(W + "txbxContent"):
            if not any(a.tag == MC + "Fallback" for a in box.iterancestors()):
                found.append(n)
                break
    return found


def preflight(doc: Document) -> list[str]:
    """Raise :class:`RevisionError` when the draft has tracked changes; otherwise return notices."""
    revisions = count_revisions(doc)
    if revisions:
        detail = "，".join(f"{label} {count} 处" for label, count in revisions.items())
        raise RevisionError(
            f"初稿里有修订（{detail}）。程序不替你决定保留哪个版本的文字，"
            "请先在 WPS 或 Word 里接受或拒绝全部修订，保存后再重新运行。"
        )
    notices = []
    comments = count_comments(doc)
    if comments:
        notices.append(f"初稿里有 {comments} 条批注，批注会保留在副本里。")
    return notices
```

- [ ] **Step 4: 运行，确认通过**

Run: `uv run pytest tests/word_draft/test_preflight.py -q`
Expected: `20 passed, 1 skipped`（跳过的是需要 `OOXML_XSD_DIR` 的 schema 覆盖测试）。

Run: `OOXML_XSD_DIR=$(cat <临时目录>/p1_xsd_dir) uv run pytest tests/word_draft/test_preflight.py -q`
Expected: `21 passed`：从 `wml.xsd` 里推出的修订元素集合，都在 `REVISION_LABELS` 里。`<临时目录>/p1_xsd_dir` 是 P1 记录的 XSD 目录，换了机器就改成实际路径。

- [ ] **Step 5: 提交**

```bash
git add src/thesis_format/analyze/docx_preflight.py \
  tests/word_draft/test_preflight.py
git commit -m "feat(analyze): stop on tracked changes, announce comments, list text boxes" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 4: analyze：给每个块标角色和置信度

规则表在上面的「识别规则」里，这个任务把它写成 `_Classifier`：先找封面的终点，再从那里往后逐块判断，用两个「模式」（`toc`、`decl`）记住自己正在丢弃旧目录或旧声明页，用 `section` 记住自己在摘要、参考文献、附录还是符号说明里。`analyze_docx` 把结果写成 `structure.json`，返回 `DocxAnalysis(structure, notices)`，`notices` 是要打印给用户的提示：批注、文本框、没有结束的目录域、没识别到的摘要和关键词、标题里的引用。

注意 `analyze_docx` 先调 `preflight`，有修订就在写任何文件之前停下来。

**Files:**
- Create: `src/thesis_format/analyze/docx_analyzer.py`
- Create: `tests/word_draft/test_analyzer.py`
- Test: `tests/word_draft/test_analyzer.py`

- [ ] **Step 1: 写失败的测试**

```python path=tests/word_draft/test_analyzer.py
import os

import pytest
from docx import Document
from docx_samples import _SDT, append_xml, omath, para, run, tab

from thesis_format.analyze.docx_analyzer import analyze_docx
from thesis_format.analyze.docx_preflight import RevisionError, UnsupportedDocxError
from thesis_format.errors import BuildError
from thesis_format.structure import load_structure, sha256_of


def roles_of(structure):
    return {b.text: b.role for b in structure.blocks}


def tiny(tmp_path, *blocks_xml: str, name="t.docx"):
    """Analyze a small draft; the blocks are XML strings. Returns the Structure."""
    doc = Document()
    for xml in blocks_xml:
        append_xml(doc, xml)
    path = tmp_path / name
    doc.save(str(path))
    return analyze_docx(path, tmp_path / "s.json").structure


def plain(text, **kw):
    return para(text, messy=False, **kw)


# ----- the compliant sample ----------------------------------------------------------------------

def test_roles_of_the_compliant_draft(analyzed_draft):
    roles = roles_of(analyzed_draft.analysis.structure)
    expected = {
        "摘 要": "discard", "关键词：深度学习；缺陷检测；注意力机制": "keywords",
        "ABSTRACT": "discard", "Keywords: deep learning; defect detection": "keywords_en",
        "第1章 绪论": "heading_1", "1.1 研究背景": "heading_2", "研究内容": "heading_2",
        "1.2.1 研究现状": "heading_3", "第二章 方法设计": "heading_1", "2.1 网络结构": "heading_2",
        "结论": "conclusion", "参考文献": "references_heading", "附录A 网络结构参数": "appendix_heading",
        "致 谢": "acknowledgement", "图1-1 整体技术路线[4]": "figure_caption", "表1-1 实验统计": "table_caption",
        "表中数据来自自建数据集。": "body", "表A-1 给出了各层的参数设置。": "body",
        "(1) 提出改进的检测网络；": "list_item", "自动编号的列表项。": "list_item",
    }
    for text, role in expected.items():
        assert roles[text] == role, text
    assert [b.role for b in analyzed_draft.analysis.structure.blocks if b.kind == "table"] == ["table"]
    assert [b.text[:6] for b in analyzed_draft.analysis.structure.blocks if b.role == "reference_item"] == [
        "[1] 张三", "[2] Li", "[3] 王五"]


def test_cover_toc_and_declaration_are_discarded_and_nothing_else_before_the_abstract(analyzed_draft):
    blocks = analyzed_draft.analysis.structure.blocks
    first_abstract = next(i for i, b in enumerate(blocks) if b.role == "abstract")
    assert all(b.role == "discard" for b in blocks[: first_abstract])  # the cover and its section break
    chapter_1 = next(i for i, b in enumerate(blocks) if b.text == "第1章 绪论")
    toc_title = next(i for i, b in enumerate(blocks) if b.text == "目 录")
    assert all(b.role == "discard" for b in blocks[toc_title:chapter_1])  # title, field entries, page break
    declaration = next(i for i, b in enumerate(blocks) if b.text == "独创性声明")
    assert all(b.role == "discard" for b in blocks[declaration:])
    assert blocks[declaration - 1].role == "body"  # the acknowledgement text, right before it


def test_equations_pictures_and_tables(analyzed_draft):
    blocks = analyzed_draft.analysis.structure.blocks
    assert [b.text for b in blocks if b.role == "equation"] == ["[公式] (1-1)", "[公式] （1-2）", "[对象] (1-3)"]
    assert [b.text for b in blocks if b.role == "figure"] == ["[图]"]
    assert all(b.kind == "paragraph" for b in blocks if b.role != "table")


def test_only_the_font_heading_needs_review_and_it_is_listed(analyzed_draft, tmp_path):
    structure = analyze_docx(analyzed_draft.source, tmp_path / "again.json").structure
    assert [(b.text, b.role) for b in structure.needs_review()] == [("实验设置", "heading_2")]
    assert [b.confidence for b in structure.blocks if b.text == "实验设置"] == [0.5]


def test_structure_file_records_source_hash_relative_path_and_one_based_positions(analyzed_draft, tmp_path):
    structure = analyze_docx(analyzed_draft.source, tmp_path / "sub" / "s.json").structure
    loaded = load_structure(tmp_path / "sub" / "s.json")
    assert loaded == structure
    assert structure.sha256 == sha256_of(analyzed_draft.source)
    assert structure.source == os.path.relpath(analyzed_draft.source, tmp_path / "sub").replace(os.sep, "/")
    assert [b.index for b in structure.blocks] == list(range(1, len(structure.blocks) + 1))
    assert [b.id for b in structure.blocks] == [b.index for b in structure.blocks]
    assert structure.options.lists == []


def test_notices_announce_comments(analyzed_draft):
    assert analyzed_draft.analysis.notices == ["初稿里有 1 条批注，批注会保留在副本里。"]


# ----- rules, one at a time ----------------------------------------------------------------------

def test_without_an_abstract_title_the_first_chapter_ends_the_cover_with_low_confidence(tmp_path):
    s = tiny(tmp_path, plain("某大学硕士论文"), plain("第1章 绪论", style="Heading1"), plain("正文内容。"))
    assert [(b.role, b.confidence) for b in s.blocks[:2]] == [("discard", 0.6), ("heading_1", 0.97)]


def test_a_draft_that_starts_with_the_abstract_has_no_cover(tmp_path):
    s = tiny(tmp_path, plain("摘要"), plain("本文研究缺陷检测。"), plain("关键词：缺陷；检测"))
    assert [b.role for b in s.blocks] == ["discard", "abstract", "keywords"]


def test_a_hand_made_toc_is_found_by_its_title_tabs_and_dot_leaders(tmp_path):
    s = tiny(
        tmp_path,
        plain("目录"),
        plain("第1章 绪论\t1"),
        plain("1.1 背景.........2"),
        plain("第1章 绪论", style="Heading1"),
        plain("正文。"),
    )
    assert [b.role for b in s.blocks] == ["discard", "discard", "discard", "heading_1", "body"]


def test_a_toc_field_marks_every_paragraph_inside_it(tmp_path):
    begin = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC \\o "1-3" </w:instrText></w:r>'
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"),
             f"<w:p>{begin}<w:r><w:t>没有样式也不像目录的一行</w:t></w:r></w:p>",
             '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>', plain("正文。"))
    assert [b.role for b in s.blocks] == ["heading_1", "discard", "discard", "body"]


def test_an_unfinished_toc_field_is_reported_and_discards_nothing(tmp_path):
    begin = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC </w:instrText></w:r>'
    doc = Document()
    append_xml(doc, plain("第1章 绪论", style="Heading1") + f'<w:p>{begin}<w:r><w:t>残留的一行</w:t></w:r></w:p>' + plain("正文。"))
    doc.save(str(tmp_path / "t.docx"))
    analysis = analyze_docx(tmp_path / "t.docx", tmp_path / "s.json")
    assert [b.role for b in analysis.structure.blocks] == ["heading_1", "body", "body"]
    assert any("目录域没有结束" in n for n in analysis.notices)


def test_symbol_table_follows_its_heading_and_turns_the_symbols_list_on(tmp_path):
    table = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>符号</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    s = tiny(tmp_path, plain("摘要"), plain("摘要内容。"), plain("关键词：甲；乙"), plain("主要符号说明"), table,
             plain("第1章 绪论", style="Heading1"), table)
    assert [(b.kind, b.role) for b in s.blocks[3:]] == [("paragraph", "heading_1"), ("table", "symbol_table"),
                                                         ("paragraph", "heading_1"), ("table", "table")]
    assert s.options.lists == ["symbols"]


def test_a_numbered_line_in_a_heading_style_of_another_level_gets_low_confidence(tmp_path):
    s = tiny(tmp_path, plain("1.1 背景", style="Heading1"), plain("1.1 背景"))
    assert [(b.role, b.confidence) for b in s.blocks] == [("heading_2", 0.6), ("heading_2", 0.9)]


def test_sentences_that_look_like_numbering_or_captions_stay_body_text(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("3.5 倍的提升，效果显著。"),
             plain("图1-1 表明方法有效。以下说明原因，共有一百多字。" * 4), plain("图1-1所示为系统框图。"))
    assert [b.role for b in s.blocks] == ["heading_1", "body", "body", "body"]


def test_a_caption_without_a_space_after_the_number_needs_review(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("图1-1整体流程"), plain("表1-1 统计"))
    assert [(b.role, b.confidence) for b in s.blocks[1:]] == [("figure_caption", 0.7), ("table_caption", 0.9)]


def test_references_with_and_without_hand_typed_numbers(tmp_path):
    numbered = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
    s = tiny(tmp_path, plain("参考文献"), plain("[1] 张三. 论文[J]. 期刊, 2020."), plain("王五. 自动编号的条目[J]. 期刊, 2021.", extra_ppr=numbered),
             plain("续行内容比较长的一行文字没有编号"))
    assert [(b.role, b.confidence) for b in s.blocks] == [("references_heading", 0.95), ("reference_item", 0.95),
                                                           ("reference_item", 0.85), ("reference_item", 0.7)]


def test_keywords_need_a_colon_outside_the_abstract_and_english_keywords_are_found(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("关键词的选取很重要，应当准确。"),
             plain("关键词：深度学习"), plain("Keywords: deep learning"))
    assert [b.role for b in s.blocks[1:]] == ["body", "keywords", "keywords_en"]


def test_appendix_declaration_and_acknowledgement_titles(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("附录 B：补充数据"), plain("内容。"), plain("致谢"), plain("感谢。"),
             plain("学位论文版权使用授权书"), plain("授权内容。"))
    assert [b.role for b in s.blocks] == ["heading_1", "appendix_heading", "body", "acknowledgement", "body", "discard", "discard"]


def test_a_one_line_formula_with_or_without_a_number_is_an_equation_and_inline_math_is_body(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"),
             para([tab() + omath() + tab() + run("(3-1)")], ppr=""), para([tab() + omath()], ppr=""),
             para([run("其中变量") + omath() + run("为输入。")], messy=False))
    assert [(b.role, b.confidence) for b in s.blocks[1:]] == [("equation", 0.95), ("equation", 0.9), ("body", 0.9)]


def test_an_embedded_object_that_is_not_an_equation_is_a_figure(tmp_path):
    visio = '<w:r><w:object><o:OLEObject ProgID="Visio.Drawing.15"/></w:object></w:r>'
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), para([visio], ppr=""))
    assert [(b.role, b.text) for b in s.blocks[1:]] == [("figure", "[对象]")]


def test_a_one_row_table_with_a_formula_and_a_number_is_an_equation(tmp_path):
    cell = lambda inner: f"<w:tc><w:p>{inner}</w:p></w:tc>"  # noqa: E731
    table = f'<w:tbl><w:tblPr/><w:tblGrid/><w:tr>{cell("")}{cell(omath())}{cell(run("(2-1)"))}</w:tr></w:tbl>'
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), table)
    assert (s.blocks[1].kind, s.blocks[1].role) == ("table", "equation")


def test_a_body_level_toc_content_control_is_discarded_but_another_one_is_refused(tmp_path):
    toc = _SDT.replace("<w:alias", '<w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj><w:alias')
    s = tiny(tmp_path, toc, plain("第1章 绪论", style="Heading1"))
    assert [b.role for b in s.blocks] == ["discard", "heading_1"]
    with pytest.raises(UnsupportedDocxError, match="内容控件"):
        tiny(tmp_path, _SDT, name="u.docx")


def test_a_paragraph_with_a_comment_anchor_but_no_text_is_not_thrown_away(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), '<w:p><w:commentRangeStart w:id="0"/><w:commentRangeEnd w:id="0"/></w:p>', "<w:p/>")
    assert [(b.role, b.confidence) for b in s.blocks[1:]] == [("body", 0.7), ("discard", 0.95)]


def test_tracked_changes_stop_analyze_before_any_file_is_written(make_draft, tmp_path):
    with pytest.raises(RevisionError):
        analyze_docx(make_draft("revisions"), tmp_path / "s.json")
    assert not (tmp_path / "s.json").exists()


def test_analyze_refuses_to_write_over_the_draft(make_draft):
    draft = make_draft()
    with pytest.raises(BuildError, match="覆盖原文件"):
        analyze_docx(draft, draft)


def test_problem_drafts_are_analyzed_with_notices(make_draft, tmp_path):
    analysis = analyze_docx(make_draft("heading_citation"), tmp_path / "s.json")
    assert any("标题" in n and "引用" in n for n in analysis.notices)
    analysis = analyze_docx(make_draft("no_abstract", name="n.docx"), tmp_path / "s2.json")
    assert [n for n in analysis.notices if n.startswith("没有识别到")] == [
        "没有识别到摘要。", "没有识别到关键词。", "没有识别到ABSTRACT。", "没有识别到KEYWORDS。"]
    analysis = analyze_docx(make_draft("textbox", name="t.docx"), tmp_path / "s3.json")
    assert any("文本框" in n for n in analysis.notices)


def test_the_short_line_under_a_stand_alone_appendix_label_is_the_appendix_title(tmp_path):
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("附录A"), plain("网络结构参数"), plain("各层的参数见下表。"),
             plain("附录B 补充数据"), plain("这一行是正文。"))
    assert [(b.role, b.confidence) for b in s.blocks[1:]] == [
        ("appendix_heading", 0.95), ("appendix_title", 0.85), ("body", 0.9), ("appendix_heading", 0.95), ("body", 0.9)]
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), plain("附录A"), plain("第2章 不是附录标题", style="Heading1"), name="b.docx")
    assert [b.role for b in s.blocks[1:]] == ["appendix_heading", "heading_1"]


def test_font_size_and_bold_only_ever_give_a_low_confidence_heading(tmp_path):
    sized = lambda size, text: f'<w:p><w:r><w:rPr><w:sz w:val="{size}"/></w:rPr><w:t>{text}</w:t></w:r></w:p>'  # noqa: E731
    s = tiny(tmp_path, plain("第1章 绪论", style="Heading1"), sized(36, "引言部分"), sized(30, "研究思路"),
             para([run("需要注意", b=True, messy=False)], messy=False), sized(36, "字很大但是一整句话。"),
             sized(36, "这一行字很大，而且很长很长很长很长很长很长很长很长很长很长很长很长很长很长，所以不会是标题"))
    assert [(b.role, b.confidence) for b in s.blocks[1:]] == [
        ("heading_1", 0.5), ("heading_2", 0.5), ("heading_3", 0.4), ("body", 0.9), ("body", 0.9)]
    assert [b.text for b in s.needs_review()] == ["引言部分", "研究思路", "需要注意"]
```

- [ ] **Step 2: 运行，确认失败**

Run: `uv run pytest tests/word_draft/test_analyzer.py -q`
Expected: FAIL：收集阶段 `ModuleNotFoundError: No module named 'thesis_format.analyze.docx_analyzer'`。

- [ ] **Step 3: 写实现**

```python path=src/thesis_format/analyze/docx_analyzer.py
"""Word draft -> blocks with roles -> structure.json (spec 6.1).

Rules, in the order of priority: (1) an applied heading style or outline level, (2) a numbering
pattern (第1章, 1.1, 1.1.1, 图1-1, 表1-1, [n] after the reference heading), (3) a fixed title name
(摘要, ABSTRACT, 关键词, 目录, 结论, 参考文献, 附录, 致谢, 主要符号说明), (4) font size and bold, which
only ever gives a low confidence. Everything before the first "摘要", "ABSTRACT" or "目录" title is
the cover and is discarded; so are the old table of contents and the old declaration page.
"""
from __future__ import annotations

import os
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

from docx import Document
from lxml import etree

from thesis_format.analyze import docx_patterns as pat
from thesis_format.analyze.docx_preflight import UnsupportedDocxError, find_textboxes, preflight
from thesis_format.analyze.docx_reader import (
    MC, W, StyleIndex, body_blocks, formula_children, has_visible_content, heading_level,
    in_textbox, is_formula_object, norm, para_text, paragraph_style_id, runs_of,
)
from thesis_format.errors import refuse_overwrite
from thesis_format.layout.citations import CITATION_RE
from thesis_format.structure import Block, Options, Structure, save_structure, sha256_of

#: an sdt (content control) that holds one of these gallery parts is a generated page, not content
_DISCARDABLE_GALLERIES = {"table of contents", "cover pages"}
_SHORT = 40  # characters: the longest text a font-only heading hint can be


@dataclass
class Classified:
    role: str
    confidence: float


@dataclass
class DocxAnalysis:
    structure: Structure
    notices: list[str] = field(default_factory=list)


def _short(text: str, limit: int = 60) -> str:
    text = " ".join(text.split())
    return text if len(text) <= limit else text[: limit - 1] + "…"


# ----- small facts about one paragraph -----------------------------------------------------------

def _style_name(p: etree._Element, styles: StyleIndex) -> str:
    return styles.name(paragraph_style_id(p)).lower()


def _has_numpr(p: etree._Element) -> bool:
    return p.find(f"{W}pPr/{W}numPr") is not None


def _has_picture(p: etree._Element) -> bool:
    for tag in (W + "drawing", W + "pict"):
        for node in p.iter(tag):
            if in_textbox(node) or any(a.tag == MC + "Fallback" for a in node.iterancestors()):
                continue
            if next(node.iter(W + "txbxContent"), None) is not None:
                continue  # a text box, not a picture
            if node.getparent().tag == W + "object":
                continue  # the preview of an OLE object
            return True
    # an embedded object that is not an equation (a Visio or Excel drawing) is a picture too
    return any(not is_formula_object(run) for run in p.iter(W + "r") if run.find(W + "object") is not None)


def _has_comment_anchor(p: etree._Element) -> bool:
    return any(next(p.iter(W + tag), None) is not None for tag in ("commentRangeStart", "commentRangeEnd", "commentReference"))


def _is_bold(p: etree._Element, styles: StyleIndex) -> bool:
    runs = [r for r in runs_of(p) if "".join(r.itertext()).strip()]
    if runs:
        return all(r.find(f"{W}rPr/{W}b") is not None for r in runs)
    return styles.run_property(paragraph_style_id(p), "b") is not None


def _font_half_points(p: etree._Element, styles: StyleIndex) -> Optional[int]:
    for r in runs_of(p):
        size = r.find(f"{W}rPr/{W}sz")
        if size is not None:
            return int(size.get(W + "val", "0"))
    size = styles.run_property(paragraph_style_id(p), "sz")
    return int(size.get(W + "val", "0")) if size is not None else None


def _formula_and_number(p: etree._Element) -> Optional[bool]:
    """None when ``p`` is not a one-line formula; else whether a number stands next to it.

    A formula paragraph holds formula nodes and nothing but blanks, tabs and an optional number.
    """
    if not formula_children(p):
        return None
    rest = norm(para_text(p))
    if not rest:
        return False
    return True if pat.EQUATION_NUMBER_RE.match(rest) else None


def _is_toc_entry(p: etree._Element, styles: StyleIndex) -> bool:
    """An entry of an old list of contents: a TOC style, a hand-made line with a page number, or a blank."""
    if _style_name(p, styles).startswith(("toc ", "table of figures", "目录", "图表目录")):
        return True
    return not has_visible_content(p) or bool(pat.TOC_LINE_RE.match(para_text(p).strip()))


# ----- TOC fields ---------------------------------------------------------------------------------

def _toc_field_members(blocks: list[etree._Element]) -> tuple[set[int], bool]:
    """Positions of the blocks that lie inside a TOC field, and whether a TOC field was left open."""
    members: set[int] = set()
    stack: list[dict] = []
    for pos, block in enumerate(blocks):
        if block.tag != W + "p":
            continue
        for node in block.iter(W + "fldChar", W + "instrText", W + "fldSimple"):
            if node.tag == W + "fldSimple":
                if node.get(W + "instr", "").lstrip().upper().startswith("TOC"):
                    members.add(pos)
            elif node.tag == W + "instrText":
                if stack:
                    stack[-1]["instr"] += node.text or ""
            else:
                kind = node.get(W + "fldCharType")
                if kind == "begin":
                    stack.append({"instr": "", "start": pos})
                elif kind == "end" and stack:
                    field_ = stack.pop()
                    if field_["instr"].lstrip().upper().startswith("TOC"):
                        members.update(range(field_["start"], pos + 1))
    open_toc = any(f["instr"].lstrip().upper().startswith("TOC") for f in stack)
    return members, open_toc


# ----- the classifier -------------------------------------------------------------------------------

class _Classifier:
    def __init__(self, doc, blocks: list[etree._Element]):
        self.blocks = blocks
        self.styles = StyleIndex(doc.styles.element)
        self.toc_members, self.open_toc = _toc_field_members(blocks)
        self.section: Optional[str] = None  # abstract | abstract_en | references | appendix | symbols
        self.mode: Optional[str] = None  # "toc" | "decl": a region that is being discarded
        self.previous_role = ""
        self.expect_appendix_title = False  # "附录A" stood alone: the next short line is the appendix title

    # -- titles that stand alone
    def _title_key(self, p: etree._Element) -> str:
        text = norm(para_text(p))
        if not text or len(text) > 12:
            return ""
        low = text.lower()
        if text in pat.ABSTRACT_TITLES:
            return "abstract"
        if low in pat.ABSTRACT_EN_TITLES:
            return "abstract_en"
        if text in pat.LIST_TITLES:
            return "list"
        if text in pat.DECLARATION_TITLES:
            return "declaration"
        if text in pat.SYMBOL_TITLES:
            return "symbols"
        chapter = pat.CHAPTER_RE.match(para_text(p).strip())
        core = norm(chapter.group(2)) if chapter else text
        if core in pat.CONCLUSION_TITLES:
            return "conclusion"
        if text in pat.REFERENCE_TITLES:
            return "references"
        if text in pat.ACKNOWLEDGEMENT_TITLES:
            return "acknowledgement"
        if pat.APPENDIX_RE.match(para_text(p).strip()):
            return "appendix"
        return ""

    def _is_hard_title(self, p: etree._Element) -> bool:
        key = self._title_key(p)
        if key in ("abstract", "abstract_en", "conclusion", "references", "acknowledgement", "appendix", "symbols"):
            return True
        return bool(pat.CHAPTER_RE.match(para_text(p).strip())) or heading_level(p, self.styles) == 1

    # -- anchor of the cover
    def cover_end(self) -> tuple[int, float]:
        """Position of the first "摘要" / "ABSTRACT" / "目录" title; everything before it is the cover.

        Without such a title the first "第N章" line ends the cover, with a low confidence.
        """
        for pos, block in enumerate(self.blocks):
            if block.tag == W + "p" and pos not in self.toc_members \
                    and self._title_key(block) in ("abstract", "abstract_en", "list"):
                return pos, 0.9
        for pos, block in enumerate(self.blocks):
            if block.tag == W + "p" and pos not in self.toc_members and pat.chapter_number(para_text(block)) is not None:
                return pos, 0.6
        return 0, 1.0

    # -- main entry
    def classify(self) -> list[Classified]:
        start, cover_confidence = self.cover_end()
        out: list[Classified] = [Classified("discard", cover_confidence)] * start
        for pos in range(start, len(self.blocks)):
            result = self._one(pos)
            out.append(result)
            self.previous_role = result.role
        return out

    def _one(self, pos: int) -> Classified:
        block = self.blocks[pos]
        if block.tag == W + "sdt":
            return self._sdt(pos, block)
        if pos in self.toc_members:
            return Classified("discard", 0.9)
        if block.tag == W + "tbl":
            return self._table(block)
        p = block
        key = self._title_key(p)
        if key == "list":
            self.mode, self.section = "toc", None
            return Classified("discard", 0.95)
        if key == "declaration":
            self.mode, self.section = "decl", None
            return Classified("discard", 0.9)
        if self.mode == "toc":
            if _is_toc_entry(p, self.styles):
                return Classified("discard", 0.9)
            self.mode = None
        if self.mode == "decl":
            if not self._is_hard_title(p):
                return Classified("discard", 0.9)
            self.mode = None
        return self._paragraph(p, key)

    def _sdt(self, pos: int, sdt: etree._Element) -> Classified:
        gallery = sdt.find(f"{W}sdtPr/{W}docPartObj/{W}docPartGallery")
        if gallery is not None and gallery.get(W + "val", "").lower() in _DISCARDABLE_GALLERIES:
            return Classified("discard", 0.9)
        raise UnsupportedDocxError(
            f"第 {pos + 1} 个块是内容控件（w:sdt），程序没法安全地处理它。"
            "请在 Word 或 WPS 里右键它，选「删除内容控件」（保留内容），保存后重新运行。"
        )

    def _table(self, tbl: etree._Element) -> Classified:
        if self.previous_role == "heading_1" and self.section == "symbols":
            self.section = None
            return Classified("symbol_table", 0.9)
        rows = tbl.findall(W + "tr")
        cells = [c for r in rows for c in r.findall(W + "tc")]
        if len(rows) == 1 and 2 <= len(cells) <= 3:
            paragraphs = [p for c in cells for p in c.findall(W + "p")]
            formulas = [p for p in paragraphs if formula_children(p)]
            rest = norm("".join(para_text(p) for p in paragraphs))
            if formulas and (not rest or pat.EQUATION_NUMBER_RE.match(rest)):
                return Classified("equation", 0.85)
        return Classified("table", 0.95)

    # -- one paragraph
    def _paragraph(self, p: etree._Element, key: str) -> Classified:
        text = para_text(p).strip()
        style_level = heading_level(p, self.styles)
        if not has_visible_content(p):
            return Classified("body", 0.7) if _has_comment_anchor(p) else Classified("discard", 0.95)
        if _has_picture(p) and not text:
            return Classified("figure", 0.9)
        if _has_picture(p) and text:
            return Classified("body", 0.5)
        numbered_formula = _formula_and_number(p)
        if numbered_formula is not None:
            return Classified("equation", 0.95 if numbered_formula else 0.9)
        if self.expect_appendix_title:
            self.expect_appendix_title = False
            title = self._appendix_title(key, text)
            if title:
                return title
        special = self._special(p, key, text)
        if special:
            return special
        if self.section == "references":
            return self._reference(p, text, style_level)
        heading = self._heading(p, text, style_level)
        if heading:
            return heading
        caption = self._caption(p, text)
        if caption:
            return caption
        if self.section in ("abstract", "abstract_en"):
            return Classified(self.section, 0.9)
        if pat.LIST_ITEM_RE.match(text) or _has_numpr(p) or _style_name(p, self.styles).startswith("list"):
            return Classified("list_item", 0.9 if pat.LIST_ITEM_RE.match(text) else 0.85)
        hint = self._font_hint(p, text)
        return hint or Classified("body", 0.9)

    def _special(self, p: etree._Element, key: str, text: str) -> Optional[Classified]:
        if key in ("abstract", "abstract_en"):
            self.section = key
            return Classified("discard", 0.95)  # the title is generated again from the profile
        in_abstract = self.section in ("abstract", "abstract_en")
        has_colon = any(c in text[:12] for c in ":：")
        if pat.KEYWORDS_RE.match(text) and (in_abstract or has_colon) and len(text) < 200:
            self.section = None
            return Classified("keywords", 0.95)
        if pat.KEYWORDS_EN_RE.match(text) and (in_abstract or has_colon) and len(text) < 300:
            self.section = None
            return Classified("keywords_en", 0.95)
        simple = {"conclusion": "conclusion", "references": "references_heading",
                  "acknowledgement": "acknowledgement", "appendix": "appendix_heading", "symbols": "heading_1"}
        if key in simple:
            self.section = {"references": "references", "appendix": "appendix", "symbols": "symbols"}.get(key)
            self.expect_appendix_title = key == "appendix" and not pat.APPENDIX_RE.match(text).group(2).strip()
            return Classified(simple[key], 0.95)
        return None

    def _appendix_title(self, key: str, text: str) -> Optional[Classified]:
        """The line under a stand-alone "附录A": short, no sentence punctuation, not a numbered heading."""
        numbered = pat.CHAPTER_RE.match(text) or pat.SECTION_RE.match(text)
        if key or numbered or len(text) > _SHORT or text.endswith(tuple(pat.SENTENCE_END)):
            return None
        return Classified("appendix_title", 0.85)

    def _heading(self, p: etree._Element, text: str, style_level: Optional[int]) -> Optional[Classified]:
        numbered = None
        if len(text) <= 80 and not text.endswith(tuple(pat.SENTENCE_END)):
            sub, sec = pat.SUBSECTION_RE.match(text), pat.SECTION_RE.match(text)
            if pat.CHAPTER_RE.match(text):
                numbered = 1
            elif sub and sub.group(4):
                numbered = 3
            elif sec and sec.group(3) and not sec.group(3)[:1].isdigit():
                numbered = 2
        if numbered:
            self.section = None
            agrees = style_level == numbered
            return Classified(f"heading_{numbered}", 0.97 if agrees else (0.9 if style_level is None else 0.6))
        if style_level:
            self.section = None
            level = min(style_level, 3)
            return Classified(f"heading_{level}", 0.95 if style_level <= 3 and len(text) <= 80 else 0.6)
        return None

    def _caption(self, p: etree._Element, text: str) -> Optional[Classified]:
        match = pat.CAPTION_RE.match(text)
        named = _style_name(p, self.styles) in ("caption", "题注")
        if not match and not named:
            return None
        if match:
            role = "figure_caption" if match.group(1) == "图" else "table_caption"
        else:
            role = "figure_caption" if text.startswith("图") else "table_caption" if text.startswith("表") else ""
            if not role:
                return None
        sentence = text.endswith("。") or len(text) > 80
        if sentence and not named:
            return None
        if match and not match.group(4) and not named:
            return Classified(role, 0.7 if len(text) <= _SHORT else 0.5)
        return Classified(role, 0.95 if named else 0.9)

    def _reference(self, p: etree._Element, text: str, style_level: Optional[int]) -> Classified:
        heading = self._heading(p, text, style_level)  # a heading ends the reference list
        if heading:
            return heading
        if pat.REFERENCE_LABEL_RE.match(text):
            return Classified("reference_item", 0.95)
        return Classified("reference_item", 0.85 if _has_numpr(p) else 0.7)

    def _font_hint(self, p: etree._Element, text: str) -> Optional[Classified]:
        """Rule 4: a short line without sentence punctuation that is big or bold looks like a heading."""
        if len(text) > _SHORT or text.endswith(tuple(pat.SENTENCE_END)) or "\n" in text:
            return None
        size = _font_half_points(p, self.styles) or 0
        if size >= 32:
            return Classified("heading_1", 0.5)
        if size >= 28:
            return Classified("heading_2", 0.5)
        if _is_bold(p, self.styles):
            return Classified("heading_3", 0.4)
        return None


# ----- entry point ----------------------------------------------------------------------------------

def _table_text(tbl: etree._Element) -> str:
    first = tbl.find(W + "tr")
    cells = first.findall(W + "tc") if first is not None else []
    return " | ".join(para_text(c.find(W + "p")).strip() if c.find(W + "p") is not None else "" for c in cells)


def _collect_notices(doc, notices: list[str], blocks: list[etree._Element], structure_blocks: list[Block],
                     classifier: _Classifier) -> list[str]:
    if classifier.open_toc:
        notices.append("目录域没有结束（缺少 end 标记），按目录样式和页码格式识别旧目录，请核对被丢弃的部分。")
    for index in find_textboxes(doc):
        notices.append(f"第 {index} 个块里有文本框或形状，里面的文字不会套用格式，请在 WPS 里手动检查。")
    roles = {b.role for b in structure_blocks}
    for role, label in (("abstract", "摘要"), ("keywords", "关键词"), ("abstract_en", "ABSTRACT"),
                        ("keywords_en", "KEYWORDS")):
        if role not in roles:
            notices.append(f"没有识别到{label}。")
    for b in structure_blocks:
        text = para_text(blocks[b.index - 1]).strip() if b.kind == "paragraph" else ""
        if b.role in ("heading_1", "heading_2", "heading_3", "conclusion", "references_heading", "acknowledgement") \
                and CITATION_RE.search(text):
            notices.append(f"第 {b.index} 个块是标题，里面有引用标注，build 会报错，请先改掉：{text}")
    return notices


def analyze_docx(source: Path, output: Path) -> DocxAnalysis:
    refuse_overwrite(output, source)
    doc = Document(str(source))
    notices = preflight(doc)  # first: the roles of a draft with tracked changes mean nothing
    blocks = body_blocks(doc)
    classifier = _Classifier(doc, blocks)
    classified = classifier.classify()
    structure_blocks = []
    for n, (element, result) in enumerate(zip(blocks, classified), start=1):
        is_table = element.tag == W + "tbl"
        if is_table:
            text = _table_text(element)
        elif element.tag == W + "sdt":
            text = _short(" ".join(para_text(p) for p in element.iter(W + "p")))
        else:
            text = para_text(element, marks=True)
        structure_blocks.append(Block(
            id=n, kind="table" if is_table else "paragraph", index=n, role=result.role,
            text=_short(text), confidence=result.confidence,
        ))
    notices = _collect_notices(doc, notices, blocks, structure_blocks, classifier)
    output.parent.mkdir(parents=True, exist_ok=True)
    structure = Structure(
        source=Path(os.path.relpath(source.resolve(), output.resolve().parent)).as_posix(),
        sha256=sha256_of(source),
        options=Options(lists=["symbols"] if any(b.role == "symbol_table" for b in structure_blocks) else []),
        blocks=structure_blocks,
    )
    save_structure(structure, output)
    return DocxAnalysis(structure, notices)
```

- [ ] **Step 4: 运行，确认通过**

Run: `uv run pytest tests/word_draft/test_analyzer.py -q`
Expected: `28 passed`。

- [ ] **Step 5: 提交**

```bash
git add src/thesis_format/analyze/docx_analyzer.py \
  tests/word_draft/test_analyzer.py
git commit -m "feat(analyze): identify the role of every block of a Word draft" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 5: 就地改文字，引用标注设上标

build 要在不破坏段落里其他东西（图片、公式、书签、批注锚点、域）的前提下改文字，所以所有改文字的操作都按「段落可见文字的字符位置」定位，只动 `w:t`、`w:tab`、`w:br` 里的内容：

- `delete_range(p, start, end)`：删掉第 start 到 end 个字符；`insert_text_at_start`、`replace_text`。
- `plain_segments(p)`：把紧挨着的、只有一个 `w:t` 的 run 归成一段；`style_range(segment, lo, hi, apply)` 在段内按字符位置拆 run，再对覆盖的 run 做 `apply`。引用标注、关键词标签加粗都靠它。拆 run 是复制 run（连 `rPr` 一起），文字分成两半。

`superscript_citations(p)`：对每一段先把 run 的文字拼起来，用 P2 的 `split_citations`（正则和「`[0]` 不是引用」「`[3-1]` 倒序不是引用」等规则都在那里）找标注，再拆 run、设 `vertAlign=superscript`；原来已经是上标的不动（不拆，不计数）；中间隔着制表符、域、书签的不拼在一起。

**Files:**
- Create: `src/thesis_format/build/docx_text.py`
- Create: `src/thesis_format/build/docx_citations.py`
- Create: `tests/word_draft/test_text_and_citations.py`
- Test: `tests/word_draft/test_text_and_citations.py`

- [ ] **Step 1: 写失败的测试**

```python path=tests/word_draft/test_text_and_citations.py
import pytest
from docx.oxml import parse_xml
from docx_samples import NS

from thesis_format.analyze.docx_reader import W, para_text
from thesis_format.build.docx_citations import has_citation, superscript_citations
from thesis_format.build.docx_text import delete_range, insert_text_at_start, plain_segments, replace_text, set_bold, style_range


def paragraph(*runs: str):
    return parse_xml(f"<w:wrapper {NS}><w:p><w:pPr><w:pStyle w:val='X'/></w:pPr>{''.join(runs)}</w:p></w:wrapper>")[0]


def r(text: str, rpr: str = "") -> str:
    return f'<w:r>{f"<w:rPr>{rpr}</w:rPr>" if rpr else ""}<w:t>{text}</w:t></w:r>'


def marks(p) -> list[tuple[str, str]]:
    """(text, "sup" | "") per run."""
    out = []
    for run in p.iter(W + "r"):
        sup = run.find(f"{W}rPr/{W}vertAlign") is not None
        out.append(("".join(t.text for t in run.iter(W + "t")), "sup" if sup else ""))
    return out


# ----- text editing ----------------------------------------------------------------------------

def test_delete_range_across_runs_keeps_the_rest_and_drops_emptied_runs():
    p = paragraph(r("第"), r("1章"), r("  绪论"))
    delete_range(p, 0, 5)
    assert para_text(p) == "绪论" and len(list(p.iter(W + "r"))) == 1


def test_delete_range_counts_a_tab_as_one_character_and_leaves_objects_alone():
    p = paragraph('<w:r><w:t>1.1</w:t></w:r><w:r><w:tab/></w:r><w:r><w:drawing/></w:r>', r("背景"))
    delete_range(p, 0, 4)
    assert para_text(p) == "背景" and p.find(f".//{W}drawing") is not None


def test_insert_text_goes_right_after_the_paragraph_properties():
    p = paragraph(r("正文"))
    insert_text_at_start(p, "第1章  ")
    assert para_text(p) == "第1章  正文" and p[0].tag == W + "pPr"


def test_replace_text_keeps_bookmarks():
    p = paragraph('<w:bookmarkStart w:id="1" w:name="b"/>', r("致  谢"), '<w:bookmarkEnd w:id="1"/>')
    replace_text(p, "致谢")
    assert para_text(p) == "致谢" and p.find(W + "bookmarkStart") is not None and p.find(W + "bookmarkEnd") is not None


def test_style_range_splits_runs_at_the_edges():
    p = paragraph(r("关键词：深度学习"))
    (segment,) = plain_segments(p)
    assert style_range(segment, 0, 4, set_bold) == 1
    assert [(t, bool(run.find(f"{W}rPr/{W}b") is not None)) for run in p.iter(W + "r")
            for t in ["".join(x.text for x in run.iter(W + "t"))]] == [("关键词：", True), ("深度学习", False)]


# ----- citation marks --------------------------------------------------------------------------

def test_a_mark_in_one_run_is_split_out_and_made_superscript():
    p = paragraph(r("方法[1]，效果"))
    assert superscript_citations(p) == 1
    assert marks(p) == [("方法", ""), ("[1]", "sup"), ("，效果", "")]


def test_a_mark_spread_over_runs_is_joined_before_matching():
    p = paragraph(r("提出", "<w:b/>"), r("[2"), r(","), r("3]"), r("。"))
    assert superscript_citations(p) == 3
    assert marks(p) == [("提出", ""), ("[2", "sup"), (",", "sup"), ("3]", "sup"), ("。", "")]
    assert p.find(f".//{W}b") is not None  # the neighbour keeps its bold


def test_the_run_properties_of_a_split_run_are_kept_and_the_superscript_goes_last():
    p = paragraph(r("已有[12]提出", "<w:b/><w:i/><w:lang w:val='en-US'/>"))
    superscript_citations(p)
    mark_run = [x for x in p.iter(W + "r") if x.find(f"{W}rPr/{W}vertAlign") is not None][0]
    assert [c.tag.split("}")[1] for c in mark_run.find(W + "rPr")] == ["b", "i", "vertAlign", "lang"]


@pytest.mark.parametrize("text, marked", [
    ("见文献[1,3-5]。", ["[1,3-5]"]),
    ("见[1，3–5]", ["[1，3–5]"]),
    ("引用[1]15-19页", ["[1]15-19"]),
    ("共[1][2]两处", ["[1][2]"]),
    ("数组a[0]和范围[3-1]不是引用", []),
])
def test_matching_follows_the_citation_rules_of_the_markdown_path(text, marked):
    p = paragraph(r(text))
    superscript_citations(p)
    assert [t for t, flag in marks(p) if flag] == marked
    assert para_text(p) == text


def test_a_mark_that_is_already_superscript_is_left_alone():
    p = paragraph(r("[1]", "<w:vertAlign w:val='superscript'/>"))
    assert superscript_citations(p) == 0
    assert marks(p) == [("[1]", "sup")]


def test_runs_with_other_content_break_a_segment():
    p = paragraph(r("[1"), '<w:r><w:tab/></w:r>', r("]"))
    assert superscript_citations(p) == 0  # "[1" + tab + "]" is not one mark


def test_has_citation():
    assert has_citation("研究背景[1]") and not has_citation("研究背景")
```

- [ ] **Step 2: 运行，确认失败**

Run: `uv run pytest tests/word_draft/test_text_and_citations.py -q`
Expected: FAIL：收集阶段 `ModuleNotFoundError: No module named 'thesis_format.build.docx_citations'`。

- [ ] **Step 3: 写实现**

```python path=src/thesis_format/build/docx_text.py
"""Edit the text of a paragraph while keeping everything else in it (runs, objects, bookmarks, comment anchors).

Offsets count characters of :func:`thesis_format.analyze.docx_reader.para_text`: a tab or a line
break is one character. Only run contents are touched; elements that are not text stay where they are.
"""
from __future__ import annotations

from lxml import etree

import copy

from thesis_format.analyze.docx_reader import W, runs_of, text_items
from thesis_format.layout.xmlutil import el, text_run

_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def set_text(t: etree._Element, text: str) -> None:
    t.text = text
    t.set(_XML_SPACE, "preserve")


def delete_range(p: etree._Element, start: int, end: int) -> None:
    """Remove the characters ``start <= i < end`` of the paragraph text."""
    emptied: list[etree._Element] = []
    pos = 0
    for node, text in text_items(p):
        lo, hi = pos, pos + len(text)
        pos = hi
        if hi <= start or lo >= end:
            continue
        run = node.getparent()
        if node.tag == W + "t":
            set_text(node, text[: max(0, start - lo)] + text[min(len(text), end - lo):])
        else:
            run.remove(node)
        emptied.append(run)
    for run in emptied:
        if run.getparent() is not None and not _has_content(run):
            run.getparent().remove(run)


def _has_content(run: etree._Element) -> bool:
    for child in run:
        if child.tag == W + "rPr":
            continue
        if child.tag == W + "t" and not (child.text or ""):
            continue
        return True
    return False


def insert_text_at_start(p: etree._Element, text: str) -> etree._Element:
    """A new plain run at the very start of the paragraph content (after ``w:pPr``)."""
    run = text_run(text)
    ppr = p.find(W + "pPr")
    if ppr is None:
        p.insert(0, run)
    else:
        ppr.addnext(run)
    return run


def replace_text(p: etree._Element, new_text: str) -> None:
    """Make the paragraph read ``new_text``; objects, bookmarks and comment anchors stay."""
    delete_range(p, 0, len("".join(text for _, text in text_items(p))))
    insert_text_at_start(p, new_text)


def is_plain_text_run(run: etree._Element) -> bool:
    content = [c for c in run if c.tag != W + "rPr"]
    return len(content) == 1 and content[0].tag == W + "t"


def run_text(run: etree._Element) -> str:
    return run.find(W + "t").text or ""


def plain_segments(p: etree._Element) -> list[list[etree._Element]]:
    """Runs of plain text that follow each other directly (no other element in between)."""
    segments: list[list[etree._Element]] = []
    current: list[etree._Element] = []
    for run in runs_of(p):
        if not is_plain_text_run(run):
            current = []
            continue
        if current and run.getprevious() is current[-1]:
            current.append(run)
        else:
            current = [run]
            segments.append(current)
    return segments


def split_segment(segment: list[etree._Element], offset: int) -> None:
    """Make ``offset`` a run boundary of the segment (splitting a run when it falls inside one)."""
    pos = 0
    for n, run in enumerate(segment):
        text = run_text(run)
        if pos < offset < pos + len(text):
            right = copy.deepcopy(run)
            set_text(run.find(W + "t"), text[: offset - pos])
            set_text(right.find(W + "t"), text[offset - pos:])
            run.addnext(right)
            segment.insert(n + 1, right)
            return
        pos += len(text)


def style_range(segment: list[etree._Element], lo: int, hi: int, apply) -> int:
    """Call ``apply(run)`` on the runs that cover ``lo <= i < hi`` of the segment, splitting runs at the edges."""
    split_segment(segment, lo)
    split_segment(segment, hi)
    pos, count = 0, 0
    for run in segment:
        length = len(run_text(run))
        if lo <= pos and pos + length <= hi and length:
            count += 1 if apply(run) else 0
        pos += length
    return count


def set_bold(run: etree._Element) -> bool:
    """Bold on (``w:b`` and ``w:bCs`` right after ``w:rStyle``); False when the run already is bold."""
    rpr = run.find(W + "rPr")
    if rpr is None:
        rpr = el("rPr")
        run.insert(0, rpr)
    if rpr.find(W + "b") is not None:
        return False
    anchor = rpr.find(W + "rStyle")
    marks = [el("b"), el("bCs")]
    for mark in reversed(marks):
        if anchor is None:
            rpr.insert(0, mark)
        else:
            anchor.addnext(mark)
    return True
```

```python path=src/thesis_format/build/docx_citations.py
"""Set the citation marks ``[1]``, ``[1,3-5]``, ``[1]15-19`` of a Word paragraph as superscript.

A mark can be split over several runs ("[2" + "," + "3]"), so the text of neighbouring plain runs
is joined before it is matched; then the runs are split at the edges of each mark. Marks that are
already superscript stay as they are. The matching itself is ``layout.citations.split_citations``,
the same function the Markdown path uses.
"""
from __future__ import annotations

from lxml import etree

from thesis_format.analyze.docx_reader import W
from thesis_format.build.docx_text import plain_segments, run_text, style_range
from thesis_format.layout.citations import CITATION_RE, split_citations
from thesis_format.layout.xmlutil import el

#: ``w:rPr`` children that come after ``w:vertAlign`` in the schema sequence
_AFTER_VERT_ALIGN = {"rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath"}


def has_citation(text: str) -> bool:
    return CITATION_RE.search(text) is not None


def set_vert_align(run: etree._Element, value: str) -> None:
    rpr = run.find(W + "rPr")
    if rpr is None:
        rpr = el("rPr")
        run.insert(0, rpr)
    for old in rpr.findall(W + "vertAlign"):
        rpr.remove(old)
    mark = el("vertAlign", val=value)
    for child in rpr:
        if etree.QName(child).localname in _AFTER_VERT_ALIGN:
            child.addprevious(mark)
            return
    rpr.append(mark)


def _make_superscript(run: etree._Element) -> bool:
    """Set the run as superscript; False (no change) when it already is."""
    mark = run.find(f"{W}rPr/{W}vertAlign")
    if mark is not None and mark.get(W + "val") == "superscript":
        return False
    set_vert_align(run, "superscript")
    return True


def superscript_citations(p: etree._Element) -> int:
    """Set every citation mark of the paragraph as superscript; return how many runs changed."""
    changed = 0
    for segment in plain_segments(p):
        text = "".join(run_text(r) for r in segment)
        pos = 0
        ranges = []
        for piece, is_mark in split_citations(text):
            if is_mark:
                ranges.append((pos, pos + len(piece)))
            pos += len(piece)
        for lo, hi in ranges:
            changed += style_range(segment, lo, hi, _make_superscript)
    return changed
```

- [ ] **Step 4: 运行，确认通过**

Run: `uv run pytest tests/word_draft/test_text_and_citations.py -q`
Expected: `16 passed`。

- [ ] **Step 5: 提交**

```bash
git add src/thesis_format/build/docx_text.py \
  src/thesis_format/build/docx_citations.py \
  tests/word_draft/test_text_and_citations.py
git commit -m "feat(build): edit paragraph text in place and set citation marks as superscript" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 6: 换样式表，清直接格式，处理包

这个任务是 build 的「清理」那一半：

- `docx_clean.replace_styles(doc, profile)`：保存初稿样式，调 P2 的 `build_styles` 写配置的整张样式表，再把初稿里配置没有定义的样式放回去（去主题字体，`basedOn`、`next`、`link` 改指向新样式表里的 id，指向已删除样式的去掉）。返回 `StyleMap`：原来的样式 id 对应新样式表里的哪个 id，以及 run 上能保留哪些字符样式。
- `clean_paragraph`、`clean_run`、`remove_page_breaks`、`clean_note_part`、`fix_numbering`：见「在副本上做的修改」。
- `docx_package`：`drop_old_parts`（旧页眉页脚和 `stylesWithEffects`）、`drop_unreferenced_relationships`、`verify_package`。

**Files:**
- Create: `src/thesis_format/build/docx_clean.py`
- Create: `src/thesis_format/build/docx_package.py`
- Create: `tests/word_draft/test_clean.py`
- Create: `tests/word_draft/test_package.py`
- Test: `tests/word_draft/test_clean.py`
- Test: `tests/word_draft/test_package.py`

- [ ] **Step 1: 写失败的测试**

```python path=tests/word_draft/test_clean.py
from docx import Document
from docx.oxml import parse_xml
from docx_samples import NS, _fresh_document

from thesis_format.analyze.docx_reader import W
from thesis_format.build.docx_clean import StyleMap, clean_note_part, clean_paragraph, clean_run, replace_styles
from thesis_format.layout.styles import STYLE_IDS
from thesis_format.profile import load_profile


def el(xml: str):
    return parse_xml(f"<w:wrapper {NS}>{xml}</w:wrapper>")[0]


def children(node) -> list[str]:
    return [c.tag.split("}")[1] for c in node]


def style_map(**ids) -> StyleMap:
    names = {"a3": "hyperlink", "fn": "footnote reference", "x": "red text"}
    return StyleMap(ids={"a3": "Hyperlink", "fn": "FootnoteReference", "x": "x"}, names=names,
                    final_ids={"Hyperlink", "FootnoteReference", "x"})


# ----- runs ------------------------------------------------------------------------------------

def test_a_run_keeps_only_what_carries_meaning_and_in_schema_order():
    run = el('<w:r><w:rPr><w:rFonts w:ascii="Arial" w:asciiTheme="majorHAnsi"/><w:b/><w:bCs/><w:i/><w:color w:val="FF0000"/>'
             '<w:sz w:val="40"/><w:u w:val="single"/><w:vertAlign w:val="subscript"/><w:lang w:val="en-US"/></w:rPr><w:t>x</w:t></w:r>')
    clean_run(run, style_map())
    assert children(run.find(W + "rPr")) == ["b", "bCs", "i", "u", "vertAlign"]


def test_a_false_bold_and_an_underline_of_none_and_a_baseline_alignment_are_dropped():
    run = el('<w:r><w:rPr><w:b w:val="0"/><w:i w:val="false"/><w:u w:val="none"/><w:vertAlign w:val="baseline"/></w:rPr><w:t>x</w:t></w:r>')
    clean_run(run, style_map())
    assert run.find(W + "rPr") is None


def test_character_styles_are_mapped_by_name_and_unknown_ones_are_dropped():
    link = el('<w:r><w:rPr><w:rStyle w:val="a3"/><w:color w:val="0000FF"/></w:rPr><w:t>x</w:t></w:r>')
    clean_run(link, style_map())
    assert link.find(f"{W}rPr/{W}rStyle").get(W + "val") == "Hyperlink" and len(link.find(W + "rPr")) == 1
    red = el('<w:r><w:rPr><w:rStyle w:val="x"/></w:rPr><w:t>x</w:t></w:r>')
    clean_run(red, style_map())
    assert red.find(W + "rPr") is None


def test_note_marks_always_get_the_footnote_reference_style():
    run = el('<w:r><w:rPr><w:vertAlign w:val="superscript"/><w:sz w:val="40"/></w:rPr><w:footnoteReference w:id="1"/></w:r>')
    clean_run(run, style_map())
    assert children(run.find(W + "rPr")) == ["rStyle"] and run.find(f"{W}rPr/{W}rStyle").get(W + "val") == "FootnoteReference"


# ----- paragraphs ------------------------------------------------------------------------------

def test_a_paragraph_keeps_its_style_and_optionally_its_list_reference_and_loses_page_breaks():
    xml = ('<w:p><w:pPr><w:pStyle w:val="Old"/><w:keepNext/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr>'
           '<w:spacing w:line="360"/><w:jc w:val="center"/><w:rPr><w:b/></w:rPr><w:sectPr/></w:pPr>'
           '<w:r><w:br w:type="page"/></w:r><w:r><w:rPr><w:sz w:val="30"/></w:rPr><w:t>字</w:t></w:r></w:p>')
    p = el(xml)
    clean_paragraph(p, "ThesisBody", style_map())
    assert children(p.find(W + "pPr")) == ["pStyle"] and p.find(f"{W}pPr/{W}pStyle").get(W + "val") == "ThesisBody"
    assert len(list(p.iter(W + "r"))) == 1 and p.find(f".//{W}br") is None and p.find(f".//{W}sz") is None
    p = el(xml)
    clean_paragraph(p, "ThesisBody", style_map(), keep_numbering=True)
    assert children(p.find(W + "pPr")) == ["pStyle", "numPr"]


def test_inline_content_is_not_touched_by_cleaning():
    p = el('<w:p><w:r><w:drawing/></w:r><m:oMath><m:r><w:rPr><w:rFonts w:ascii="Cambria Math"/></w:rPr><m:t>x</m:t></m:r></m:oMath>'
           '<w:r><w:fldChar w:fldCharType="begin"/></w:r></w:p>')
    clean_paragraph(p, "ThesisBody", style_map())
    assert p.find(f".//{W}drawing") is not None and p.find(f".//{W}fldChar") is not None
    assert p.find(f".//{W}rFonts") is not None  # math runs keep their own fonts


def test_notes_get_one_style_and_the_separators_are_left_alone():
    root = el('<w:footnotes><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
              '<w:footnote w:id="1"><w:p><w:pPr><w:spacing w:line="360"/></w:pPr><w:r><w:rPr><w:sz w:val="40"/></w:rPr>'
              '<w:footnoteRef/></w:r><w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>注</w:t></w:r></w:p></w:footnote></w:footnotes>')
    clean_note_part(root, style_map())
    sep, note = root.findall(W + "footnote")
    assert sep.find(f".//{W}pPr") is None
    assert note.find(f".//{W}pStyle").get(W + "val") == "FootnoteText" and note.find(f".//{W}color") is None
    assert note.find(f".//{W}rStyle").get(W + "val") == "FootnoteReference"


# ----- the style sheet -------------------------------------------------------------------------

def test_replace_styles_writes_the_profile_styles_and_keeps_the_drafts_other_styles(tmp_path):
    profile = load_profile("bigc")
    doc = _fresh_document()
    styles = replace_styles(doc, profile)
    sheet = doc.styles.element
    ids = [s.get(W + "styleId") for s in sheet.findall(W + "style")]
    assert len(ids) == len(set(ids))  # no id twice
    for sid in STYLE_IDS.values():
        assert sid in ids
    # the draft's own style "我的正文" stays, without theme fonts; Word's built-ins that we redefine do not come back
    kept = sheet.xpath('w:style[@w:styleId="MyBody"]')[0]
    assert kept.find(f".//{W}rFonts").get(W + "ascii") == "Arial" and kept.find(f".//{W}rFonts").get(W + "asciiTheme") is None
    defaults = [s.get(W + "type") for s in sheet.findall(W + "style") if s.get(W + "default") == "1"]
    assert sorted(defaults) == ["character", "numbering", "paragraph", "table"]  # one default style per type
    assert not [a for a in sheet.iter(W + "rFonts") if a.get(W + "asciiTheme") or a.get(W + "eastAsiaTheme")]
    assert sheet.find(W + "latentStyles") is None
    # the id "a3" of the draft's Hyperlink style now means our Hyperlink; unknown names keep their id
    assert styles.ids["a3"] == "Hyperlink" and styles.ids["MyBody"] == "MyBody" and styles.ids["Heading1"] == "Heading1"
    assert styles.run_style("a3") == "Hyperlink"
    # every basedOn / next / link points at a style that exists
    for style in sheet.findall(W + "style"):
        for tag in ("basedOn", "next", "link"):
            ref = style.find(W + tag)
            assert ref is None or ref.get(W + "val") in ids, (style.get(W + "styleId"), tag)


def test_a_draft_style_with_the_id_of_one_of_ours_but_another_meaning_is_dropped():
    doc = Document()
    doc.styles.element.append(parse_xml(f'<w:style {NS} w:type="paragraph" w:styleId="ThesisBody"><w:name w:val="别的"/></w:style>'))
    styles = replace_styles(doc, load_profile("bigc"))
    assert styles.ids["ThesisBody"] is None
    assert len(doc.styles.element.xpath('w:style[@w:styleId="ThesisBody"]')) == 1


def test_style_ids_as_chinese_word_writes_them_are_mapped_by_name(tmp_path):
    """Word for Chinese systems saves "Normal" as id "a" and "heading 1" as id "1"; names are the same."""
    doc = Document()
    renames = {"Normal": "a", "Heading1": "1", "Heading2": "2"}
    sheet = doc.styles.element
    for style in sheet.findall(W + "style"):
        if style.get(W + "styleId") in renames:
            style.set(W + "styleId", renames[style.get(W + "styleId")])
        for tag in ("basedOn", "next", "link"):
            ref = style.find(W + tag)
            if ref is not None and ref.get(W + "val") in renames:
                ref.set(W + "val", renames[ref.get(W + "val")])
    styles = replace_styles(doc, load_profile("bigc"))
    assert styles.ids["a"] == "Normal" and styles.ids["1"] == "Heading1" and styles.ids["2"] == "Heading2"
    ids = [s.get(W + "styleId") for s in sheet.findall(W + "style")]
    assert len(ids) == len(set(ids)) and "a" not in ids and "1" not in ids
    assert sorted(s.get(W + "type") for s in sheet.findall(W + "style") if s.get(W + "default") == "1") == [
        "character", "numbering", "paragraph", "table"]
    for style in sheet.findall(W + "style"):  # nothing points at the ids that are gone
        for tag in ("basedOn", "next", "link"):
            ref = style.find(W + tag)
            assert ref is None or ref.get(W + "val") in ids
```

```python path=tests/word_draft/test_package.py
import re
import zipfile

from docx import Document
from docx_samples import edit_part

from thesis_format.build.docx_package import drop_old_parts, drop_unreferenced_relationships, verify_package


def without(src, dst, name):
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename != name:
                zout.writestr(item, zin.read(item.filename))
    return dst


def test_a_draft_saved_by_python_docx_has_a_consistent_package(make_draft):
    assert verify_package(make_draft()) == []


def test_verify_package_reports_a_missing_target_a_dangling_id_and_missing_content_types(make_draft, tmp_path):
    draft = make_draft()
    path = without(draft, tmp_path / "a.docx", "word/media/image1.png")
    assert any("word/media/image1.png" in p for p in verify_package(path))
    path = edit_part(draft, tmp_path / "b.docx", "word/document.xml",
                     lambda xml: re.sub(r'r:embed="rId\d+"', 'r:embed="rId999"', xml, count=1))
    assert any("embed=rId999" in p for p in verify_package(path))
    path = edit_part(draft, tmp_path / "c.docx", "[Content_Types].xml",
                     lambda xml: xml.replace('<Override PartName="/word/footnotes.xml"', '<Override PartName="/word/gone.xml"'))
    problems = verify_package(path)
    assert any("word/footnotes.xml 没有内容类型" in p for p in problems) and any("/word/gone.xml" in p for p in problems)


def test_old_headers_footers_and_the_stale_style_copy_are_dropped_and_their_parts_leave_the_package(make_draft, tmp_path):
    doc = Document(str(make_draft()))
    types = lambda: sorted(r.reltype.rsplit("/", 1)[-1] for r in doc.part.rels.values())  # noqa: E731
    assert types().count("header") == 2 and types().count("footer") == 2 and "stylesWithEffects" in types()
    for section in doc.sections:  # the references are removed first, as the build does
        for ref in list(section._sectPr):
            if ref.tag.endswith(("headerReference", "footerReference")):
                section._sectPr.remove(ref)
    drop_old_parts(doc)
    assert "header" not in types() and "footer" not in types() and "stylesWithEffects" not in types()
    doc.save(str(tmp_path / "x.docx"))
    names = zipfile.ZipFile(tmp_path / "x.docx").namelist()
    assert not [n for n in names if "header" in n or "footer" in n or "stylesWithEffects" in n]
    assert verify_package(tmp_path / "x.docx") == []


def test_unused_pictures_links_and_objects_are_dropped_but_the_used_ones_stay(make_draft):
    doc = Document(str(make_draft()))
    used = {r.reltype.rsplit("/", 1)[-1] for r in doc.part.rels.values()}
    assert {"image", "hyperlink", "oleObject"} <= used
    assert drop_unreferenced_relationships(doc.part, doc.element) == 0  # all of them are in use
    body = doc.element.body
    for child in list(body):
        if not child.tag.endswith("sectPr"):
            body.remove(child)
    assert drop_unreferenced_relationships(doc.part, doc.element) == 3  # image, hyperlink, OLE object
    left = {r.reltype.rsplit("/", 1)[-1] for r in doc.part.rels.values()}
    assert not left & {"image", "hyperlink", "oleObject"} and {"styles", "settings", "footnotes", "comments"} <= left
```

- [ ] **Step 2: 运行，确认失败**

Run: `uv run pytest tests/word_draft/test_clean.py tests/word_draft/test_package.py -q`
Expected: FAIL：两个文件在收集阶段都是 `ModuleNotFoundError`（`thesis_format.build.docx_clean`、`thesis_format.build.docx_package`）。

- [ ] **Step 3: 写实现**

```python path=src/thesis_format/build/docx_clean.py
"""Replace the style sheet of a Word draft and clear its direct formatting (spec 6.1).

Paragraph: only the style reference (and, for lists, the numbering reference) survives.
Run: only bold, italic, underline, super/subscript, hidden text and a few character styles survive.
Styles: the generated style sheet replaces the old one; styles of the draft that the profile does
not define are kept (without theme fonts) but no paragraph refers to them any more.
"""
from __future__ import annotations

import copy
from dataclasses import dataclass, field
from typing import Optional

from docx.document import Document
from lxml import etree

from thesis_format.analyze.docx_reader import W, in_textbox, runs_of
from thesis_format.layout.styles import HYPERLINK_ID, STYLE_IDS, build_styles, style_id as profile_style_id
from thesis_format.layout.xmlutil import el
from thesis_format.profile import Profile

#: character styles that carry meaning, by lower-case name: the generated style that replaces them,
#: or None to keep the draft's own definition
_SEMANTIC_RUN_STYLES: dict[str, Optional[str]] = {
    "hyperlink": HYPERLINK_ID, "footnote reference": STYLE_IDS["footnote_ref"],
    "endnote reference": STYLE_IDS["footnote_ref"], "annotation reference": None, "comment reference": None,
    "strong": None, "emphasis": None,
}
_NOTE_MARKS = (W + "footnoteReference", W + "endnoteReference", W + "footnoteRef", W + "endnoteRef")
_THEME_ATTRS = ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme")
_FALSE = ("0", "false", "off")


@dataclass
class StyleMap:
    """Original style id -> style id in the new sheet (None when the style was dropped)."""

    ids: dict[str, Optional[str]] = field(default_factory=dict)
    names: dict[str, str] = field(default_factory=dict)  # original style id -> lower-case name
    final_ids: set[str] = field(default_factory=set)

    def run_style(self, original: str) -> Optional[str]:
        """The character style a run may keep: only the ones that carry meaning."""
        name = self.names.get(original, "")
        if name not in _SEMANTIC_RUN_STYLES:
            return None
        replacement = _SEMANTIC_RUN_STYLES[name]
        if replacement:
            return replacement
        mapped = self.ids.get(original)
        return mapped if mapped in self.final_ids else None


def strip_theme_fonts(root: etree._Element) -> None:
    for fonts in root.iter(W + "rFonts"):
        for attr in _THEME_ATTRS:
            fonts.attrib.pop(W + attr, None)


def replace_styles(doc: Document, profile: Profile) -> StyleMap:
    """Write the profile's style sheet; keep the draft's other styles, rewired and without theme fonts."""
    styles = doc.styles.element
    originals = [copy.deepcopy(s) for s in styles.findall(W + "style")]
    build_styles(doc, profile)
    ours = {s.find(W + "name").get(W + "val").lower(): s for s in styles.findall(W + "style")}
    our_ids = {s.get(W + "styleId") for s in ours.values()}
    default_of = {s.get(W + "type"): s.get(W + "styleId") for s in ours.values() if s.get(W + "default") == "1"}
    result = StyleMap()
    kept = []
    for style in originals:
        sid, kind = style.get(W + "styleId"), style.get(W + "type")
        name_el = style.find(W + "name")
        name = name_el.get(W + "val", "").lower() if name_el is not None else ""
        result.names[sid] = name
        if name in ours:
            result.ids[sid] = ours[name].get(W + "styleId")
        elif style.get(W + "default") == "1":
            result.ids[sid] = default_of.get(kind)
        elif sid in our_ids:
            result.ids[sid] = None  # the same id with another meaning: dropped
        else:
            result.ids[sid] = sid
            kept.append(style)
    for style in kept:
        for tag in ("basedOn", "next", "link"):
            ref = style.find(W + tag)
            if ref is None:
                continue
            target = result.ids.get(ref.get(W + "val"))
            if target is None:
                style.remove(ref)
            else:
                ref.set(W + "val", target)
        strip_theme_fonts(style)
        styles.append(style)
    result.final_ids = {s.get(W + "styleId") for s in styles.findall(W + "style")}
    return result


def fix_numbering(doc: Document, styles: StyleMap) -> None:
    """Remove the theme fonts of the list definitions and the links from list levels to styles that no longer number."""
    for rel in doc.part.rels.values():
        if rel.is_external or not rel.reltype.endswith("/numbering"):
            continue
        root = rel.target_part.element
        strip_theme_fonts(root)
        numbered = {s.get(W + "styleId") for s in doc.styles.element.findall(W + "style")
                    if s.find(f"{W}pPr/{W}numPr") is not None}
        for link in list(root.iter(W + "pStyle")):
            if link.getparent().tag == W + "lvl" and link.get(W + "val") not in numbered:
                link.getparent().remove(link)


# ----- run and paragraph properties ----------------------------------------------------------------

def _truthy(node: etree._Element) -> bool:
    return node.get(W + "val", "true").lower() not in _FALSE


def clean_run(run: etree._Element, styles: StyleMap) -> None:
    """Keep bold, italic, underline, super/subscript, hidden text and meaningful character styles."""
    old = run.find(W + "rPr")
    new = el("rPr")
    if any(run.find(tag) is not None for tag in _NOTE_MARKS):
        new.append(el("rStyle", val=profile_style_id("footnote_ref")))
    elif old is not None:
        rstyle = old.find(W + "rStyle")
        mapped = styles.run_style(rstyle.get(W + "val", "")) if rstyle is not None else None
        if mapped:
            new.append(el("rStyle", val=mapped))
        for tag in ("b", "bCs", "i", "iCs", "vanish"):
            node = old.find(W + tag)
            if node is not None and _truthy(node):
                new.append(copy.deepcopy(node))
        underline = old.find(W + "u")
        if underline is not None and underline.get(W + "val", "single") != "none":
            new.append(copy.deepcopy(underline))
        align = old.find(W + "vertAlign")
        if align is not None and align.get(W + "val") in ("superscript", "subscript"):
            new.append(copy.deepcopy(align))
    if old is not None:
        run.remove(old)
    if len(new):
        run.insert(0, new)


def remove_page_breaks(p: etree._Element) -> None:
    """Hand-made page and column breaks: the generated sections start every part on a new page."""
    for node in list(p.iter(W + "br", W + "lastRenderedPageBreak")):
        if in_textbox(node):
            continue
        if node.tag == W + "lastRenderedPageBreak" or node.get(W + "type") in ("page", "column"):
            run = node.getparent()
            run.remove(node)
            if run.tag == W + "r" and not [c for c in run if c.tag != W + "rPr"]:
                run.getparent().remove(run)


def clean_paragraph(p: etree._Element, style_id: str, styles: StyleMap, *, keep_numbering: bool = False) -> None:
    """Style reference only (plus the list reference when asked); then clean every run."""
    old = p.find(W + "pPr")
    new = el("pPr", el("pStyle", val=style_id))
    numbering = old.find(W + "numPr") if old is not None else None
    if keep_numbering and numbering is not None:
        new.append(copy.deepcopy(numbering))
    if old is not None:
        p.remove(old)
    p.insert(0, new)
    remove_page_breaks(p)
    for run in runs_of(p):
        clean_run(run, styles)


def clean_note_part(root: etree._Element, styles: StyleMap) -> None:
    """Footnotes and endnotes: one paragraph style, one reference style, no direct formatting."""
    for note in list(root.findall(W + "footnote")) + list(root.findall(W + "endnote")):
        if note.get(W + "type") in ("separator", "continuationSeparator", "continuationNotice"):
            continue
        for p in note.iter(W + "p"):
            clean_paragraph(p, profile_style_id("footnote_text"), styles)
```

```python path=src/thesis_format/build/docx_package.py
"""Package-level work on a Word draft copy: drop the old header/footer parts, drop unused relationships,
and check that every relationship id still resolves."""
from __future__ import annotations

import posixpath
import zipfile
from pathlib import Path

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.part import Part
from lxml import etree

STYLES_WITH_EFFECTS = "http://schemas.microsoft.com/office/2007/relationships/stylesWithEffects"
ATTACHED_TEMPLATE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate"
#: relationship types that are dropped when nothing in the part refers to them any more
_DROPPABLE = {RT.IMAGE, RT.HYPERLINK, RT.OLE_OBJECT, RT.PACKAGE, RT.CHART, ATTACHED_TEMPLATE}
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
O_NS = "urn:schemas-microsoft-com:office:office"
_PKG = "{http://schemas.openxmlformats.org/package/2006/relationships}"
_CT = "{http://schemas.openxmlformats.org/package/2006/content-types}"


def drop_relationships(part: Part, reltypes: set[str]) -> int:
    """Remove the relationships of the given types; the target parts then fall out of the saved package."""
    doomed = [rid for rid, rel in part.rels.items() if rel.reltype in reltypes]
    for rid in doomed:
        part.rels.pop(rid)
    return len(doomed)


def referenced_ids(root: etree._Element) -> set[str]:
    return {value for node in root.iter() for value in node.attrib.values()}


def drop_unreferenced_relationships(part: Part, root: etree._Element) -> int:
    """Drop picture, link, object and template relationships that the (rewritten) part no longer uses."""
    used = referenced_ids(root)
    doomed = [rid for rid, rel in part.rels.items() if rel.reltype in _DROPPABLE and rid not in used]
    for rid in doomed:
        part.rels.pop(rid)
    return len(doomed)


def drop_old_parts(doc) -> None:
    """Headers, footers and the stale ``stylesWithEffects`` copy of the old style sheet."""
    drop_relationships(doc.part, {RT.HEADER, RT.FOOTER, STYLES_WITH_EFFECTS})


def _rels_of(z: zipfile.ZipFile, name: str) -> dict[str, tuple[str, str, bool]]:
    folder, base = posixpath.split(name)
    rels_name = posixpath.join(folder, "_rels", base + ".rels")
    if rels_name not in z.namelist():
        return {}
    out = {}
    for rel in etree.fromstring(z.read(rels_name)).findall(_PKG + "Relationship"):
        external = rel.get("TargetMode") == "External"
        target = rel.get("Target")
        if not external:
            target = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
        out[rel.get("Id")] = (rel.get("Type"), target, external)
    return out


def verify_package(path: Path) -> list[str]:
    """Problems with relationships and content types of a saved package (empty when it is consistent)."""
    problems: list[str] = []
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        for name in sorted(names):
            if not name.endswith(".xml") or name.startswith("[") or name.endswith(".rels"):
                continue
            rels = _rels_of(z, name)
            for rid, (_, target, external) in rels.items():
                if not external and target not in names:
                    problems.append(f"{name} 的关系 {rid} 指向不存在的部件 {target}")
            if not name.startswith("word/"):
                continue
            try:
                root = etree.fromstring(z.read(name))
            except etree.XMLSyntaxError:
                continue
            for node in root.iter():
                for key, value in node.attrib.items():
                    ns = etree.QName(key).namespace
                    if ns == R_NS or (ns == O_NS and etree.QName(key).localname == "relid"):
                        if value not in rels:
                            problems.append(f"{name} 里的 {etree.QName(key).localname}={value} 没有对应的关系")
        content = etree.fromstring(z.read("[Content_Types].xml"))
        defaults = {d.get("Extension").lower() for d in content.findall(_CT + "Default")}
        overrides = {o.get("PartName") for o in content.findall(_CT + "Override")}
        for name in sorted(names - {"[Content_Types].xml"}):
            extension = name.rsplit(".", 1)[-1].lower()
            generic_xml = extension == "xml" and name.startswith("word/")  # a Word part needs its own content type
            if "/" + name not in overrides and (generic_xml or extension not in defaults):
                problems.append(f"{name} 没有内容类型")
        for part_name in overrides:
            if part_name.lstrip("/") not in names:
                problems.append(f"内容类型里列了不存在的部件 {part_name}")
    return problems
```

- [ ] **Step 4: 运行，确认通过**

Run: `uv run pytest tests/word_draft/test_clean.py tests/word_draft/test_package.py -q`
Expected: `14 passed`。

- [ ] **Step 5: 提交**

```bash
git add src/thesis_format/build/docx_clean.py \
  src/thesis_format/build/docx_package.py \
  tests/word_draft/test_clean.py \
  tests/word_draft/test_package.py
git commit -m "feat(build): replace the style sheet and clear direct formatting of a Word draft copy" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 7: 标题、参考文献、公式、表格的就地排版

`docx_blocks.py` 里每个函数处理一种角色，直接改传进来的元素：

- `renumber_heading`：去掉手写编号，写上生成的编号；`retitle`：固定标题的文字。
- `format_reference`：按 `[n]` 的位数选 `ThesisReference1/2/3`，写 `[n]`、制表符、正文。
- `bold_keywords_label`：只有「关键词：」「Keywords:」加粗。
- `layout_equation`：**怎么识别「一行公式加编号」、怎么套 equation 版式**。识别在 analyze 里做（段落只有公式节点加一个 `(n)` 样的编号）；这里套版式：套 `ThesisEquation` 样式（它在 P2 的样式表里带居中制表位 75 mm、右对齐制表位 150 mm，单倍行距，所以版式本身不用再写），删掉段里原来的空格、制表符和编号文字，改写成「制表符、公式、制表符、编号」，编号的括号改成全角。段落只有 `m:oMathPara`（显示公式，自己居中）时只套样式。段落里有域、脚注标记等不能安全重排的内容时只套样式并返回警告。
- `restyle_equation_table`：公式本来就排在单行表格里（公式格、编号格）时，去掉边框，格内套 `ThesisEquationCell`、`ThesisEquationNumber`，编号改全角。
- `omml_width_mm`：按符号数估公式宽度，超过阈值 build 只给警告。
- `header_row_count`、`restyle_table`：三线表，见上面的表。边框线宽直接用 P2 `layout/tables.py` 里的 `_boundaries`、`_edge`，所以和 Markdown 路线是同一套线宽。
- `wide_pictures`：找出比版心宽的行内图片。

**Files:**
- Create: `src/thesis_format/build/docx_blocks.py`
- Create: `tests/word_draft/test_blocks.py`
- Test: `tests/word_draft/test_blocks.py`

- [ ] **Step 1: 写失败的测试**

```python path=tests/word_draft/test_blocks.py
import pytest
from docx.oxml import parse_xml
from docx_samples import NS, omath

from thesis_format.analyze.docx_reader import W, para_text
from thesis_format.build import docx_blocks as blocks
from thesis_format.build.docx_clean import StyleMap
from thesis_format.profile import load_profile

PROFILE = load_profile("bigc")
STYLES = StyleMap(final_ids=set())


def el(xml: str):
    return parse_xml(f"<w:wrapper {NS}>{xml}</w:wrapper>")[0]


def p_of(*content: str, ppr: str = ""):
    return el(f"<w:p>{ppr}{''.join(content)}</w:p>")


def run(text: str) -> str:
    return f"<w:r><w:t>{text}</w:t></w:r>"


TAB = "<w:r><w:tab/></w:r>"


def tags(node) -> list[str]:
    return [c.tag.split("}")[1] for c in node]


# ----- headings, titles, references, keywords -----------------------------------------------------

def test_renumber_heading_replaces_the_hand_typed_number_and_returns_it():
    p = p_of(run("第"), run("二章  "), run("方法 设计"))
    assert blocks.renumber_heading(p, 1, "第2章", "  ") == ("第二章", "方法 设计")
    assert para_text(p) == "第2章  方法 设计"
    p = p_of(run("研究内容"))
    assert blocks.renumber_heading(p, 2, "1.2", "  ") == ("", "研究内容") and para_text(p) == "1.2  研究内容"


def test_retitle_makes_the_text_exact_and_keeps_bookmarks():
    p = p_of('<w:bookmarkStart w:id="1" w:name="a"/>', run("致  谢"))
    blocks.retitle(p, "致谢")
    assert para_text(p) == "致谢" and p.find(W + "bookmarkStart") is not None


def test_a_reference_keeps_its_own_number_gets_label_and_tab_and_the_tier_style():
    p = p_of(run("[12] 张三. 题名[J]. 期刊, 2020."))
    assert blocks.format_reference(p, PROFILE, STYLES, fallback=7) == 12
    assert p.find(f"{W}pPr/{W}pStyle").get(W + "val") == "ThesisReference2"  # 10..99
    assert tags(p) == ["pPr", "r", "r", "r"] and para_text(p) == "[12]\t张三. 题名[J]. 期刊, 2020."
    q = p_of(run("没有手写编号的条目"))
    assert blocks.format_reference(q, PROFILE, STYLES, fallback=3) == 3
    assert para_text(q) == "[3]\t没有手写编号的条目" and q.find(f"{W}pPr/{W}pStyle").get(W + "val") == "ThesisReference1"


def test_only_the_keyword_label_is_bold():
    p = p_of(run("关键词："), run("深度学习；检测"))
    blocks.bold_keywords_label(p)
    runs = list(p.iter(W + "r"))
    assert [(para_text(r_), r_.find(f"{W}rPr/{W}b") is not None) for r_ in runs] == [("关键词：", True), ("深度学习；检测", False)]
    q = p_of(run("Keywords: a; b"))
    blocks.bold_keywords_label(q)
    assert [(para_text(r_), r_.find(f"{W}rPr/{W}b") is not None) for r_ in q.iter(W + "r")] == [("Keywords:", True), (" a; b", False)]


# ----- equations -----------------------------------------------------------------------------------

def test_a_formula_with_a_half_width_number_becomes_tab_formula_tab_full_width_number():
    p = p_of(TAB, run(" "), omath(), run("(2-1)"))
    assert blocks.layout_equation(p, PROFILE, STYLES) == []
    assert p.find(f"{W}pPr/{W}pStyle").get(W + "val") == "ThesisEquation"
    assert tags(p) == ["pPr", "r", "oMath", "r", "r"]
    assert [para_text(c) for c in p if c.tag == W + "r"] == ["\t", "\t", "（2-1）"]


def test_a_formula_without_a_number_only_gets_the_leading_tab():
    p = p_of(omath())
    assert blocks.layout_equation(p, PROFILE, STYLES) == []
    assert tags(p) == ["pPr", "r", "oMath"]


def test_a_display_formula_paragraph_only_gets_the_style():
    p = p_of("<m:oMathPara><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara>")
    assert blocks.layout_equation(p, PROFILE, STYLES) == []
    assert tags(p) == ["pPr", "oMathPara"]


def test_a_number_built_from_a_field_is_not_rewritten_but_reported():
    field = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> SEQ eq </w:instrText></w:r>' \
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
    p = p_of(omath(), run("("), field, run(")"))
    warnings = blocks.layout_equation(p, PROFILE, STYLES)
    assert len(warnings) == 1 and "域" in warnings[0] and para_text(p) == "(1)"
    assert p.find(f".//{W}instrText") is not None


def test_omml_width_estimate_counts_symbols():
    narrow = p_of(omath("<m:r><m:t>x=1</m:t></m:r>"))
    wide = p_of(omath("<m:r><m:t>" + "x" * 40 + "</m:t></m:r>"))
    assert blocks.omml_width_mm(narrow, PROFILE) < PROFILE.equation.wide_threshold.mm() < blocks.omml_width_mm(wide, PROFILE)


def test_an_equation_table_loses_its_borders_and_the_last_cell_is_the_number():
    cell = lambda inner: f"<w:tc><w:tcPr><w:tcW w:w='100' w:type='dxa'/></w:tcPr><w:p>{inner}</w:p></w:tc>"  # noqa: E731
    tbl = el(f"<w:tbl><w:tblPr><w:tblStyle w:val='TableGrid'/></w:tblPr><w:tblGrid/><w:tr>{cell('')}{cell(omath())}{cell(run('(2-1)'))}</w:tr></w:tbl>")
    blocks.restyle_equation_table(tbl, PROFILE, STYLES)
    assert tbl.find(f".//{W}tblStyle") is None
    assert [b.get(W + "val") for b in tbl.find(f"{W}tblPr/{W}tblBorders")] == ["nil"] * 6
    styles = [p.find(f"{W}pPr/{W}pStyle").get(W + "val") for p in tbl.iter(W + "p")]
    assert styles == ["ThesisEquationCell", "ThesisEquationCell", "ThesisEquationNumber"]
    assert para_text(list(tbl.iter(W + "p"))[-1]) == "（2-1）"


# ----- tables --------------------------------------------------------------------------------------

def cell(text="", *, span=0, merge=None):
    pr = (f'<w:gridSpan w:val="{span}"/>' if span else "") + ('<w:vMerge w:val="restart"/>' if merge == "restart" else "<w:vMerge/>" if merge else "")
    return f"<w:tc><w:tcPr>{pr}</w:tcPr><w:p>{run(text) if text else ''}</w:p></w:tc>"


def table(*rows: str, marked: int = 0):
    out = []
    for n, row in enumerate(rows):
        trpr = "<w:trPr><w:tblHeader/></w:trPr>" if n < marked else ""
        out.append(f"<w:tr>{trpr}{row}</w:tr>")
    return el(f"<w:tbl><w:tblPr><w:tblStyle w:val='TableGrid'/><w:tblInd w:w='108' w:type='dxa'/></w:tblPr><w:tblGrid/>{''.join(out)}</w:tbl>")


@pytest.mark.parametrize("rows, marked, expected", [
    ([cell("a") + cell("b"), cell("1") + cell("2"), cell("3") + cell("4")], 0, 1),
    ([cell("a") + cell("b"), cell("1") + cell("2"), cell("3") + cell("4")], 2, 2),
    ([cell("类", merge="restart") + cell("数", span=2), cell(merge="continue") + cell("训") + cell("测"), cell("x") + cell("1") + cell("2")], 0, 2),
    ([cell("类", merge="restart") + cell("b"), cell(merge="continue") + cell("c"), cell(merge="continue") + cell("d"), cell("x") + cell("1")], 0, 3),
    ([cell("数", span=2), cell("训") + cell("测")], 0, 1),  # a table of two rows keeps at least one body row
])
def test_header_row_count(rows, marked, expected):
    assert blocks.header_row_count(table(*rows, marked=marked)) == expected


def test_restyle_table_makes_a_three_line_table_and_keeps_merges_and_text():
    tbl = table(cell("类", merge="restart") + cell("数", span=2), cell(merge="continue") + cell("训") + cell("测"),
                cell("x") + cell("1") + cell("2"), cell("y") + cell("3") + cell("4"))
    assert blocks.restyle_table(tbl, PROFILE, STYLES) == 2
    props = tbl.find(W + "tblPr")
    assert tags(props) == ["jc", "tblBorders"] and props.find(W + "jc").get(W + "val") == "center"
    borders = {b.tag.split("}")[1]: (b.get(W + "val"), b.get(W + "sz")) for b in props.find(W + "tblBorders")}
    assert borders["top"] == ("single", "12") and borders["bottom"] == ("single", "12") and borders["left"][0] == "nil"

    def edges(row, col):
        tcpr = tbl.findall(W + "tr")[row].findall(W + "tc")[col].find(W + "tcPr")
        return {b.tag.split("}")[1]: b.get(W + "val") + (b.get(W + "sz") or "") for b in tcpr.find(W + "tcBorders")}

    assert edges(0, 0)["top"] == "single12" and edges(0, 0)["bottom"] == "nil"
    assert edges(1, 1)["bottom"] == "single6" and edges(1, 1)["top"] == "nil"  # header rule under the last header row
    assert edges(3, 0)["bottom"] == "single12" and edges(2, 0)["top"] == "single6"
    assert [tags(tr.find(W + "trPr")) for tr in tbl.findall(W + "tr")] == [["cantSplit", "tblHeader"]] * 2 + [["cantSplit"]] * 2
    assert [tags(tc.find(W + "tcPr")) for tc in tbl.findall(f"{W}tr")[0].findall(W + "tc")] == [
        ["vMerge", "tcBorders", "vAlign"], ["gridSpan", "tcBorders", "vAlign"]]
    assert [para_text(p) for p in tbl.iter(W + "p")] == ["类", "数", "", "训", "测", "x", "1", "2", "y", "3", "4"]
    assert {p.find(f"{W}pPr/{W}pStyle").get(W + "val") for p in tbl.iter(W + "p")} == {"TableText"}


def test_restyle_table_leaves_a_single_row_table_without_a_header_rule():
    tbl = table(cell("a") + cell("b"))
    blocks.restyle_table(tbl, PROFILE, STYLES)
    edges = tbl.find(f".//{W}tcBorders")
    assert edges.find(W + "top").get(W + "sz") == "12" and edges.find(W + "bottom").get(W + "sz") == "12"


def test_wide_pictures_are_listed_by_width():
    inline = lambda mm: f'<w:r><w:drawing><wp:inline><wp:extent cx="{int(mm * 36000)}" cy="100"/></wp:inline></w:drawing></w:r>'  # noqa: E731
    assert blocks.wide_pictures(p_of(inline(100)), PROFILE) == []
    assert [round(w) for w in blocks.wide_pictures(p_of(inline(100), inline(200)), PROFILE)] == [200]
```

- [ ] **Step 2: 运行，确认失败**

Run: `uv run pytest tests/word_draft/test_blocks.py -q`
Expected: FAIL：收集阶段 `ImportError: cannot import name 'docx_blocks' from 'thesis_format.build'`。

- [ ] **Step 3: 写实现**

```python path=src/thesis_format/build/docx_blocks.py
"""Block-level formatting of a Word draft copy: headings, references, equations, tables, pictures.

Every function changes the paragraph or table in place and leaves its content (text, pictures,
formulas, objects, fields, bookmarks, comment anchors) where it is.
"""
from __future__ import annotations

import copy
from typing import Optional

from lxml import etree

from thesis_format.analyze import docx_patterns as pat
from thesis_format.analyze.docx_reader import M, W, WP, formula_children, norm, para_text
from thesis_format.build.docx_clean import StyleMap, clean_paragraph
from thesis_format.build.docx_text import delete_range, insert_text_at_start, plain_segments, run_text, set_bold, style_range
from thesis_format.layout.styles import reference_style_id, style_id
from thesis_format.layout.tables import _boundaries, _edge
from thesis_format.layout.xmlutil import el, tab_run, text_run
from thesis_format.profile import Profile

_PASSTHROUGH = {"bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "proofErr", "pPr"}


# ----- headings and titles -------------------------------------------------------------------------

def renumber_heading(p: etree._Element, level: int, label: str, separator: str) -> tuple[str, str]:
    """Replace the hand-typed number of a heading by ``label`` + ``separator``.

    Returns ``(the hand-typed number or "", the heading text without any number)``.
    """
    text = para_text(p)
    number, rest = pat.strip_heading_number(text, level)
    delete_range(p, 0, len(text) - len(rest))
    insert_text_at_start(p, f"{label}{separator}")
    return number, rest.strip()


def retitle(p: etree._Element, text: str) -> None:
    """A fixed title (参考文献, 致谢, 结论): the text is exactly ``text``; objects and bookmarks stay."""
    old = para_text(p)
    delete_range(p, 0, len(old))
    insert_text_at_start(p, text)


# ----- keywords ------------------------------------------------------------------------------------

def bold_keywords_label(p: etree._Element) -> None:
    """"关键词：" / "Keywords:" in bold (the rest of the line is not)."""
    text = para_text(p)
    match = pat.KEYWORDS_RE.match(text.lstrip()) or pat.KEYWORDS_EN_RE.match(text.lstrip())
    if not match:
        return
    lead = len(text) - len(text.lstrip())
    for segment in plain_segments(p):
        if sum(len(run_text(r)) for r in segment) >= lead + match.end():
            style_range(segment, lead, lead + match.end(), set_bold)
            return


# ----- references ----------------------------------------------------------------------------------

def format_reference(p: etree._Element, profile: Profile, styles: StyleMap, fallback: int) -> int:
    """Style one reference entry and write its ``[n]`` label + tab. Returns the number ``n`` it carries.

    A hand-typed ``[n]`` is kept as it is (the body citations point at it); an entry without one
    (a Word auto-numbered list) gets ``fallback``, its position in the list.
    """
    text = para_text(p)
    match = pat.REFERENCE_LABEL_RE.match(text)
    number = int(match.group(1)) if match else fallback
    clean_paragraph(p, reference_style_id(profile.references.tier_index(number)), styles)
    delete_range(p, 0, match.end() if match else 0)
    ppr = p.find(W + "pPr")
    for node in (tab_run(), text_run(profile.references.label.format(n=number))):
        ppr.addnext(node)
    return number


# ----- equations -----------------------------------------------------------------------------------

def _fullwidth_number(text: str) -> Optional[str]:
    match = pat.EQUATION_NUMBER_RE.match(norm(text))
    return f"（{norm(match.group(1))}）" if match else None


def layout_equation(p: etree._Element, profile: Profile, styles: StyleMap) -> list[str]:
    """One-line formula with its number: ``<tab> formula <tab> number`` in the equation style (centre tab, right tab).

    The number is written with full-width brackets（2-1）(spec 3.3 item 19) and is not renumbered.
    A paragraph that holds nothing but a display formula (``m:oMathPara``) only gets the style.
    Returns warnings for the user (empty when nothing needs a second look).
    """
    warnings: list[str] = []
    number = _fullwidth_number(para_text(p))
    clean_paragraph(p, style_id("equation"), styles)
    formulas = formula_children(p)
    others = [c for c in p if c not in formulas and etree.QName(c).localname not in _PASSTHROUGH]
    if any(f.tag == M + "oMathPara" for f in formulas):
        return warnings
    if any(not _plain_text_run(c) for c in others):
        warnings.append("公式段落里有域或其他内容，编号的括号没有改，请在 WPS 里核对")
        return warnings
    for node in others + formulas:
        p.remove(node)
    p.append(tab_run())
    for node in formulas:
        p.append(node)
    if number:
        p.append(tab_run())
        p.append(text_run(number))
    return warnings


def _plain_text_run(node: etree._Element) -> bool:
    return node.tag == W + "r" and all(c.tag in (W + "rPr", W + "t", W + "tab") for c in node)


def omml_width_mm(p: etree._Element, profile: Profile) -> float:
    """Rough width of the formulas of a paragraph: one symbol is ``equation.est_char_width`` wide."""
    symbols = sum(len("".join(t.itertext())) for f in formula_children(p) for t in f.iter(M + "t"))
    return symbols * profile.equation.est_char_width.mm()


# ----- pictures ------------------------------------------------------------------------------------

def wide_pictures(p: etree._Element, profile: Profile) -> list[float]:
    """Widths (mm) of the inline pictures that are wider than the text block."""
    limit = profile.page.text_width.mm()
    widths = [int(e.get("cx", "0")) / 36000 for e in p.iter(WP + "extent")]
    return [w for w in widths if w > limit + 0.5]


# ----- tables --------------------------------------------------------------------------------------

_TBLPR_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize",
                "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook"]
_DROP_TBLPR = {"tblStyle", "tblpPr", "tblOverlap", "tblStyleRowBandSize", "tblStyleColBandSize", "tblCellSpacing",
               "tblInd", "tblBorders", "jc"}
_TCPR_ORDER = ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar",
               "textDirection", "tcFitText", "vAlign", "hideMark"]


def _sorted_children(parent: etree._Element, order: list[str]) -> None:
    rank = {name: n for n, name in enumerate(order)}
    children = sorted(parent, key=lambda c: rank.get(etree.QName(c).localname, len(order)))
    for child in children:
        parent.append(child)


def header_row_count(tbl: etree._Element) -> int:
    """How many leading rows are the header: marked rows, rows of a header that spans columns, and
    every row a vertical merge of the header runs through."""
    rows = tbl.findall(W + "tr")
    count = 0
    while count < len(rows) and rows[count].find(f"{W}trPr/{W}tblHeader") is not None:
        count += 1
    count = max(count, 1)
    while count < len(rows):
        last = rows[count - 1]
        spans = any(c.find(f"{W}tcPr/{W}gridSpan") is not None for c in last.findall(W + "tc"))
        continued = any(
            c.find(f"{W}tcPr/{W}vMerge") is not None and c.find(f"{W}tcPr/{W}vMerge").get(W + "val") != "restart"
            for c in rows[count].findall(W + "tc")
        )
        if not (spans or continued):
            break
        count += 1
    return min(count, max(len(rows) - 1, 1))


def restyle_table(tbl: etree._Element, profile: Profile, styles: StyleMap) -> int:
    """Three-line borders, centred table, one cell style (cell text size comes from the style).

    Returns the number of header rows that were used. Cell content, merges and widths stay.
    """
    rows = tbl.findall(W + "tr")
    header_rows = header_row_count(tbl)
    lines = _boundaries(profile, len(rows), header_rows)
    old = tbl.find(W + "tblPr")
    kept = [copy.deepcopy(c) for c in old if etree.QName(c).localname not in _DROP_TBLPR] if old is not None else []
    new = el("tblPr", *kept)
    new.append(el("jc", val="center"))
    new.append(el("tblBorders", _edge("top", lines[0]), _edge("left", None), _edge("bottom", lines[-1]),
                  _edge("right", None), _edge("insideH", None), _edge("insideV", None)))
    _sorted_children(new, _TBLPR_ORDER)
    if old is not None:
        tbl.remove(old)
    tbl.insert(0, new)
    for r, row in enumerate(rows):
        trpr = row.find(W + "trPr")
        if trpr is None:
            trpr = el("trPr")
            anchor = row.find(W + "tblPrEx")
            if anchor is not None:
                anchor.addnext(trpr)
            else:
                row.insert(0, trpr)
        for tag in ("tblHeader", "cantSplit"):
            for node in trpr.findall(W + tag):
                trpr.remove(node)
        trpr.append(el("cantSplit"))
        if r < header_rows:
            trpr.append(el("tblHeader"))
        for cell in row.findall(W + "tc"):
            tcpr = cell.find(W + "tcPr")
            if tcpr is None:
                tcpr = el("tcPr")
                cell.insert(0, tcpr)
            for tag in ("tcBorders", "vAlign"):
                for node in tcpr.findall(W + tag):
                    tcpr.remove(node)
            tcpr.append(el("tcBorders", _edge("top", lines[r]), _edge("left", None),
                           _edge("bottom", lines[r + 1]), _edge("right", None)))
            tcpr.append(el("vAlign", val="center"))
            _sorted_children(tcpr, _TCPR_ORDER)
    for p in tbl.iter(W + "p"):
        if not any(a.tag == W + "txbxContent" for a in p.iterancestors()):
            clean_paragraph(p, style_id("table_text"), styles, keep_numbering=True)
    return header_rows


def restyle_equation_table(tbl: etree._Element, profile: Profile, styles: StyleMap) -> None:
    """A formula laid out in a table (formula cell, number cell): no borders, equation cell styles, full-width number."""
    old = tbl.find(W + "tblPr")
    kept = [copy.deepcopy(c) for c in old if etree.QName(c).localname in ("tblW", "tblLayout", "tblCellMar", "tblLook")] \
        if old is not None else []
    new = el("tblPr", *kept)
    new.append(el("jc", val="center"))
    nil = {"val": "nil"}
    new.append(el("tblBorders", *[el(side, **nil) for side in ("top", "left", "bottom", "right", "insideH", "insideV")]))
    _sorted_children(new, _TBLPR_ORDER)
    if old is not None:
        tbl.remove(old)
    tbl.insert(0, new)
    cells = [c for row in tbl.findall(W + "tr") for c in row.findall(W + "tc")]
    for n, cell in enumerate(cells):
        tcpr = cell.find(W + "tcPr")
        if tcpr is None:
            tcpr = el("tcPr")
            cell.insert(0, tcpr)
        for tag in ("tcBorders", "vAlign"):
            for node in tcpr.findall(W + tag):
                tcpr.remove(node)
        tcpr.append(el("tcBorders", *[el(side, **nil) for side in ("top", "left", "bottom", "right")]))
        tcpr.append(el("vAlign", val="center"))
        _sorted_children(tcpr, _TCPR_ORDER)
        is_number = n == len(cells) - 1 and len(cells) > 1
        for p in cell.findall(W + "p"):
            number = _fullwidth_number(para_text(p)) if is_number else None
            clean_paragraph(p, style_id("equation_number" if is_number else "equation_cell"), styles)
            if number:
                retitle(p, number)
```

- [ ] **Step 4: 运行，确认通过**

Run: `uv run pytest tests/word_draft/test_blocks.py -q`
Expected: `18 passed`。

- [ ] **Step 5: 提交**

```bash
git add src/thesis_format/build/docx_blocks.py \
  tests/word_draft/test_blocks.py
git commit -m "feat(build): format headings, references, equations and tables of a draft in place" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 8: build：从 Word 初稿生成排版副本，加端到端测试和问题样本

`build_from_docx(structure_path, profile, output, lists=None, partial=False)` 把前面的零件串起来，步骤就是上面「在副本上做的修改」的 1～9。几个值得先看一遍的地方：

- 正文拆开以后，每个块的元素（`Item.element`）是**原来那个 lxml 元素**，格式化是在它身上做的，然后用 `append_to_body` 放回新的位置。所以里面的 `r:embed`、`r:id`、`w:footnoteReference`、`w:commentReference` 都不会变，关系表也不用动。
- 分节、页眉、页脚、目录、声明页、设置都是 P2 的 `layout/` 函数：`close_section`、`add_toc`、`add_list`、`add_declaration`、`apply_settings`。`_plan_parts` 和 P2 的 `from_markdown._plan_parts` 做同一件事（按配置的 `front_order`、`back_order` 排各部分、给每部分算页眉右侧的文字），只是内容来自初稿的块。
- 旧页眉页脚的关系要在 `close_section` 之前删（`drop_old_parts`），否则 python-docx 给新页眉页脚起名时会和旧部件重名。
- 结果是 P2 的 `BuildResult`；`problems` 里是 P2 的 `selfcheck`（样式、节数、页码格式、页眉文字、PAGE 域、目录域、`updateFields`）加上 `verify_package`（关系和内容类型）。
- 输出文件在最后一步才写；中途出错（比如标题里有引用）不会留下半成品。

**测试**分两个文件。`test_build_docx.py` 用会话级的 `built_draft`（合规样本，带图清单和表清单）验证结果：

- 自检和包检查为空，12 节；原文件的 sha256 没变；连续 build 两次字节相同；
- 标题重新编号、顺序按配置；Word 自动编号的标题去掉 `numPr`、列表项保留；
- **正文、表格、图表题的文字逐段一致，不丢字不多字**；
- 加粗、斜体、下划线、上标、下标完好；引用标注在正文、表格、图题、脚注里都是上标（包括被拆成三个 run 的 `[2,3]`），参考文献标签不是；
- **图片、超链接、OLE 对象的关系 id 和目标跟源文件一模一样；脚注 id、批注 id 和锚点都在；批注内容在**；python-docx 不认识的部件（customXml、OLE、vmlDrawing）还在，消失的只有旧页眉页脚和 `stylesWithEffects`；
- 公式节点数不变、编号全角且没有重新编号；三线表的边框、合并、`tblHeader`；
- 旧封面、旧目录、旧页眉页脚、旧声明页的文字在整个包里找不到；
- 段落上只剩样式引用，run 上只剩允许的属性，文档里没有 `rFonts`、`color`、`sz`；样式表没有主题字体；
- 再处理一遍输出得到同样的标题，且不需要人工确认；
- 有 XSD 时每个 `word/*.xml` 通过 schema 校验。

`test_problem_drafts.py` 逐个验证问题样本：每一份必须报出预先指定的那一条，**而且只有那一条**（`extra(result)` 把两条基线警告——批注提示和两行表头提示——以外的警告拿出来，数量和内容都要对）。

**Files:**
- Create: `src/thesis_format/build/from_docx.py`
- Create: `tests/word_draft/test_build_docx.py`
- Create: `tests/word_draft/test_problem_drafts.py`
- Test: `tests/word_draft/test_build_docx.py`
- Test: `tests/word_draft/test_problem_drafts.py`

- [ ] **Step 1: 写失败的测试**

```python path=tests/word_draft/test_build_docx.py
"""End to end: the compliant draft through analyze and build, and the problem drafts."""
import json
import os
import posixpath
import re
import zipfile
from pathlib import Path

import pytest
from docx import Document
from lxml import etree

from thesis_format.analyze.docx_reader import W, body_blocks, para_text
from thesis_format.build.docx_package import verify_package
from thesis_format.build.from_docx import build_from_docx
from thesis_format.profile import load_profile
from thesis_format.structure import StructureError, sha256_of

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "{http://schemas.openxmlformats.org/package/2006/relationships}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"


def xml_of(path: Path, part: str) -> etree._Element:
    with zipfile.ZipFile(path) as z:
        return etree.fromstring(z.read(part))


def style_of(p) -> str:
    style = p.find(f"{W}pPr/{W}pStyle")
    return style.get(W + "val") if style is not None else ""


def output_paragraphs(path: Path) -> list[etree._Element]:
    return list(xml_of(path, "word/document.xml").iterfind(f"{W}body/{W}p"))


def rels_of(path: Path, part: str = "word/document.xml") -> dict[str, tuple[str, str, bool]]:
    folder, name = posixpath.split(part)
    root = xml_of(path, posixpath.join(folder, "_rels", name + ".rels"))
    return {r.get("Id"): (r.get("Type"), r.get("Target"), r.get("TargetMode") == "External") for r in root.findall(PKG + "Relationship")}


def used_ids(path: Path, part: str = "word/document.xml") -> set[str]:
    ids = set()
    for node in xml_of(path, part).iter():
        if node.tag in (W + "headerReference", W + "footerReference"):
            continue  # the new sections have their own headers and footers
        for key, value in node.attrib.items():
            if key.startswith("{" + R_NS + "}") or key.endswith("}relid"):
                ids.add(value)
    return ids


def run_of(path: Path, text: str):
    """The first run of the output document whose text is exactly ``text``."""
    for run in xml_of(path, "word/document.xml").iter(W + "r"):
        if "".join(t.text or "" for t in run.iter(W + "t")) == text:
            return run
    raise AssertionError(f"no run with the text {text!r}")


# ----- the result as a whole -----------------------------------------------------------------------

def test_the_output_passes_the_self_check_and_the_package_check_and_has_twelve_sections(built_draft):
    assert built_draft.result.problems == []
    assert verify_package(built_draft.output) == []
    assert len(built_draft.result.plans) == 12 and len(Document(str(built_draft.output)).sections) == 12


def test_the_draft_is_never_written_and_the_output_is_a_different_file(built_draft):
    assert sha256_of(built_draft.source) == built_draft.analysis.structure.sha256
    assert built_draft.output != built_draft.source and built_draft.output.stat().st_size > 0


def test_building_twice_gives_the_same_bytes(built_draft, tmp_path):
    again = tmp_path / "again.docx"
    build_from_docx(built_draft.structure, load_profile("bigc"), again, ["figures", "tables"])
    assert again.read_bytes() == built_draft.output.read_bytes()


def test_headings_are_numbered_again_and_the_order_follows_the_profile(built_draft):
    headings = [para_text(p) for p in output_paragraphs(built_draft.output)
                if style_of(p) in ("Heading1", "Heading2", "Heading3", "AppendixTitle")]
    assert headings == ["摘要", "ABSTRACT", "图清单", "表清单", "第1章  绪论", "1.1  研究背景", "1.2  研究内容", "1.2.1  研究现状",
                        "第2章  方法设计", "2.1  网络结构", "2.1.1  实验设置", "第3章  结论", "参考文献", "附录A", "网络结构参数", "致谢"]
    assert [p.header_right for p in built_draft.result.plans] == [
        "摘要", "ABSTRACT", "目录", "图清单", "表清单", "绪论", "方法设计", "结论", "参考文献", "网络结构参数", "致谢",
        "独创性声明和学位论文授权使用声明"]


def test_a_word_numbered_heading_loses_its_list_reference_and_a_list_item_keeps_it(built_draft):
    paragraphs = {para_text(p): p for p in output_paragraphs(built_draft.output)}
    assert paragraphs["1.2  研究内容"].find(f".//{W}numPr") is None
    assert paragraphs["自动编号的列表项。"].find(f"{W}pPr/{W}numPr") is not None
    assert style_of(paragraphs["自动编号的列表项。"]) == "ThesisBody"


def test_formatting_the_output_again_gives_the_same_headings_and_needs_no_review(built_draft, tmp_path):
    from thesis_format.analyze.docx_analyzer import analyze_docx

    def headings(path):
        return [para_text(p) for p in output_paragraphs(path)
                if style_of(p) in ("Heading1", "Heading2", "Heading3", "AppendixTitle")]

    again = analyze_docx(built_draft.output, tmp_path / "again.json")
    assert again.structure.needs_review() == []
    result = build_from_docx(tmp_path / "again.json", load_profile("bigc"), tmp_path / "again.docx", ["figures", "tables"])
    assert result.problems == [] and headings(tmp_path / "again.docx") == headings(built_draft.output)


# ----- content -------------------------------------------------------------------------------------

BODY_STYLES = {"ThesisBody", "ThesisBodyMath", "ThesisBodyAfterTable", "ThesisAppendixBody", "ThesisKeywords",
               "FigureCaption", "TableCaption"}
BODY_ROLES = {"body", "list_item", "abstract", "abstract_en", "keywords", "keywords_en", "figure_caption", "table_caption"}


def test_no_text_is_lost_or_added_in_body_text_captions_and_tables(built_draft):
    source = body_blocks(Document(str(built_draft.source)))
    expected = [para_text(source[b.index - 1]) for b in built_draft.analysis.structure.blocks if b.role in BODY_ROLES]
    actual = [para_text(p) for p in output_paragraphs(built_draft.output) if style_of(p) in BODY_STYLES]
    assert actual == expected
    source_cells = [para_text(p) for b in built_draft.analysis.structure.blocks if b.kind == "table"
                    for p in source[b.index - 1].iter(W + "p")]
    out_cells = [para_text(p) for t in xml_of(built_draft.output, "word/document.xml").iter(W + "tbl") for p in t.iter(W + "p")]
    assert out_cells == source_cells == ["类别", "样本数", "", "训练", "测试", "划痕", "1200[5]", "300", "污点", "900", "225"]


def test_bold_italic_underline_superscript_and_subscript_survive(built_draft):
    paragraphs = {para_text(p): p for p in output_paragraphs(built_draft.output)}

    def marks(p):
        out = []
        for r in p.findall(W + "r"):
            rpr = r.find(W + "rPr")
            kinds = [c.tag.split("}")[1] + (":" + c.get(W + "val") if c.get(W + "val") else "") for c in rpr] if rpr is not None else []
            out.append(("".join(t.text or "" for t in r.iter(W + "t")), kinds))
        return out

    line = paragraphs["本文的加粗、斜体、下划线文字，以及 x2 与 H2O 都要保留。"]
    assert [m for m in marks(line) if m[1]] == [
        ("加粗", ["b", "bCs"]), ("斜体", ["i", "iCs"]), ("下划线", ["u:single"]),
        ("2", ["vertAlign:superscript"]), ("2", ["vertAlign:subscript"]), ("", ["rStyle:FootnoteReference"])]
    abstract = paragraphs["针对工业表面缺陷检测问题，本文提出一种注意力机制改进的检测网络，面积为 m2。"]
    assert [m for m in marks(abstract) if m[1]] == [("注意力", ["b", "bCs"]), ("机制", ["i", "iCs"]), ("2", ["vertAlign:superscript"])]


def test_every_citation_mark_is_superscript_in_body_tables_captions_and_footnotes_but_not_in_reference_labels(built_draft):
    def runs(p):
        return [("".join(t.text or "" for t in r.iter(W + "t")),
                 r.find(f"{W}rPr/{W}vertAlign") is not None and r.find(f"{W}rPr/{W}vertAlign").get(W + "val") == "superscript")
                for r in p.findall(W + "r")]

    by_text = {para_text(p): p for p in output_paragraphs(built_draft.output)}
    body = by_text["近年来深度学习发展迅速[1]，在工业检测领域应用广泛[2,3]。详见项目主页。"]
    assert runs(body) == [("近年来深度学习发展迅速", False), ("[1]", True), ("，在工业检测领域应用广泛", False),
                          ("[2", True), (",", True), ("3]", True), ("。详见", False), ("。", False)]
    assert runs(by_text["图1-1 整体技术路线[4]"]) == [("图1-1 整体技术路线", False), ("[4]", True)]
    cell = next(p for t in xml_of(built_draft.output, "word/document.xml").iter(W + "tbl") for p in t.iter(W + "p") if para_text(p) == "1200[5]")
    assert runs(cell) == [("1200", False), ("[5]", True)]
    notes = xml_of(built_draft.output, "word/footnotes.xml")
    note = next(p for p in notes.iter(W + "p") if "补充说明" in para_text(p))
    assert runs(note) == [("", False), (" 作者的补充说明", False), ("[6]", True), ("。", False)]
    label = next(p for p in output_paragraphs(built_draft.output) if style_of(p) == "ThesisReference1")
    assert runs(label)[0] == ("[1]", False)  # the label of a reference entry is not a citation


def test_pictures_hyperlinks_footnotes_comments_and_the_ole_object_keep_their_relationship_ids(built_draft):
    out_rels, src_rels = rels_of(built_draft.output), rels_of(built_draft.source)
    ids = used_ids(built_draft.output)
    kinds = {out_rels[i][0].rsplit("/", 1)[-1] for i in ids if i in out_rels}
    assert {"image", "hyperlink", "oleObject"} <= kinds
    for rid in ids:
        assert rid in out_rels and rid in src_rels and out_rels[rid] == src_rels[rid], rid  # not renumbered, not retargeted
    assert any(v[0].endswith("/footnotes") for v in out_rels.values()) and any(v[0].endswith("/comments") for v in out_rels.values())
    document = xml_of(built_draft.output, "word/document.xml")
    assert document.find(f".//{W}footnoteReference").get(W + "id") == "1"
    assert [f.get(W + "id") for f in xml_of(built_draft.output, "word/footnotes.xml").findall(W + "footnote")] == ["-1", "0", "1"]
    comment_ids = {c.get(W + "id") for c in xml_of(built_draft.output, "word/comments.xml").findall(W + "comment")}
    assert comment_ids == {"0"}
    for tag in ("commentRangeStart", "commentRangeEnd", "commentReference"):
        assert document.find(f".//{W}{tag}").get(W + "id") == "0"
    assert "请补充依据" in "".join(xml_of(built_draft.output, "word/comments.xml").itertext())
    with zipfile.ZipFile(built_draft.output) as z:
        assert "word/embeddings/oleObject1.bin" in z.namelist() and "word/media/image1.png" in z.namelist()


def test_parts_that_python_docx_has_no_class_for_survive_the_copy(built_draft):
    with zipfile.ZipFile(built_draft.source) as z:
        before = set(z.namelist())
    with zipfile.ZipFile(built_draft.output) as z:
        after = set(z.namelist())
    kept = {"customXml/item1.xml", "customXml/itemProps1.xml", "word/embeddings/oleObject1.bin", "word/drawings/vmlDrawing1.vml",
            "word/comments.xml", "word/footnotes.xml", "word/numbering.xml", "word/media/image1.png", "docProps/core.xml"}
    assert kept <= before and kept <= after
    # what disappears is exactly what the build removes on purpose: the old headers, footers and style copy
    gone = {n for n in before - after}
    assert gone and all(re.fullmatch(r"word/(header|footer)\d+\.xml|word/stylesWithEffects\.xml", n) for n in gone)
    assert after - before == {n for n in after if re.fullmatch(r"word/(header|footer)\d+\.xml", n)} - before


def test_formulas_are_kept_and_equation_numbers_are_full_width_and_not_renumbered(built_draft):
    document = xml_of(built_draft.output, "word/document.xml")
    assert len(list(document.iter(M + "oMath"))) == 3 and len(list(document.iter(W + "object"))) == 1
    equations = [p for p in output_paragraphs(built_draft.output) if style_of(p) == "ThesisEquation"]
    assert [para_text(p) for p in equations] == ["\t\t（1-1）", "\t\t（1-2）", "\t\t（1-3）"]
    assert [len(p.findall(W + "r")) for p in equations] == [3, 3, 4]  # tab, number, tab (+ the object run)


def test_the_table_is_a_three_line_table_with_its_merges_and_a_repeating_header(built_draft):
    tbl = xml_of(built_draft.output, "word/document.xml").find(f".//{W}tbl")
    assert tbl.find(f".//{W}tblStyle") is None and tbl.find(f"{W}tblPr/{W}jc").get(W + "val") == "center"
    assert len(tbl.findall(f".//{W}tblHeader")) == 2 and len(tbl.findall(f".//{W}vMerge")) == 2 and len(tbl.findall(f".//{W}gridSpan")) == 1
    sizes = {b.tag.split("}")[1]: b.get(W + "sz") for b in tbl.find(f"{W}tblPr/{W}tblBorders") if b.get(W + "val") == "single"}
    assert sizes == {"top": "12", "bottom": "12"}
    after = [p for p in output_paragraphs(built_draft.output) if para_text(p) == "表中数据来自自建数据集。"][0]
    assert style_of(after) == "ThesisBodyAfterTable"


def test_references_keywords_and_the_math_variant_of_the_body_style(built_draft):
    paragraphs = output_paragraphs(built_draft.output)
    references = [p for p in paragraphs if style_of(p) == "ThesisReference1"]
    assert [para_text(p)[:6] for p in references] == ["[1]\t张三", "[2]\tLi", "[3]\t王五"]
    keywords = next(p for p in paragraphs if para_text(p).startswith("关键词："))
    assert [(para_text(r), r.find(f"{W}rPr/{W}b") is not None) for r in keywords.findall(W + "r")] == [
        ("关键词：", True), ("深度学习；缺陷检测；注意力机制", False)]
    assert style_of(next(p for p in paragraphs if para_text(p).startswith("这一句带批注"))) == "ThesisBodyMath"
    figure = next(p for p in paragraphs if style_of(p) == "ThesisFigure")
    assert figure.find(f".//{W}drawing") is not None


def test_cover_old_toc_old_headers_and_the_old_declaration_are_gone(built_draft):
    with zipfile.ZipFile(built_draft.output) as z:
        everything = "".join(z.read(n).decode("utf-8", "ignore") for n in z.namelist() if n.endswith((".xml", ".rels")))
        names = z.namelist()
    for gone in ("论文题目", "旧封面页眉", "旧正文页眉", "旧封面页脚", "旧正文页脚", "_Toc", "PAGEREF", "旧稿里的声明正文第一段"):
        assert gone not in everything, gone
    assert "这是一段测试用的声明文字" in everything  # the profile's declaration
    assert len([n for n in names if re.fullmatch(r"word/header\d+\.xml", n)]) == 12
    assert len([n for n in names if re.fullmatch(r"word/footer\d+\.xml", n)]) == 12
    assert not [n for n in names if "stylesWithEffects" in n]


def test_no_direct_formatting_is_left_on_paragraphs_and_runs(built_draft):
    document = xml_of(built_draft.output, "word/document.xml")
    for ppr in document.iter(W + "pPr"):
        if style_of(ppr.getparent()) != "DeclarationLine":  # the declaration page is written from the profile, with its own tab stops
            assert {c.tag.split("}")[1] for c in ppr} <= {"pStyle", "numPr", "sectPr"}
    allowed = {"rStyle", "b", "bCs", "i", "iCs", "vanish", "u", "vertAlign"}
    for rpr in document.iter(W + "rPr"):
        if rpr.getparent().tag == W + "r":
            assert {c.tag.split("}")[1] for c in rpr} <= allowed
    for tag in ("rFonts", "color", "sz", "szCs"):
        assert not list(document.iter(W + tag)), tag


def test_styles_come_from_the_profile_without_theme_fonts_and_keep_the_drafts_other_styles(built_draft):
    styles = xml_of(built_draft.output, "word/styles.xml")
    ids = {s.get(W + "styleId") for s in styles.findall(W + "style")}
    assert {"Heading1", "ThesisBody", "TOC1", "Hyperlink", "FootnoteText", "MyBody"} <= ids
    assert not [r for r in styles.iter(W + "rFonts") if any(k.endswith("Theme") for k in r.attrib)]
    heading = styles.xpath('w:style[@w:styleId="Heading1"]', namespaces={"w": W[1:-1]})[0]
    assert heading.find(f"{W}rPr/{W}rFonts").get(W + "eastAsia") == "黑体"
    numbering = xml_of(built_draft.output, "word/numbering.xml")
    assert not [r for r in numbering.iter(W + "rFonts") if any(k.endswith("Theme") for k in r.attrib)]


def test_settings_ask_for_a_field_update_keep_the_note_separators_and_have_no_template(built_draft):
    settings = xml_of(built_draft.output, "word/settings.xml")
    assert settings.find(W + "updateFields").get(W + "val") == "true"
    assert [n.get(W + "id") for n in settings.find(W + "footnotePr")] == ["-1", "0"]
    assert settings.find(W + "attachedTemplate") is None


def test_the_figure_and_table_lists_are_built_from_the_caption_styles(built_draft):
    instructions = [i.text for i in xml_of(built_draft.output, "word/document.xml").iter(W + "instrText")]
    assert any(t.strip() == 'TOC \\h \\z \\t "图题,1"' for t in instructions)
    assert any(t.strip() == 'TOC \\h \\z \\t "表题,1"' for t in instructions)
    assert any(t.strip().startswith("TOC \\o") for t in instructions)


XSD_DIR = os.environ.get("OOXML_XSD_DIR", "")


@pytest.mark.skipif(not (XSD_DIR and (Path(XSD_DIR) / "wml.xsd").is_file()), reason="set OOXML_XSD_DIR (see test_schema_validation.py)")
def test_every_wordprocessingml_part_of_the_output_is_schema_valid(built_draft):
    schema = etree.XMLSchema(etree.parse(str(Path(XSD_DIR) / "wml.xsd")))
    errors = []
    with zipfile.ZipFile(built_draft.output) as z:
        for name in z.namelist():
            if name.startswith("word/") and name.endswith(".xml") and "theme" not in name:
                root = etree.fromstring(z.read(name))
                for element in root.iter():
                    element.attrib.pop(MC + "Ignorable", None)
                if not schema.validate(root):
                    errors += [f"{name}:{e.line}: {e.message[:160]}" for e in list(schema.error_log)[:2]]
    assert errors == []


# ----- guards on the structure file ----------------------------------------------------------------

def test_a_draft_changed_after_analyze_is_refused(run_draft, tmp_path):
    run = run_draft()
    with zipfile.ZipFile(run.source, "a") as z:
        z.writestr("word/extra.txt", "x")
    with pytest.raises(StructureError, match="重新运行 analyze"):
        build_from_docx(run.structure, load_profile("bigc"), tmp_path / "again.docx")


def test_a_structure_that_does_not_fit_the_draft_is_refused(run_draft, tmp_path):
    run = run_draft()
    data = json.loads(run.structure.read_text(encoding="utf-8"))
    data["blocks"].pop()
    run.structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    with pytest.raises(StructureError, match="对不上"):
        build_from_docx(run.structure, load_profile("bigc"), tmp_path / "again.docx")
    data = json.loads(run.structure.read_text(encoding="utf-8"))
    data = json.loads(run.structure.read_text(encoding="utf-8"))
    for block in data["blocks"]:
        block["role"] = "table" if block["kind"] == "paragraph" and block["role"] == "body" else block["role"]
    run.structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    with pytest.raises(StructureError):
        build_from_docx(run.structure, load_profile("bigc"), tmp_path / "again.docx")


def test_blocks_with_a_low_confidence_must_be_confirmed_before_build(make_draft, tmp_path):
    from thesis_format.analyze.docx_analyzer import analyze_docx
    from thesis_format.errors import BuildError

    analyze_docx(make_draft(), tmp_path / "s.json")
    with pytest.raises(BuildError) as exc:
        build_from_docx(tmp_path / "s.json", load_profile("bigc"), tmp_path / "o.docx")
    assert "还有 1 个块的置信度低于 0.8" in str(exc.value) and "第 40 个块 heading_2（0.5）：实验设置" in str(exc.value)
    assert not (tmp_path / "o.docx").exists()
    data = json.loads((tmp_path / "s.json").read_text(encoding="utf-8"))
    data["blocks"][39]["confirmed"] = True  # accepting the analyzer's guess is a decision too
    (tmp_path / "s.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    assert build_from_docx(tmp_path / "s.json", load_profile("bigc"), tmp_path / "o.docx").problems == []


def test_the_output_must_not_be_the_draft_or_the_structure_file(run_draft):
    run = run_draft()
    from thesis_format.errors import BuildError

    for target in (run.source, run.structure):
        with pytest.raises(BuildError, match="覆盖原文件|覆盖"):
            build_from_docx(run.structure, load_profile("bigc"), target)


def test_unknown_list_names_are_refused(run_draft, tmp_path):
    run = run_draft()
    from thesis_format.errors import BuildError

    with pytest.raises(BuildError, match="lists"):
        build_from_docx(run.structure, load_profile("bigc"), tmp_path / "x.docx", ["pictures"])
```

```python path=tests/word_draft/test_problem_drafts.py
"""Each problem draft carries one known problem and must report exactly that one, nothing else."""
import zipfile

import pytest
from docx import Document
from lxml import etree

from thesis_format.analyze import docx_analyzer
from thesis_format.analyze.docx_preflight import RevisionError, UnsupportedDocxError
from thesis_format.analyze.docx_reader import W, para_text
from thesis_format.build.from_docx import build_from_docx
from thesis_format.errors import BuildError
from thesis_format.profile import load_profile

#: what every build of the compliant draft reports anyway: the comment notice and the two-row table header
BASELINE = {"comment", "table"}


def extra(result):
    return [w for w in result.warnings if w.kind not in BASELINE]


def captions(path):
    root = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
    return [para_text(p) for p in root.iter(W + "p") if p.find(f"{W}pPr/{W}pStyle") is not None
            and p.find(f"{W}pPr/{W}pStyle").get(W + "val") in ("FigureCaption", "TableCaption")]


def test_the_compliant_draft_reports_nothing_beyond_the_baseline(built_draft):
    assert extra(built_draft.result) == [] and built_draft.result.problems == []


def test_a_citation_in_a_heading_is_an_error_that_names_the_heading_and_writes_nothing(run_draft, tmp_path):
    with pytest.raises(BuildError) as exc:
        run_draft("heading_citation")
    assert "各级标题里不能有引用标注" in str(exc.value) and "1.1 研究背景[1]" in str(exc.value) and "第 19 个块" in str(exc.value)
    assert not (tmp_path / "out.docx").exists()


def test_tracked_changes_stop_analyze_and_also_build(run_draft, make_draft, tmp_path, monkeypatch):
    with pytest.raises(RevisionError, match="插入 1 处，删除 1 处"):
        run_draft("revisions")
    # a structure.json made by hand (or an older analyze) must not get past build either
    monkeypatch.setattr(docx_analyzer, "preflight", lambda doc: [])
    source = make_draft("revisions", name="r.docx")
    structure = tmp_path / "r.json"
    docx_analyzer.analyze_docx(source, structure)
    monkeypatch.undo()
    with pytest.raises(RevisionError):
        build_from_docx(structure, load_profile("bigc"), tmp_path / "r_out.docx")


def test_duplicate_figure_numbers_are_kept_as_written_for_check_to_report(run_draft):
    run = run_draft("duplicate_figure")
    assert extra(run.result) == [] and run.result.problems == []
    assert captions(run.output) == ["图1-1 整体技术路线[4]", "图1-1 第二张图", "表1-1 实验统计"]


def test_a_content_control_is_refused_with_its_position(run_draft):
    with pytest.raises(UnsupportedDocxError, match="第 20 个块是内容控件"):
        run_draft("unsupported_sdt")


def test_a_missing_abstract_is_an_error_unless_the_draft_is_partial(run_draft):
    with pytest.raises(BuildError, match="缺少摘要.*--partial"):
        run_draft("no_abstract")
    run = run_draft("no_abstract", partial=True)
    assert [w.kind for w in extra(run.result)] == ["part", "part"] and run.result.problems == []
    assert "初稿里缺少摘要的正文、关键词" in extra(run.result)[0].message and "初稿里缺少ABSTRACT的正文、关键词" in extra(run.result)[1].message
    assert len(run.result.plans) == 8 and len(Document(str(run.output)).sections) == 8


def test_a_second_level_heading_in_an_appendix_is_an_error(run_draft):
    with pytest.raises(BuildError, match="附录、致谢下面不能再分二级、三级标题"):
        run_draft("heading_in_appendix")


def test_a_text_box_is_reported_and_its_text_and_format_are_left_alone(run_draft):
    run = run_draft("textbox")
    assert [(w.kind, w.location) for w in extra(run.result)] == [("textbox", "第 20 个块")]
    document = zipfile.ZipFile(run.output).read("word/document.xml").decode()
    assert "文本框里的字" in document and '<w:sz w:val="40"/>' in document  # direct size kept inside the box


def test_a_picture_wider_than_the_text_block_is_reported_and_not_resized(run_draft):
    run = run_draft("wide_picture")
    (warning,) = extra(run.result)
    assert warning.kind == "picture" and "200 mm" in warning.message and "超过版心 150 mm" in warning.message
    document = zipfile.ZipFile(run.output).read("word/document.xml").decode()
    assert f'cx="{200 * 36000}"' in document


def test_a_gap_in_the_reference_numbers_is_reported_and_the_numbers_are_kept(run_draft):
    run = run_draft("reference_gap")
    (warning,) = extra(run.result)
    assert warning.kind == "reference" and "[4]" in warning.message and "[3]" in warning.message
    document = etree.fromstring(zipfile.ZipFile(run.output).read("word/document.xml"))
    labels = [para_text(p)[:3] for p in document.iter(W + "p")
              if p.find(f"{W}pPr/{W}pStyle") is not None and p.find(f"{W}pPr/{W}pStyle").get(W + "val") == "ThesisReference1"]
    assert labels == ["[1]", "[2]", "[4]"]


def test_a_chapter_number_that_differs_from_the_order_is_renumbered_with_a_warning(run_draft):
    run = run_draft("chapter_number_mismatch")
    (warning,) = extra(run.result)
    assert warning.kind == "heading" and "第三章" in warning.message and "第2章" in warning.message
    root = etree.fromstring(zipfile.ZipFile(run.output).read("word/document.xml"))
    assert "第2章  方法设计" in [para_text(p) for p in root.iter(W + "p")]


def test_a_comment_on_a_discarded_block_is_reported(make_draft, run_source):
    path = make_draft()
    doc = Document(str(path))
    doc.add_comment(doc.paragraphs[0].runs, text="封面上的批注", author="导师", initials="DS")  # a comment on the cover
    doc.save(str(path))
    result = run_source(path).result
    assert [(w.kind, w.location) for w in extra(result)] == [("discard", "第 1 个块")]
    assert "批注" in extra(result)[0].message and result.problems == []


def test_partial_keeps_an_abstract_whose_keywords_were_thrown_away(make_draft, tmp_path):
    import json

    from thesis_format.analyze.docx_analyzer import analyze_docx

    structure = tmp_path / "s.json"
    analyze_docx(make_draft(), structure)
    data = json.loads(structure.read_text(encoding="utf-8"))
    for block in data["blocks"]:
        if block["text"].startswith("关键词："):
            block["role"] = "discard"
        if block["text"] == "实验设置":
            block["role"], block["confirmed"] = "heading_3", True
    structure.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    with pytest.raises(BuildError, match="缺少摘要的关键词（角色 keywords）。.*--partial"):
        build_from_docx(structure, load_profile("bigc"), tmp_path / "o.docx")
    result = build_from_docx(structure, load_profile("bigc"), tmp_path / "o.docx", partial=True)
    assert [w.message for w in extra(result)] == ["初稿里缺少摘要的关键词（角色 keywords）"]
    assert any("本文提出一种" in t for t in [para_text(p) for p in Document(str(tmp_path / "o.docx")).element.body.iter(W + "p")])
```

- [ ] **Step 2: 运行，确认失败**

Run: `uv run pytest tests/word_draft/test_build_docx.py tests/word_draft/test_problem_drafts.py -q`
Expected: FAIL：收集阶段 `ModuleNotFoundError: No module named 'thesis_format.build.from_docx'`（两个文件各一个错误）。

- [ ] **Step 3: 写实现**

```python path=src/thesis_format/build/from_docx.py
"""Build a thesis .docx from a Word draft and its structure.json (spec 6.1, 7).

The draft is read into memory and changed there; the original file is never written. The body is
taken apart, the blocks are formatted in place (the very same XML elements, so every relationship
id stays valid) and put back in the order the profile asks for, between generated titles, the table
of contents, the declaration page and freshly written sections, headers and footers.
"""
from __future__ import annotations

import copy
import io
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from lxml import etree

from thesis_format.analyze import docx_patterns as pat
from thesis_format.analyze.docx_preflight import find_textboxes, preflight
from thesis_format.analyze.docx_reader import M, W, WP, body_blocks, para_text
from thesis_format.build import docx_blocks as blocks_
from thesis_format.build.docx_citations import has_citation, superscript_citations
from thesis_format.build.docx_clean import StyleMap, clean_note_part, clean_paragraph, fix_numbering, replace_styles
from thesis_format.build.docx_package import drop_old_parts, drop_unreferenced_relationships, verify_package
from thesis_format.build.from_markdown import BuildResult
from thesis_format.build.numbering import is_symbol_heading
from thesis_format.build.selfcheck import selfcheck
from thesis_format.errors import BuildError, refuse_overwrite
from thesis_format.layout.declaration import add_declaration
from thesis_format.layout.footnotes import _AFTER_FOOTNOTE_PR
from thesis_format.layout.package import save_document
from thesis_format.layout.sections import SectionPlan, close_section
from thesis_format.layout.settings import apply_settings
from thesis_format.layout.styles import style_id, text_style_id
from thesis_format.layout.toc import add_list, add_toc
from thesis_format.layout.xmlutil import append_to_body, new_paragraph, text_run
from thesis_format.profile import Profile
from thesis_format.report import BuildWarning
from thesis_format.structure import Structure, StructureError, load_structure, resolve_source

_TABLE_ROLES = {"table", "symbol_table", "equation", "discard"}
_HEADING_ROLES = ("heading_1", "heading_2", "heading_3", "conclusion", "references_heading", "acknowledgement",
                  "appendix_heading")
#: roles whose text gets the citation superscript (spec 6.1: body, tables, captions, footnotes)
_CITED_ROLES = {"body", "list_item", "figure_caption", "table_caption"}
_LIST_KEEPERS = {"body", "list_item", "abstract", "abstract_en"}


@dataclass
class Item:
    index: int
    element: etree._Element
    role: str


@dataclass
class _Unit:
    key: str  # chapter | references | appendix | acknowledgement | symbols
    lead: Item
    items: list[Item] = field(default_factory=list)


@dataclass
class _Part:
    group: str  # "front" | "body"
    header: str
    emit: Callable[[], None]


def _check_structure(structure: Structure, blocks: list[etree._Element]) -> None:
    if len(structure.blocks) != len(blocks):
        raise StructureError(
            f"structure.json 有 {len(structure.blocks)} 个块，初稿现在有 {len(blocks)} 个，对不上，请重新运行 analyze")
    for n, (b, element) in enumerate(zip(structure.blocks, blocks), start=1):
        is_table = element.tag == W + "tbl"
        if b.index != n or (b.kind == "table") != is_table:
            raise StructureError(f"第 {b.index} 个块和初稿对不上（类型不同），请重新运行 analyze")
        if is_table and b.role not in _TABLE_ROLES:
            raise StructureError(f"第 {b.index} 个块是表格，不能是 {b.role}")
        if not is_table and b.role in ("table", "symbol_table"):
            raise StructureError(f"第 {b.index} 个块是段落，不能是 {b.role}")


def _group(items: list[Item]) -> list[_Unit]:
    units: list[_Unit] = []
    for i, item in enumerate(items):
        if is_symbol_heading(items, i):
            units.append(_Unit("symbols", item, [items[i + 1]]))
            continue
        if item.role == "symbol_table" and units and units[-1].key == "symbols":
            continue
        key = {"heading_1": "chapter", "conclusion": "chapter", "references_heading": "references",
               "appendix_heading": "appendix", "acknowledgement": "acknowledgement"}.get(item.role)
        if key:
            units.append(_Unit(key, item))
        elif units:
            units[-1].items.append(item)
        else:
            raise BuildError(f"第 {item.index} 个块（{item.role}）前面没有标题。"
                             "请在 structure.json 里把它改成 discard，或者把它前面的标题改对")
    return units


def _heading_labels(profile: Profile, units: list[_Unit]) -> dict[int, str]:
    n = profile.numbering
    labels: dict[int, str] = {}
    chapter = section = subsection = 0
    for unit in units:
        if unit.key == "chapter":
            chapter += 1
            section = subsection = 0
            labels[unit.lead.index] = n.chapter.format(n=chapter)
            for item in unit.items:
                if item.role == "heading_2":
                    section += 1
                    subsection = 0
                    labels[item.index] = n.section.format(chapter=chapter, n=section)
                elif item.role == "heading_3":
                    subsection += 1
                    labels[item.index] = n.subsection.format(chapter=chapter, section=section, n=subsection)
        elif unit.key == "appendix":
            letter = _appendix_parts(unit.lead)[0]
            labels[unit.lead.index] = n.appendix.format(letter=letter)
    return labels


def _appendix_parts(item: Item) -> tuple[str, str]:
    match = pat.APPENDIX_RE.match(para_text(item.element).strip())
    if not match:
        raise BuildError(f"第 {item.index} 个块被标成附录标题，但文字不是「附录A …」的写法：{para_text(item.element)!r}")
    return match.group(1), match.group(2).strip()


def _has_inline_object(p: etree._Element) -> bool:
    """A formula, an object or a picture inside the text line: a fixed line height would clip it."""
    return any(next(p.iter(tag), None) is not None for tag in (M + "oMath", W + "object", W + "drawing", W + "pict"))


class _Builder:
    def __init__(self, doc, profile: Profile, styles: StyleMap, labels: dict[int, str]):
        self.doc, self.profile, self.styles, self.labels = doc, profile, styles, labels
        self.warnings: list[BuildWarning] = []
        self.reference_count = 0

    def warn(self, kind: str, item: Item | None, message: str) -> None:
        where = f"第 {item.index} 个块" if item else ""
        self.warnings.append(BuildWarning(kind, message, where))

    def put(self, element: etree._Element) -> None:
        append_to_body(self.doc, element)

    def cite(self, p: etree._Element) -> None:
        superscript_citations(p)

    # -- generated pieces
    def title(self, text: str, key: str = "heading_1") -> None:
        p = new_paragraph(style_id(key))
        p.append(text_run(text))
        self.put(p)

    # -- parts
    def abstract(self, key: str, items: list[Item], keywords: list[Item]) -> None:
        self.title(self.profile.parts[key].title)
        for item in items:
            clean_paragraph(item.element, text_style_id("body", math=_has_inline_object(item.element)), self.styles,
                            keep_numbering=True)
            self.put(item.element)
        for item in keywords:
            clean_paragraph(item.element, style_id("keywords"), self.styles)
            blocks_.bold_keywords_label(item.element)
            self.put(item.element)

    def heading(self, item: Item, key: str, level: int, label: str) -> None:
        """Format one heading: its hand-typed number is replaced by ``label``."""
        clean_paragraph(item.element, style_id(key), self.styles)
        number, _ = blocks_.renumber_heading(item.element, level, label, self.profile.numbering.heading_separator)
        if number and not _same_number(number, label):
            self.warn("heading", item, f"初稿写的编号是「{number}」，按顺序重新编号成「{label}」。"
                      "图、表、公式的编号和正文里的引用不会跟着改，请核对是否对得上")
        self.put(item.element)

    def chapter(self, unit: _Unit) -> None:
        lead = unit.lead
        if lead.role == "conclusion":
            clean_paragraph(lead.element, style_id("heading_1"), self.styles)
            blocks_.retitle(lead.element, f"{self.labels[lead.index]}{self.profile.numbering.heading_separator}"
                            f"{self.profile.parts['conclusion'].title}")
            self.put(lead.element)
        else:
            self.heading(lead, "heading_1", 1, self.labels[lead.index])
        self.blocks(unit.items, chapter=True)

    def simple_title(self, item: Item, key: str) -> None:
        clean_paragraph(item.element, style_id("heading_1"), self.styles)
        blocks_.retitle(item.element, self.profile.parts[key].title)
        self.put(item.element)

    def references(self, unit: _Unit) -> None:
        self.simple_title(unit.lead, "references")
        for item in unit.items:
            if item.role != "reference_item":
                raise BuildError(f"第 {item.index} 个块在「参考文献」下面，只能放参考文献条目（reference_item），现在是 {item.role}")
            self.reference_count += 1
            number = blocks_.format_reference(item.element, self.profile, self.styles, self.reference_count)
            if number != self.reference_count:
                self.warn("reference", item, f"参考文献编号是 [{number}]，按顺序应为 [{self.reference_count}]。编号保留初稿的写法，请核对正文引用")
            self.put(item.element)

    def appendix(self, unit: _Unit) -> None:
        _, rest = _appendix_parts(unit.lead)
        label = self.labels[unit.lead.index]
        clean_paragraph(unit.lead.element, style_id("heading_1"), self.styles)
        blocks_.retitle(unit.lead.element, label)
        self.put(unit.lead.element)
        if rest:
            self.title(rest, "appendix_title")
        self.blocks(unit.items, appendix=True)

    def acknowledgement(self, unit: _Unit) -> None:
        self.simple_title(unit.lead, "acknowledgement")
        self.blocks(unit.items)

    def symbols(self, unit: _Unit) -> None:
        self.simple_title(unit.lead, "symbols")
        table = unit.items[0]
        blocks_.restyle_table(table.element, self.profile, self.styles)
        for p in table.element.iter(W + "p"):
            self.cite(p)
        self.put(table.element)
        self.warn("table", table, "主要符号说明表保持初稿里的顺序，规范 3.4 要求按英文字母排序，请在 WPS 里核对")

    # -- blocks inside a chapter, an appendix or the acknowledgement
    def blocks(self, items: list[Item], *, appendix: bool = False, chapter: bool = False) -> None:
        last = ""
        for item in items:
            role, p = item.role, item.element
            after_table = last == "table"
            if role in ("body", "list_item"):
                key = "appendix_body" if appendix else "body"
                clean_paragraph(p, text_style_id(key, after_table=after_table, math=_has_inline_object(p)),
                                self.styles, keep_numbering=True)
                self.cite(p)
            elif role in ("heading_2", "heading_3"):
                if not chapter:
                    raise BuildError(f"第 {item.index} 个块是二、三级标题，但它不在某一章里。"
                                     "附录、致谢下面不能再分二级、三级标题，请在 structure.json 里把它改成 body 或 appendix_title")
                self.heading(item, role, int(role[-1]), self.labels[item.index])
                last = role
                continue
            elif role == "appendix_title":
                clean_paragraph(p, style_id("appendix_title"), self.styles)
            elif role == "figure":
                clean_paragraph(p, style_id("figure"), self.styles)
                for width in blocks_.wide_pictures(p, self.profile):
                    self.warn("picture", item, f"图片宽 {width:.0f} mm，超过版心 {self.profile.page.text_width.mm():.0f} mm，没有改动，请在 WPS 里缩小")
                if next(p.iter(WP + "anchor"), None) is not None:
                    self.warn("picture", item, "这张图片是浮动的（锚定在段落上），位置没有改动，请在 WPS 里核对")
            elif role in ("figure_caption", "table_caption"):
                clean_paragraph(p, style_id(role), self.styles)
                self.cite(p)
            elif role == "table":
                header_rows = blocks_.restyle_table(p, self.profile, self.styles)
                for cell_p in p.iter(W + "p"):
                    self.cite(cell_p)
                if header_rows > 1:
                    self.warn("table", item, f"表头按 {header_rows} 行处理（含合并单元格），请在 WPS 里核对表头线的位置")
            elif role == "equation":
                self.equation(item)
            else:
                raise BuildError(f"第 {item.index} 个块：{role} 不能出现在这个位置")
            self.put(p)
            last = "table" if role == "table" else role

    def equation(self, item: Item) -> None:
        p = item.element
        if p.tag == W + "tbl":
            blocks_.restyle_equation_table(p, self.profile, self.styles)
            return
        if blocks_.omml_width_mm(p, self.profile) > self.profile.equation.wide_threshold.mm():
            self.warn("equation", item, "公式可能比半个版心还宽，编号可能被挤到下一行；超宽公式请在 WPS 里改用三列表格排版")
        for message in blocks_.layout_equation(p, self.profile, self.styles):
            self.warn("equation", item, message)


def _same_number(hand: str, label: str) -> bool:
    """Does the hand-typed number say the same as the generated label (第3章 / 第三章 / 3.1 / (一))?"""
    typed, wanted = pat.numbers_in(hand), pat.numbers_in(label)
    return typed == wanted or (len(typed) == 1 and bool(wanted) and typed[-1] == wanted[-1])


def _plan_parts(profile: Profile, builder: _Builder, front: dict[str, list[Item]], units: list[_Unit],
                lists: list[str], partial: bool) -> list[_Part]:
    parts: list[_Part] = []
    by_key: dict[str, list[_Unit]] = {}
    for unit in units:
        by_key.setdefault(unit.key, []).append(unit)

    for key in profile.front_order:
        header = profile.part_header(key)
        if key in ("abstract", "abstract_en"):
            kw_role = "keywords" if key == "abstract" else "keywords_en"
            names = {key: "正文", kw_role: "关键词"}
            missing = [role for role in (key, kw_role) if not front.get(role)]
            if missing:
                message = f"初稿里缺少{profile.parts[key].title}的{'、'.join(names[r] for r in missing)}（角色 {'、'.join(missing)}）"
                if not partial:
                    raise BuildError(message + "。只处理部分章节的草稿，请加 --partial")
                builder.warnings.append(BuildWarning("part", message + ("，已跳过" if len(missing) == 2 else "")))
                if len(missing) == 2:
                    continue
            parts.append(_Part("front", header, lambda k=key, r=kw_role: builder.abstract(k, front.get(k, []), front.get(r, []))))
        elif key == "toc":
            parts.append(_Part("front", header, lambda: add_toc(builder.doc, profile)))
        elif key in ("figures", "tables") and key in lists:
            parts.append(_Part("front", header, lambda k=key: add_list(builder.doc, profile, k)))
        elif key == "symbols" and "symbols" in lists:
            if "symbols" not in by_key:
                raise BuildError("要生成主要符号说明表，初稿里需要「主要符号说明」标题和紧跟着的一张表格")
            parts.append(_Part("front", header, lambda u=by_key["symbols"][0]: builder.symbols(u)))

    for unit in by_key.get("chapter", []):
        if unit.lead.role == "conclusion":
            header = profile.part_header("conclusion")
        else:
            header = pat.strip_heading_number(para_text(unit.lead.element), 1)[1].strip()
        parts.append(_Part("body", header, lambda u=unit: builder.chapter(u)))

    for key in profile.back_order:
        if key == "references":
            for unit in by_key.get("references", []):
                parts.append(_Part("body", profile.part_header("references"), lambda u=unit: builder.references(u)))
        elif key == "appendix":
            for unit in by_key.get("appendix", []):
                _, title = _appendix_parts(unit.lead)
                parts.append(_Part("body", title or builder.labels[unit.lead.index], lambda u=unit: builder.appendix(u)))
        elif key == "acknowledgement":
            for unit in by_key.get("acknowledgement", []):
                parts.append(_Part("body", profile.part_header("acknowledgement"),
                                   lambda u=unit: builder.acknowledgement(u)))
        elif key == "declaration":
            parts.append(_Part("body", profile.part_header("declaration"), lambda: add_declaration(builder.doc, profile)))
    return parts


def _anchors_lost(element: etree._Element) -> list[str]:
    lost = []
    if any(next(element.iter(W + t), None) is not None for t in ("commentReference", "commentRangeStart")):
        lost.append("批注")
    if any(next(element.iter(W + t), None) is not None for t in ("footnoteReference", "endnoteReference")):
        lost.append("脚注或尾注")
    return lost


def _clean_notes(doc, styles: StyleMap) -> None:
    """Footnotes and endnotes: one style, no direct formatting, citation marks as superscript."""
    for rel in doc.part.rels.values():
        if rel.is_external or rel.reltype not in (RT.FOOTNOTES, RT.ENDNOTES):
            continue
        part = rel.target_part
        root = part.element if hasattr(part, "element") else etree.fromstring(part.blob)
        clean_note_part(root, styles)
        for p in root.iter(W + "p"):
            superscript_citations(p)
        if not hasattr(part, "element"):
            part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _restore_note_settings(doc, old_settings: etree._Element) -> None:
    """``apply_settings`` writes a new settings.xml; footnote and endnote properties name the separator notes."""
    root = doc.settings.element
    after = _AFTER_FOOTNOTE_PR - {"endnotePr"}
    for tag in ("footnotePr", "endnotePr"):
        found = old_settings.find(W + tag)
        if found is None:
            continue
        mark = copy.deepcopy(found)
        for child in root:
            if etree.QName(child).localname in after:
                child.addprevious(mark)
                break
        else:
            root.append(mark)


def build_from_docx(structure_path: Path, profile: Profile, output: Path, lists: list[str] | None = None,
                    partial: bool = False) -> BuildResult:
    refuse_overwrite(output, structure_path)
    structure = load_structure(structure_path)
    source = resolve_source(structure, structure_path)
    refuse_overwrite(output, source)
    lists = list(structure.options.lists if lists is None else lists)
    bad = [x for x in lists if x not in ("figures", "tables", "symbols")]
    if bad:
        raise BuildError(f"lists 只能取 figures、tables、symbols，收到 {bad}")

    doc = Document(io.BytesIO(source.read_bytes()))  # the original file is only read; this is the copy
    notices = preflight(doc)  # tracked changes stop the run before anything else is said
    pending = structure.needs_review()
    if pending:
        listing = "\n".join(f"  第 {b.index} 个块 {b.role}（{b.confidence}）：{b.text}" for b in pending)
        raise BuildError(
            f"还有 {len(pending)} 个块的置信度低于 0.8，需要先确认：\n{listing}\n"
            "请在 structure.json 里把 role 改对（或者认可现在的 role），再把这些块的 confirmed 设为 true")
    blocks = body_blocks(doc)
    _check_structure(structure, blocks)
    warnings = [BuildWarning("comment", n) for n in notices]
    warnings += [BuildWarning("textbox", "文本框或形状里的文字没有套用格式，请在 WPS 里手动检查", f"第 {i} 个块")
                 for i in find_textboxes(doc)]

    items, dropped = [], []
    for block, element in zip(structure.blocks, blocks):
        (dropped if block.role == "discard" else items).append(Item(block.index, element, block.role))
    for item in dropped:
        lost = _anchors_lost(item.element)
        if lost:
            warnings.append(BuildWarning("discard", f"被丢弃的内容里有{'、'.join(lost)}，它们失去了在正文里的位置", f"第 {item.index} 个块"))
    titles = [i for i in items if i.role in _HEADING_ROLES and has_citation(para_text(i.element))]
    if titles:
        listing = "\n".join(f"  第 {i.index} 个块：{para_text(i.element).strip()}" for i in titles)
        raise BuildError(f"各级标题里不能有引用标注，程序不自动改，请在初稿里改掉再重新运行：\n{listing}")

    front: dict[str, list[Item]] = {}
    for item in items:
        if item.role in ("abstract", "abstract_en", "keywords", "keywords_en"):
            front.setdefault(item.role, []).append(item)
    body_items = [i for i in items if i.role not in ("abstract", "abstract_en", "keywords", "keywords_en")]
    units = _group(body_items)
    present = {"figures": any(i.role == "figure_caption" for i in body_items),
               "tables": any(i.role == "table_caption" for i in body_items)}
    empty = [x for x in lists if present.get(x) is False]
    lists = [x for x in lists if x not in empty]
    for key in empty:
        what = "图" if key == "figures" else "表"
        warnings.append(BuildWarning("lists", f"设置了{what}清单，但初稿里没有{what}题，已不生成{what}清单页"))
    if "symbols" not in lists and any(u.key == "symbols" for u in units):
        warnings.append(BuildWarning("lists", "初稿里有主要符号说明表，但没有选择 symbols，已省略"))

    # take the body apart: the blocks are put back, formatted, in the order of the profile
    body = doc.element.body
    for child in list(body):
        if child.tag != W + "sectPr":
            body.remove(child)
    old_settings = copy.deepcopy(doc.settings.element)
    styles = replace_styles(doc, profile)
    fix_numbering(doc, styles)
    _clean_notes(doc, styles)
    drop_old_parts(doc)

    builder = _Builder(doc, profile, styles, _heading_labels(profile, units))
    builder.warnings = warnings
    parts = _plan_parts(profile, builder, front, units, lists, partial)

    plans: list[SectionPlan] = []
    previous_group = None
    for n, part in enumerate(parts):
        part.emit()
        fmt = profile.page_numbers.front_format if part.group == "front" else profile.page_numbers.body_format
        plan = SectionPlan(part.group, part.header, fmt, 1 if part.group != previous_group else None)
        previous_group = part.group
        close_section(doc, plan, profile, last=n == len(parts) - 1, warnings=builder.warnings)
        plans.append(plan)

    apply_settings(doc, profile)
    _restore_note_settings(doc, old_settings)
    drop_unreferenced_relationships(doc.part, doc.element)
    settings_part = next(rel.target_part for rel in doc.part.rels.values() if rel.reltype == RT.SETTINGS)
    drop_unreferenced_relationships(settings_part, settings_part.element)
    output.parent.mkdir(parents=True, exist_ok=True)
    save_document(doc, output)
    problems = selfcheck(output, profile, plans, lists) + verify_package(output)
    return BuildResult(output, builder.warnings, plans, problems, lists)
```

- [ ] **Step 4: 运行，确认通过**

Run: `uv run pytest tests/word_draft/test_build_docx.py tests/word_draft/test_problem_drafts.py -q`
Expected: `37 passed, 1 skipped`（跳过的是需要 XSD 的 schema 校验）。

Run: `OOXML_XSD_DIR=$(cat <临时目录>/p1_xsd_dir) uv run pytest tests/word_draft/test_build_docx.py -q`
Expected: `25 passed`，含 schema 校验。

- [ ] **Step 5: 跑 word_draft 的全部测试，确认前面几个任务没被破坏**

Run: `uv run pytest tests/word_draft -q`
Expected: `168 passed, 2 skipped`（P3 前面七个任务的全部测试，`test_cli_docx.py` 在下一个任务里才有）。

- [ ] **Step 6: 提交**

```bash
git add src/thesis_format/build/from_docx.py \
  tests/word_draft/test_build_docx.py \
  tests/word_draft/test_problem_drafts.py
git commit -m "feat(build): build a thesis from a Word draft in a copy of the file" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 9: 命令行：analyze 认 .docx，build 按源文件类型分派

`analyze` 按扩展名分派：`.md`、`.markdown` 走 Markdown，`.docx` 走新的 `analyze_docx`，其他报错退出码 2。`build` 读 `structure.json` 里的 `source`，是 `.docx` 就走 `build_from_docx`，否则走 `build_from_markdown`；新增 `--partial`，只对 Word 初稿有意义，对 Markdown 用会退出码 2。沿用 P2 的约定：错误用中文打印到 stderr 退出码 1，警告打印到 stderr，覆盖保护和 sha256 校验在各自的 `build` 函数里。

两处需要补的：`main` 要把「不是有效的 .docx 文件」（`PackageNotFoundError`、`BadZipFile`）也当中文报错处理，不能给用户一屏 traceback；analyze 打印低置信度的块时，Word 初稿说「第 N 个块」，Markdown 仍然说「第 N 行」。

`tests/test_cli_analyze.py` 里有一个测试 `test_analyze_rejects_word_input_for_now`，断言 `.docx` 不支持，现在不成立了，换成两个：其他扩展名被拒绝；坏的 `.docx` 给中文报错没有 traceback。这个文件的其余测试不变，下面给出完整文件。

**Files:**
- Create: `tests/word_draft/test_cli_docx.py`
- Modify: `src/thesis_format/cli.py`
- Modify: `tests/test_cli_analyze.py`
- Test: `tests/test_cli_analyze.py`
- Test: `tests/word_draft/test_cli_docx.py`

- [ ] **Step 1: 写失败的测试**

```python path=tests/test_cli_analyze.py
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


def test_analyze_rejects_other_input_types(tmp_path, capsys):
    (tmp_path / "a.txt").write_bytes(b"x")
    assert main(["analyze", str(tmp_path / "a.txt"), "-o", str(tmp_path / "s.json")]) == 2
    assert "只支持 .md 和 .docx" in capsys.readouterr().err


def test_analyze_reports_a_file_that_is_not_a_docx_without_a_traceback(tmp_path, capsys):
    (tmp_path / "a.docx").write_bytes(b"x")
    assert main(["analyze", str(tmp_path / "a.docx"), "-o", str(tmp_path / "s.json")]) == 1
    err = capsys.readouterr().err
    assert "不是有效的 .docx 文件" in err and "Traceback" not in err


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


def test_cli_reports_a_non_utf8_file_without_a_traceback(tmp_path, capsys):
    path = tmp_path / "t.md"
    path.write_bytes("---\nabstract: 摘要\n---\n\n# 引言\n".encode("gbk"))
    assert main(["analyze", str(path), "-o", str(tmp_path / "s.json")]) == 1
    err = capsys.readouterr().err
    assert "文件不是 UTF-8 编码，请另存为 UTF-8" in err and "Traceback" not in err
    assert not (tmp_path / "s.json").exists()


def test_cli_accepts_a_utf8_bom_file(md_file, tmp_path):
    path = md_file("# 引言\n\n正文。\n")
    path.write_bytes(b"\xef\xbb\xbf" + path.read_bytes())
    assert main(["analyze", str(path), "-o", str(tmp_path / "s.json")]) == 0
```

```python path=tests/word_draft/test_cli_docx.py
import json

from thesis_format.cli import main


def test_analyze_a_draft_prints_notices_and_the_blocks_that_need_review(make_draft, tmp_path, capsys):
    draft = make_draft()
    assert main(["analyze", str(draft), "-o", str(tmp_path / "s.json")]) == 0
    out = capsys.readouterr().out
    assert "已写入" in out and "提示：初稿里有 1 条批注，批注会保留在副本里。" in out
    assert "有 1 个块置信度低于 0.8" in out and "第 40 个块 heading_2（0.5）：实验设置" in out
    data = json.loads((tmp_path / "s.json").read_text(encoding="utf-8"))
    assert data["source"] == "draft.docx" and data["blocks"][0]["role"] == "discard"


def test_analyze_stops_on_tracked_changes_with_a_chinese_message_and_exit_code_one(make_draft, tmp_path, capsys):
    assert main(["analyze", str(make_draft("revisions")), "-o", str(tmp_path / "s.json")]) == 1
    err = capsys.readouterr().err
    assert "错误：初稿里有修订（插入 1 处，删除 1 处）" in err and "接受或拒绝" in err and "Traceback" not in err
    assert not (tmp_path / "s.json").exists()


def test_build_picks_the_word_path_from_the_structure_file_and_prints_warnings(make_draft, tmp_path, capsys):
    draft = make_draft()
    main(["analyze", str(draft), "-o", str(tmp_path / "s.json")])
    data = json.loads((tmp_path / "s.json").read_text(encoding="utf-8"))
    for block in data["blocks"]:
        if block["text"] == "实验设置":
            block["role"], block["confirmed"] = "heading_3", True
    (tmp_path / "s.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    capsys.readouterr()
    assert main(["build", str(tmp_path / "s.json"), "--school", "bigc", "-o", str(tmp_path / "out.docx"), "--lists", "figures,tables"]) == 0
    captured = capsys.readouterr()
    assert f"已生成 {tmp_path / 'out.docx'}：12 节" in captured.out and "自检通过" in captured.out
    assert "警告 [table] 第 32 个块: 表头按 2 行处理" in captured.err
    assert (tmp_path / "out.docx").is_file()


def test_a_draft_without_an_abstract_needs_partial(make_draft, tmp_path, capsys):
    draft = make_draft("no_abstract")
    main(["analyze", str(draft), "-o", str(tmp_path / "s.json")])
    data = json.loads((tmp_path / "s.json").read_text(encoding="utf-8"))
    for block in data["blocks"]:
        if block["text"] == "实验设置":
            block["role"], block["confirmed"] = "heading_3", True
    (tmp_path / "s.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    capsys.readouterr()
    args = ["build", str(tmp_path / "s.json"), "--school", "bigc", "-o", str(tmp_path / "out.docx")]
    assert main(args) == 1
    assert "只处理部分章节的草稿，请加 --partial" in capsys.readouterr().err
    assert not (tmp_path / "out.docx").exists()
    assert main(args + ["--partial"]) == 0
    assert "警告 [part]" in capsys.readouterr().err


def test_build_refuses_to_overwrite_the_draft_and_partial_is_for_word_only(make_draft, tmp_path, capsys, md_file):
    draft = make_draft()
    main(["analyze", str(draft), "-o", str(tmp_path / "s.json")])
    capsys.readouterr()
    before = draft.read_bytes()
    assert main(["build", str(tmp_path / "s.json"), "--school", "bigc", "-o", str(draft)]) == 1
    assert "覆盖原文件" in capsys.readouterr().err and draft.read_bytes() == before
    md = md_file("# 引言\n\n正文。\n")
    main(["analyze", str(md), "-o", str(tmp_path / "m.json")])
    capsys.readouterr()
    assert main(["build", str(tmp_path / "m.json"), "--school", "bigc", "-o", str(tmp_path / "m.docx"), "--partial"]) == 2
    assert "--partial 只用于 Word 初稿" in capsys.readouterr().err
```

- [ ] **Step 2: 运行，确认失败**

Run: `uv run pytest tests/test_cli_analyze.py tests/word_draft/test_cli_docx.py -q`
Expected: FAIL：`7 failed, 8 passed`。失败的是 `test_cli_analyze.py` 里新的两个（`.txt` 的报错文字不对、坏 `.docx` 退出码是 2），和 `test_cli_docx.py` 的 5 个（analyze 还说「Word 初稿的识别还没有实现」）。

- [ ] **Step 3: 写实现**

下面是 `cli.py` 的完整新内容（比 P2 多了 `.docx` 分派、`--partial`、`.docx` 打不开的中文报错）：

```python path=src/thesis_format/cli.py
"""Command line entry point for thesis-format."""

from __future__ import annotations

import argparse
import sys
import zipfile
from pathlib import Path

from docx.opc.exceptions import PackageNotFoundError

from thesis_format import __version__
from thesis_format.analyze.docx_analyzer import analyze_docx
from thesis_format.analyze.markdown_analyzer import analyze_markdown
from thesis_format.build.from_docx import build_from_docx
from thesis_format.build.from_markdown import build_from_markdown
from thesis_format.errors import BuildError, MarkdownError
from thesis_format.profile import ProfileError, load_profile
from thesis_format.structure import StructureError, load_structure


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
    analyze.add_argument("input", help="Markdown（.md）或 Word 初稿（.docx）")
    analyze.add_argument("-o", "--output", required=True, help="structure.json 的输出路径")

    build = sub.add_parser("build", help="按 structure.json 和学校配置生成 .docx")
    build.add_argument("structure", help="analyze 输出的 structure.json")
    build.add_argument("--school", required=True, help="学校名（如 bigc）或 profile.yaml 的路径")
    build.add_argument("-o", "--output", required=True, help="输出的 .docx")
    build.add_argument("--lists", help="覆盖 structure.json 里的清单选项，逗号分隔：figures,tables,symbols")
    build.add_argument("--partial", action="store_true",
                       help="只对 Word 初稿有效：初稿只有部分章节时，缺少摘要、ABSTRACT 只给警告，不报错")
    return parser


def _analyze(args) -> int:
    source = Path(args.input)
    suffix = source.suffix.lower()
    word = suffix == ".docx"
    if suffix in (".md", ".markdown"):
        structure = analyze_markdown(source, Path(args.output))
        notices: list[str] = []
    elif word:
        analysis = analyze_docx(source, Path(args.output))
        structure, notices = analysis.structure, analysis.notices
    else:
        print(f"错误：不支持的输入类型 {source.suffix}，只支持 .md 和 .docx", file=sys.stderr)
        return 2
    print(f"已写入 {args.output}：{len(structure.blocks)} 个块，清单：{', '.join(structure.options.lists) or '无'}")
    for notice in notices:
        print(f"提示：{notice}")
    review = structure.needs_review()
    if review:
        print(f"有 {len(review)} 个块置信度低于 0.8，请逐个确认（改 structure.json 里的 role，并把 confirmed 设为 true）：")
        for block in review:
            where = f"第 {block.index} 个块" if word else f"第 {block.index} 行"
            print(f"  {where} {block.role}（{block.confidence}）：{block.text}")
    return 0


def _build(args) -> int:
    profile = load_profile(args.school)
    lists = None
    if args.lists is not None:
        lists = [x.strip() for x in args.lists.split(",") if x.strip()]
    structure_path = Path(args.structure)
    word = Path(load_structure(structure_path).source).suffix.lower() == ".docx"
    if args.partial and not word:
        print("错误：--partial 只用于 Word 初稿。", file=sys.stderr)
        return 2
    if word:
        result = build_from_docx(structure_path, profile, Path(args.output), lists, args.partial)
    else:
        result = build_from_markdown(structure_path, profile, Path(args.output), lists)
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
    except (MarkdownError, StructureError, ProfileError, BuildError, OSError, UnicodeDecodeError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1
    except (PackageNotFoundError, zipfile.BadZipFile):
        print("错误：不是有效的 .docx 文件（.doc 请先在 Word 或 WPS 里另存为 .docx）", file=sys.stderr)
        return 1
```

- [ ] **Step 4: 运行，确认通过**

Run: `uv run pytest tests/test_cli_analyze.py tests/word_draft/test_cli_docx.py tests/test_cli_build.py -q`
Expected: `20 passed`（`test_cli_build.py` 的 5 个是 P2 的 build 测试，Markdown 路线不受影响）。

- [ ] **Step 5: 提交**

```bash
git add src/thesis_format/cli.py \
  tests/test_cli_analyze.py \
  tests/word_draft/test_cli_docx.py
git commit -m "feat(cli): analyze and build accept Word drafts" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```

### Task 10: 收尾验证：全量测试、schema 校验、用命令行把样本草稿完整走一遍

这个任务不写代码，是在交给用户之前自己先把整条路走一遍：全量测试（含 P2 的 471 个）、schema 校验、再用真正的命令行跑一次（和用户之后会做的一样：analyze、确认、build），并且用两个小脚本做「内容有没有丢」的对账。这两个脚本在人工检查点里也要用。

- [ ] **Step 1: 跑全量测试**

Run: `uv run pytest -q`
Expected: `645 passed, 3 skipped`（3 个是需要 XSD 的 schema 测试：P2 的 1 个、P3 的 2 个）。

Run: `OOXML_XSD_DIR=$(cat <临时目录>/p1_xsd_dir) uv run pytest -q`
Expected: `648 passed`。

- [ ] **Step 2: 用命令行走一遍样本草稿**

下面这一段在临时目录里生成样本草稿，跑 analyze，按真人的做法把唯一的低置信度块（「实验设置」）改成 `heading_3` 并确认，再 build，然后做三项检查：
1. 列出所有被 `discard` 的块（「内容有没有丢」的第一道检查：这些必须是封面、旧目录、旧声明页，没有正文）；
2. 逐段文字对账：初稿里应该保留的正文、列表项、摘要、关键词、图题、表题的文字，和副本里对应样式的段落一一对上（多了或少了都会打印）；
3. 包的关系和内容类型一致。

Run（在仓库根目录）：

```bash
WORK=$(mktemp -d)
uv run python - "$WORK" <<'EOF'
import sys
from pathlib import Path
sys.path.insert(0, "tests/word_draft")
sys.path.insert(0, "examples/bigc-sample")
from docx_samples import make_compliant_draft
from make_images import write_png
work = Path(sys.argv[1])
write_png(work / "fig.png", 120, 80)
make_compliant_draft(work / "初稿.docx", work / "fig.png")
EOF
uv run thesis-format analyze "$WORK/初稿.docx" -o "$WORK/structure.json"
uv run python - "$WORK/structure.json" <<'EOF'
import json, sys
path = sys.argv[1]
data = json.load(open(path, encoding="utf-8"))
for block in data["blocks"]:
    if block["confidence"] < 0.8:
        block["role"], block["confirmed"] = "heading_3", True
json.dump(data, open(path, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
EOF
uv run thesis-format build "$WORK/structure.json" --school bigc -o "$WORK/初稿_排版.docx" --lists figures,tables
echo "--- 被丢弃的块"
uv run python - "$WORK/structure.json" <<'EOF'
import json, sys
data = json.load(open(sys.argv[1], encoding="utf-8"))
for b in data["blocks"]:
    if b["role"] == "discard" and b["text"].strip():
        print(f'{b["index"]:>4}  {b["confidence"]:.2f}  {b["text"]}')
EOF
echo "--- 文字对账"
uv run python - "$WORK/structure.json" "$WORK/初稿_排版.docx" <<'EOF'
import sys
from collections import Counter
from pathlib import Path

from docx import Document

from thesis_format.analyze.docx_reader import W, body_blocks, para_text
from thesis_format.structure import load_structure

structure_path, output = Path(sys.argv[1]), Path(sys.argv[2])
structure = load_structure(structure_path)
source = body_blocks(Document(str((structure_path.parent / structure.source).resolve())))
roles = {"body", "list_item", "abstract", "abstract_en", "keywords", "keywords_en", "figure_caption", "table_caption"}
styles = {"ThesisBody", "ThesisBodyMath", "ThesisBodyAfterTable", "ThesisAppendixBody", "ThesisKeywords",
          "FigureCaption", "TableCaption"}
expected = Counter(para_text(source[b.index - 1]) for b in structure.blocks if b.role in roles)
body = Document(str(output)).element.body
actual = Counter()
for p in body.iterchildren(W + "p"):
    style = p.find(f"{W}pPr/{W}pStyle")
    if style is not None and style.get(W + "val") in styles:
        actual[para_text(p)] += 1
missing, extra = expected - actual, actual - expected
for text in missing:
    print("初稿里有、副本里没有：", text)
for text in extra:
    print("副本里有、初稿里没有：", text)
tables_in = sum(1 for b in structure.blocks if b.kind == "table" and b.role != "discard")
tables_out = len(list(body.iterchildren(W + "tbl")))
print(f"文字对账：{sum(expected.values())} 段，{'一致' if not missing and not extra else '有差异'}；表格：初稿 {tables_in} 张，副本 {tables_out} 张")
EOF
echo "--- 包的一致性"
uv run python -c "import sys; from pathlib import Path; from thesis_format.build.docx_package import verify_package; print(verify_package(Path(sys.argv[1])) or '关系和内容类型一致')" "$WORK/初稿_排版.docx"
```

Expected: 依次看到：analyze 打印 `已写入 …：56 个块，清单：无`、`提示：初稿里有 1 条批注，批注会保留在副本里。`、`有 1 个块置信度低于 0.8` 和 `第 40 个块 heading_2（0.5）：实验设置`；build 打印两条警告（`[comment]` 一条、`[table] 第 32 个块: 表头按 2 行处理` 一条）、`已生成 …：12 节` 和 `自检通过`；被丢弃的块列出 14 行文字：封面三行、`摘 要`、`ABSTRACT`、`目 录`、三条旧目录条目、`独创性声明` 到 `本人完全了解…` 五行；`文字对账：20 段，一致；表格：初稿 1 张，副本 1 张`；最后一行 `关系和内容类型一致`。

- [ ] **Step 3: 确认工作区干净**

Run: `git status --short`
Expected: 没有输出：所有文件都在前面的任务里提交过了，临时目录里的样本草稿不在仓库里。

### Task 11: 人工检查点：请用户拿自己的真实初稿，在 WPS 里核对

**这个任务不写代码。** 前面的测试证明结构对、关系完好、文字没丢、命令跑得通；证明不了真实初稿上识别得准不准、页面上看着对不对、真实的 MathType 对象有没有被碰坏。下面是请用户做的事和一份逐项清单。**这一步通过之前，不要开始 P4。**

**Files:**
- 要核对的文件：用户自己的初稿，`structure.json`，排版副本
- 要写的记录：`docs/reports/p3-manual-check.md`
- 参照：设计文档 §6.1、§7，P2 的 `docs/reports/p2-manual-check.md`

- [ ] **Step 1: 请用户准备一份真实初稿**

请用户选一份**自己的真实 Word 初稿**，最好是开题报告或者一章草稿，要包含：图片、MathType 公式（或者 Word 公式）、表格（最好有合并单元格）、脚注、批注、手打的编号。条件：

1. 是 `.docx`（`.doc` 要先在 Word 或 WPS 里另存为 `.docx`）。
2. 没有修订：有的话先在 WPS 或 Word 里「接受或拒绝全部修订」，保存。
3. **先留一份原稿的备份**（程序不会改原文件，但这一步是习惯，万一用户另存时覆盖了）。
4. 如果初稿只是一部分（没有摘要、ABSTRACT），build 时要加 `--partial`；缺的部分会作为警告列出。
5. **如果用户愿意，请这份文件的一份拷贝（去掉敏感内容）也提供出来**，路线图说真实保存过的 MathType 样本要提交到仓库当测试样本，**提交之前必须先问用户**。

- [ ] **Step 2: analyze，处理低置信度的块**

在仓库根目录运行（`初稿.docx` 换成用户的文件）：

Run（在仓库根目录）：

```bash
uv run thesis-format analyze trial/初稿.docx -o trial/structure.json
```

Expected: 打印块数、提示（批注、文本框、没识别到的部分）和所有置信度低于 0.8 的块（`第 N 个块 角色（置信度）：文字`）。有修订时会报错并列出数量，请用户先处理修订。

然后请用户和你一起看 `structure.json`：

- 每个低置信度的块，问用户它实际是什么，把 `role` 改对，`confirmed` 设为 `true`。认可分析结果也要把 `confirmed` 设为 `true`，否则 build 不会运行。
- 用下面的命令把所有被丢弃的块列出来，请用户确认它们真的是封面、旧目录、旧声明页、空段落，**没有正文**：

Run（在仓库根目录）：

```bash
uv run python - trial/structure.json <<'EOF'
import json, sys
data = json.load(open(sys.argv[1], encoding="utf-8"))
for b in data["blocks"]:
    if b["role"] == "discard" and b["text"].strip():
        print(f'{b["index"]:>4}  {b["confidence"]:.2f}  {b["text"]}')
EOF
```

Expected: 每行一个被丢弃的块；用户看过没有正文被丢弃。封面规则的置信度是 0.9（找到了摘要、目录类标题）或 0.6（只找到了「第N章」）。

- [ ] **Step 3: build，做程序能做的对账**

Run（在仓库根目录）：

```bash
uv run thesis-format build trial/structure.json --school bigc -o trial/初稿_排版.docx --lists figures,tables
```

Expected: `已生成 …`，警告逐条看（图片太宽、浮动图片、文本框、公式可能太宽、编号对不上、表头行数、参考文献编号不连续、符号表顺序），最后 `自检通过`。加 `--partial` 的情形下会多出 `[part]` 警告。

然后把 Task 10 第 2 步里的「文字对账」脚本换成用户的路径再跑一次（`$WORK/structure.json` 换成 `trial/structure.json`，`$WORK/初稿_排版.docx` 换成 `trial/初稿_排版.docx`）。预期 `一致`；有差异时脚本会打印每一段，**差异可能是用户在 structure.json 里改了角色造成的，也可能是 bug，请逐条判断**。

- [ ] **Step 4: 用户在 WPS 里打开排版副本，逐项核对**

请用户：打开 `初稿_排版.docx`，弹出「更新域」就选「是」；Ctrl+A、F9 更新全部域（目录选「更新整个目录」）；再和原稿并排打开，逐项核对下面的清单。不对的项记下项号、截图、在哪一页，**不要在副本里手改**。本机没有 Word，只记 WPS。下面所有项都是 **【需在 WPS 里人工核对】**，预期是按配置推出来的，不是渲染出来的。

**A. 内容有没有丢**

| # | 项目 | 怎么看 | 预期 |
|---|---|---|---|
| A1 | 被丢弃的块 | 步骤 2 里列出的清单，对照原稿 | 只有封面、旧目录、旧声明页、空段落；没有正文、没有图、没有表 |
| A2 | 文字对账 | 步骤 3 的脚本输出 | `一致`；差异逐条解释清楚 |
| A3 | 逐章翻 | 原稿和副本并排，从头翻到尾 | 每一段、每一张图、每一张表、每一条脚注都在；顺序和原稿一致（摘要、目录、各章、结论、参考文献、附录、致谢、声明按配置排，原稿里顺序不同的会被调整） |
| A4 | 字数 | WPS「审阅 → 字数统计」两边各看一次 | 副本字数 = 原稿字数 − 被丢弃块的字数 + 程序生成的标题、目录占位文字、声明页（差几百字以内是正常的；差几千字要查） |
| A5 | 手写编号 | 看图题、表题、公式编号、正文里的「如图2-3所示」 | **和原稿一致，没有被改**（程序只重编标题）；原稿里的编号本来就跳号、重复的，副本里也一样（P4 的 check 才会报） |
| A6 | 标题编号 | 看每一章、每一节标题 | 「第1章  绪论」「1.1  研究背景」「1.1.1  …」两个空格；章节顺序和原稿一致；build 警告过的编号差异（比如原稿写「第三章」但它是第 2 章）和正文里的引用对得上吗 |

**B. 图片和 MathType**

| # | 项目 | 怎么看 | 预期 |
|---|---|---|---|
| B1 | 图片 | 每张图 | 都在，大小和原稿一样（程序不缩放）；居中；图题在图下方 |
| B2 | 图片太宽 | build 打印过「图片宽 … mm，超过版心」的那几张 | 在 WPS 里手动缩到版心以内；其余的没被切边 |
| B3 | MathType 公式显示 | 每个 MathType 公式 | 都显示，和原稿一样；没有变成空白框或红叉 |
| B4 | MathType 公式能编辑 | 双击一个 MathType 公式 | 能打开 MathType 编辑（本机装了 MathType 的话）；打开后公式内容和原稿一样 |
| B5 | Word 公式（OMML） | 每个 Word 公式 | 都在，字体 Cambria Math 的显示和原稿一样 |
| B6 | 公式版式 | 单行公式 | 公式居中、编号靠右、**编号是全角括号**「（2-1）」、公式和编号之间没有点线；公式没被截断；行内公式的段落行距不忽大忽小 |
| B7 | 公式编号 | 对照原稿 | 数字和原稿一致，只是括号改成全角；用域（SEQ）做的编号 build 会警告，没被改 |
| B8 | 超宽公式 | build 警告「公式可能比半个版心还宽」的那几个 | 编号是否被挤到下一行；是的话在 WPS 里手动改成三列表格或换行 |

**C. 格式是否清理干净**

| # | 项目 | 怎么看 | 预期 |
|---|---|---|---|
| C1 | 字体 | 正文、标题、表格里随便点几处 | 中文宋体/黑体、西文 Times New Roman；没有原稿里的楷体、红色、Arial 残留 |
| C2 | 段落格式 | 正文段落 | 小四、固定行距 20 磅、首行缩进 2 字符、两端对齐；没有原稿的 1.5 倍行距、手动缩进、居中 |
| C3 | 样式窗格 | 打开样式窗格，点几个段落 | 标题是「heading 1/2/3」，正文是「论文正文」，图题「图题」、表题「表题」，参考文献「参考文献条目1/2/3」；没有原稿的自定义样式被正文引用 |
| C4 | 加粗、斜体、下划线、上下标 | 原稿里有这些的地方 | 都还在，位置一样（x²、H₂O 这类） |
| C5 | 旧页眉页脚、旧分节符 | 翻页 | 页眉是「北京印刷学院硕士学位论文」加章名，页脚是页码；没有原稿的页眉页脚文字、没有多余的空白页 |
| C6 | 旧目录、旧封面、旧声明页 | 看前几页和最后一页 | 旧封面、旧目录没有了；目录是更新域后生成的新目录；最后是配置里的声明页 |
| C7 | 表格 | 每张表 | 三线表，没有竖线；合并单元格没乱；表头线在最后一行表头下面；build 警告的「表头按 N 行处理」要看表头线位置对不对；表内字号是五号；列宽和原稿一样 |
| C8 | 表格底纹 | 原稿有灰色表头的表 | 底纹还在（程序不改底纹）；觉得不合适要手动去掉 |
| C9 | 引用上标 | 正文、表格、图题、脚注里各抽 5 处，包括原稿里被拆开的 `[1,2]` | 都是上标；标题里没有引用；参考文献条目前面的 `[n]` 不是上标 |
| C10 | 列表 | 原稿里 Word 自动编号的列表、手打的 (1)(2) | 自动编号的列表还是自动编号；手打的保持手打；标题的自动编号已被程序生成的编号替代，没有出现双重编号 |
| C11 | 参考文献 | 参考文献一页 | `[n]` 加制表符，首行和续行文字对齐；编号和原稿一致 |

**D. 批注、脚注、超链接**

| # | 项目 | 怎么看 | 预期 |
|---|---|---|---|
| D1 | 批注 | 打开批注窗格 | 数量、内容和原稿一样，仍然指在原来的那句话上；封面等被丢弃的块上的批注，build 警告过，它们失去了位置 |
| D2 | 脚注、尾注 | 翻到有脚注的页 | 编号是上标，文字小五宋体，和原稿的脚注一一对应；脚注里的引用是上标 |
| D3 | 超链接 | 点几个超链接 | 能跳转，目标和原稿一样 |
| D4 | 文本框 | build 警告过的文本框 | 框里的文字格式没被动过（还是原稿的样子），位置没动；需要时手动改 |

**E. 角色识别是否准确**

| # | 项目 | 怎么看 | 预期 |
|---|---|---|---|
| E1 | 标题层级 | 导航窗格（大纲） | 章、节、小节的层级和原稿一样；没有把正文识别成标题，也没有漏掉标题 |
| E2 | 低置信度的块 | 步骤 2 里用户确认过的每一个 | 现在的格式符合用户确认的角色 |
| E3 | 摘要、关键词 | 摘要页 | 摘要正文是正文格式，「关键词：」加粗，其余不加粗；ABSTRACT 同理 |
| E4 | 图题、表题 | 每个图题表题 | 都套了图题、表题样式（目录更新后图清单、表清单里有它们） |
| E5 | 结论、致谢、附录 | 这三部分 | 结论是「第N章  结论」；附录是「附录A」一行加标题一行；致谢是一级标题 |
| E6 | 公式 | 每个公式 | 都被识别成公式（居中靠右编号），没有被当成正文；行内公式没有被当成独立公式 |
| E7 | 没识别到的部分 | analyze 打印的「没有识别到…」 | 要么原稿确实没有，要么是识别漏了（那就要在 structure.json 里改角色） |

**F. 和 P2 共用的部分，抽查**

这些在 P2 的检查里已经看过（`docs/reports/p2-manual-check.md`），这里只看初稿路线有没有引入新问题：

| # | 项目 | 预期 |
|---|---|---|
| F1 | 页眉右侧的章名 | 和章标题一致，不带「第N章」；长章名给过警告的要看一行放不放得下 |
| F2 | 页码 | 摘要到目录是罗马数字，从第 1 章开始是阿拉伯数字从 1 起 |
| F3 | 目录更新两次 | 条目、层级缩进、点线、声明那一项（P2 清单第 29 项）都对 |
| F4 | 章标题位置 | 各章首页标题离页眉线的距离一样（P2 清单第 25 项） |
| F5 | 图表清单 | 更新后条目是图题、表题，不是空的 |

- [ ] **Step 5: 记录结果**

请用户逐项回报「对」或「不对」；不对的写清楚：项号、现象（截图）、WPS 版本、是不是更新域之后才出现。把结果整理成 `docs/reports/p3-manual-check.md`，格式照 P2 的那份：

```markdown
---
date: 2026-12-XX
status: 已完成 | 有未解决的问题
files: 用户的真实初稿（不提交）、structure.json、排版副本
---

# P3 人工核对清单（WPS）

## 核对结果

- 用什么初稿（几章、有没有图、MathType、表格、脚注、批注），WPS 版本。
- 每个大项（A～F）整体的结论，不对的逐项列出：项号、现象、截图位置。
- 没有核对的项和原因。
- 结论：P3 通过验收 / 哪几项要先修。
```

「不对」的项各自开成后续任务；识别出错的地方，如果是规则问题，把这份初稿里的写法补进 `test_analyzer.py` 当新用例，再改规则（用真实论文持续补充识别规则，是设计文档 §12 对「Word 初稿识别不准」的应对）。**这一步通过之前，不要开始 P4。**

```bash
git add docs/reports/p3-manual-check.md
git commit -m "docs: record P3 manual check result" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"
```


---

## 设计文档覆盖对照

| 设计文档 | 内容 | 对应任务 |
|---|---|---|
| §6 structure.json | `kind` 取 paragraph 或 table，`index` 是正文里第几个块，`sha256`，`confidence`，`confirmed`，置信度低于 0.8 要人工确认 | 4（写）、8（读、拒绝未确认的低置信度块、sha256 核对） |
| §6.1 开始前检查 | 修订报错并列出数量；批注只提示 | 3，4（analyze 先检查），8（build 再检查），9（CLI 打印） |
| §6.1 判断段落类型 | 样式或大纲级别 → 编号写法 → 固定标题名 → 字号加粗（只给低置信度） | 2（模式、读取）、4（规则表） |
| §6.1 旧封面、目录、声明页 | 识别并 `discard`，封面规则可测试 | 4；8（丢弃，重建目录和声明页） |
| §6.1 副本上的修改：删封面目录分节页眉页脚及部件关系 | 丢弃块、清 `sectPr`、删页眉页脚部件和关系 | 4、6、8（`test_cover_old_toc_old_headers…`） |
| §6.1 清段落直接格式、套样式 | 只留样式引用（和列表 `numPr`） | 6、8 |
| §6.1 清 run 格式，留加粗斜体下划线上下标 | `clean_run` | 6；8（`test_bold_italic_underline…`） |
| §6.1 替换样式表、清主题字体 | `replace_styles`、`fix_numbering` | 6；8（`test_styles_come_from_the_profile…`） |
| §6.1 图片、OMML、OLE、超链接、脚注尾注、批注原地保留，rId 不动 | 元素不复制，只改格式 | 8（关系 id 逐个对比、部件保留测试）；真实 MathType 在 11 |
| §6.1 表格只改边框、对齐、字号 | 三线表、居中、`TableText`，保留合并 | 7、8（偏离见「矛盾」第 4 条） |
| §6.1 标题编号去手写、重新生成 | `renumber_heading` | 2、7、8 |
| §6.1 图表公式手写编号保留 | 不重新编号 | 7、8（`duplicate_figure` 问题样本） |
| §6.1 引用改上标，先拼 run，`[1]15-19`，已是上标的保留，标题里报错 | `superscript_citations` | 5、8（重复引用格式用 P2 的 `split_citations`） |
| §6.1 重建分节、页眉页脚、目录域、图表清单、声明页 | P2 的 `layout/` | 8 |
| §6.1 声明页：已有的丢弃，用 profile 的替换 | 旧声明页规则、`add_declaration` | 4、8 |
| §7 公式（居中、编号右对齐、单倍行距） | `ThesisEquation` 样式的两个制表位；全角括号 | 7、8；超宽公式见「矛盾」第 5 条 |
| §3.3 第 17 条 | 复制原文件，在副本上改 | 8（见「矛盾」第 2 条） |
| §3.3 第 19 条 | 公式编号全角 | 7、8 |
| §3.3 第 22 条 | 跨页重复表头，续表用户手动 | 7（`tblHeader`、`cantSplit`）；续表不做 |
| §3.3 第 23 条 | 声明页用 TC 域 | 8（P2 的 `add_declaration`，自检检查 TC 域） |
| §3.3 第 24 条 | 含行内公式的段落用「最小值 20 磅」 | 8（`…Math` 变体样式，公式、OLE 对象、行内图片都算） |
| §3.3 第 25 条 | 附录标题行段前 24 磅段后 18 磅 | 8（`AppendixTitle` 样式） |
| §3.3 第 26 条 | Markdown 多行表头写法 | 不适用；Word 初稿的多行表头由 `header_row_count` 推断（7） |
| §3.3 第 27 条 | 表格下方用「表后正文」样式 | 8（`ThesisBodyAfterTable`） |
| §3.3 第 28 条 | 正文、表格、图表题、脚注里引用一律上标 | 5、8（见「矛盾」第 3 条） |
| §4 命令行 | `analyze` 认 `.docx`；`build` 按 structure.json 里的源文件类型分派 | 9 |
| §2 原文件永远不改 | `refuse_overwrite`、输出最后才写 | 8、9 |
| §10 测试样本：合规 | 手打编号、混用样式、直接格式、1.5 倍行距、主题字体、批注、多行表头和合并单元格、OMML、图片、超链接、脚注 | 1 |
| §10 测试样本：问题 | 引用在标题里、修订、图表编号重复（其余 7 种见 Task 1 的表）。「文献首次引用跳号」「图前面没有提示」报的是 check 的内容，样本留给 P4 | 1、8 |
| §10 端到端 | 图片、超链接、脚注、批注的关系有效，格式标记完好，正文逐段一致；问题样本只报指定的那一条 | 8 |
| §10 真实 MathType 样本 | 代码造不出来 | 11（人工） |
| §12 清理时误删有语义的格式 | 只清 §6.1 列的格式；测试里放加粗、斜体、上下标、OLE 对象、文本框 | 6、8 |
| §12 文本框里的文字没套格式 | 提示和警告，文字不动 | 3、4、8 |
| §12 残留的自定义样式 | 保留但正文不再引用，去主题字体 | 6 |
| §8 完整 check、§9 SKILL.md、§11 仓库边界 | P4 | 不在 P3 |

## 自查

- **覆盖**：上表每一行都有对应的任务。唯一没做的是「初稿里超宽的 OMML 公式改三列表格」（只给警告，见「矛盾」第 5 条），和「续表」（设计文档本来就写了用户手动）。
- **占位符**：计划里没有 TBD、TODO、「以后补」。每个代码步骤都是完整的文件内容，每条命令都写了预期。
- **类型和名字一致**：
  - `Item(index, element, role)`、`_Unit(key, lead, items)`、`_Part(group, header, emit)` 只在 `from_docx.py` 里定义和使用；
  - `StyleMap(ids, names, final_ids)` 在 `docx_clean.py` 定义，`docx_blocks.py` 和 `from_docx.py` 用它，测试里用 `StyleMap(final_ids=set())` 或带 `ids`、`names` 的实例；
  - `DocxAnalysis(structure, notices)`、`Classified(role, confidence)` 在 `docx_analyzer.py`；
  - `preflight(doc) -> list[str]`、`RevisionError`、`UnsupportedDocxError`、`find_textboxes(doc) -> list[int]`、`count_revisions`、`count_comments` 在 `docx_preflight.py`；
  - `layout_equation(p, profile, styles) -> list[str]`（警告）、`restyle_table(tbl, profile, styles) -> int`（表头行数）、`format_reference(...) -> int`（编号）、`renumber_heading(...) -> (编号, 文字)`；
  - `build_from_docx(structure_path, profile, output, lists=None, partial=False) -> BuildResult`；
  - 测试 fixture：`png`、`make_draft`、`run_source`、`run_draft`、`analyzed_draft`、`built_draft`，在 `conftest.py` 里定义，测试文件里的用法和定义一致。
  - 测试里用到的 `docx_samples` 名字：`make_compliant_draft`、`PROBLEMS`、`append_xml`、`edit_part`、`para`、`run`、`tab`、`omath`、`NS`、`_SDT`、`_TEXTBOX`、`_fresh_document`。
- **和前面任务的依赖**：每个任务的测试只用前面任务里已经存在的模块（`conftest.py` 里引用 analyze、build 的地方都在函数里才导入）。这一点已经在重放里验证：每个任务的「确认失败」一步，失败的原因都是缺少这个任务要写的模块。

## 重放记录

重放的起点是 `dee9a67`（P2 结束）上的干净克隆，`uv sync` 之后由脚本从这份计划的文本里取出 25 个带 `path=` 的代码块（25 个不同的文件），按任务顺序写入，并运行了 35 条命令（其中 9 条是提交）。结果：

| 任务 | 「确认失败」一步 | 「确认通过」一步 |
|---|---|---|
| 1 样本和 fixture | 收集阶段 1 个错误（找不到 `docx_samples`） | `14 passed` |
| 2 读取工具和文字模式 | 1 个错误（`docx_patterns` 导入不了） | `21 passed` |
| 3 开始前的检查 | 1 个错误 | `20 passed, 1 skipped`；带 XSD `21 passed` |
| 4 analyze | 1 个错误 | `28 passed` |
| 5 改文字和引用上标 | 1 个错误 | `16 passed` |
| 6 样式表、清格式、包 | 2 个错误 | `14 passed` |
| 7 块的排版 | 1 个错误（`docx_blocks` 导入不了） | `18 passed` |
| 8 build | 2 个错误 | `37 passed, 1 skipped`；带 XSD `25 passed`；`tests/word_draft` 全部 `168 passed, 2 skipped` |
| 9 命令行 | `7 failed, 8 passed` | `20 passed` |
| 10 收尾验证 | | 全量 `645 passed, 3 skipped`；带 XSD `648 passed`；命令行走一遍的输出和「预期」一致；`git status --short` 为空 |

重放用的脚本最后把克隆里的 `src/`、`tests/` 和写计划时跑通的那份逐文件比对，没有任何差异。Task 11 是人工检查点，没有重放。
